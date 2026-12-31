# Vista previa de un .docx como HTML, solo con Python (python-docx + lxml), sin LibreOffice
# ni Word. La usa el visor de la derecha; la descarga sigue siendo el .docx exacto.
#
# Cubre lo que traen los formatos oficiales: párrafos (alineación, sangrías, espaciado,
# negrita/cursiva/subrayado, tamaño, color, mayúsculas), tablas (anchos, celdas combinadas
# horizontal y verticalmente, bordes, sombreado, alineación vertical), imágenes (en línea y
# flotantes, p.ej. el logo), cuadros de texto, encabezado/pie de página y saltos de página.
# No pagina como Word: todo el documento va en una sola "hoja" larga.
import base64
import html
import io

from docx import Document
from docx.oxml.ns import qn

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_NS_WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
_NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
PAGINA = "\x01PAGINA\x01"  # número de página (campo PAGE del pie): se pone al paginar

TW = 1 / 15          # twips -> px (96 ppp): 1440 tw = 1 pulgada = 96 px
EMU = 1 / 9525       # EMU -> px


def etree_local(tag) -> str:
    return tag.split("}")[-1]


def _px(v, factor=TW) -> float:
    try:
        return round(int(v) * factor, 2)
    except (TypeError, ValueError):
        return 0


def _val(el, tag, attr="val"):
    """Atributo w:<attr> del hijo <tag> de el (o None)."""
    if el is None:
        return None
    hijo = el.find(qn(tag))
    return None if hijo is None else hijo.get(qn("w:" + attr))


def _activo(el, tag) -> bool | None:
    """Propiedades on/off (w:b, w:i...): presente sin val o val true -> True; val=0/false -> False."""
    if el is None:
        return None
    hijo = el.find(qn(tag))
    if hijo is None:
        return None
    return hijo.get(qn("w:val")) not in ("0", "false", "off")


# ======================================================================= estilos
class _Estilos:
    """Herencia de propiedades: directo > estilo (y sus basedOn) > valores por defecto del documento."""

    def __init__(self, doc):
        raiz = doc.styles.element
        self.por_id = {s.get(qn("w:styleId")): s for s in raiz.findall(qn("w:style"))}
        defecto = raiz.find(qn("w:docDefaults"))
        self.rpr_def = defecto.find(qn("w:rPrDefault") + "/" + qn("w:rPr")) if defecto is not None else None
        self.ppr_def = defecto.find(qn("w:pPrDefault") + "/" + qn("w:pPr")) if defecto is not None else None
        self.parrafo_def = next((s.get(qn("w:styleId")) for s in raiz.findall(qn("w:style"))
                                 if s.get(qn("w:type")) == "paragraph" and s.get(qn("w:default")) == "1"), None)

    def cadena(self, style_id):
        """El estilo y sus basedOn, del más cercano al más lejano."""
        vistos, salida = set(), []
        while style_id and style_id not in vistos and style_id in self.por_id:
            vistos.add(style_id)
            s = self.por_id[style_id]
            salida.append(s)
            style_id = _val(s, "w:basedOn")
        return salida

    def pprs(self, ppr):
        pid = _val(ppr, "w:pStyle") or self.parrafo_def
        return [ppr] + [s.find(qn("w:pPr")) for s in self.cadena(pid)] + [self.ppr_def]

    def rprs(self, rpr, ppr):
        rid = _val(rpr, "w:rStyle")
        pid = _val(ppr, "w:pStyle") or self.parrafo_def
        return ([rpr] + [s.find(qn("w:rPr")) for s in self.cadena(rid)]
                + [s.find(qn("w:rPr")) for s in self.cadena(pid)] + [self.rpr_def])

    def bordes_tabla(self, tblpr):
        sid = _val(tblpr, "w:tblStyle")
        for el in [tblpr] + [s.find(qn("w:tblPr")) for s in self.cadena(sid)]:
            if el is not None and el.find(qn("w:tblBorders")) is not None:
                return el.find(qn("w:tblBorders"))
        return None

    def margen_celdas(self, tblpr):
        sid = _val(tblpr, "w:tblStyle")
        for el in [tblpr] + [s.find(qn("w:tblPr")) for s in self.cadena(sid)]:
            if el is not None and el.find(qn("w:tblCellMar")) is not None:
                return el.find(qn("w:tblCellMar"))
        return None


def _primero(lista, tag, attr="val"):
    for el in lista:
        v = _val(el, tag, attr)
        if v is not None:
            return v
    return None


def _primero_on(lista, tag):
    for el in lista:
        v = _activo(el, tag)
        if v is not None:
            return v
    return False


def _primer_hijo(lista, tag):
    for el in lista:
        if el is not None and el.find(qn(tag)) is not None:
            return el.find(qn(tag))
    return None


# ======================================================================= conversor
class _Conversor:
    def __init__(self, doc):
        self.doc = doc
        self.estilos = _Estilos(doc)
        self.temas = self._fuentes_tema(doc)
        self.numeracion = self._leer_numeracion(doc)
        self.contadores = {}

    # ------------------------------------------------------------- fuentes del tema y listas
    @staticmethod
    def _fuentes_tema(doc) -> dict:
        try:
            tema = next(p for p in doc.part.package.parts if p.partname.endswith("/theme/theme1.xml"))
            from lxml import etree
            raiz = etree.fromstring(tema.blob)
            a = "{%s}" % _NS_A
            return {"major": raiz.find(f".//{a}majorFont/{a}latin").get("typeface"),
                    "minor": raiz.find(f".//{a}minorFont/{a}latin").get("typeface")}
        except Exception:
            return {}

    def _fuente(self, cadena):
        """w:rFonts ascii, o la del tema (asciiTheme=minorHAnsi -> Calibri)."""
        for el in cadena:
            rf = el.find(qn("w:rFonts")) if el is not None else None
            if rf is None:
                continue
            if rf.get(qn("w:ascii")):
                return rf.get(qn("w:ascii"))
            tema = rf.get(qn("w:asciiTheme"))
            if tema:
                return self.temas.get("major" if tema.startswith("major") else "minor")
        return None

    @staticmethod
    def _leer_numeracion(doc) -> dict:
        """{numId: {ilvl: (numFmt, lvlText, start)}} desde numbering.xml."""
        try:
            raiz = doc.part.numbering_part.element
        except Exception:
            return {}
        abstractos = {}
        for ab in raiz.findall(qn("w:abstractNum")):
            niveles = {}
            for lvl in ab.findall(qn("w:lvl")):
                ind = lvl.find(qn("w:pPr") + "/" + qn("w:ind"))
                niveles[lvl.get(qn("w:ilvl"))] = (_val(lvl, "w:numFmt") or "bullet", _val(lvl, "w:lvlText") or "•",
                                                  int(_val(lvl, "w:start") or 1), ind)
            abstractos[ab.get(qn("w:abstractNumId"))] = niveles
        return {n.get(qn("w:numId")): abstractos.get(_val(n, "w:abstractNumId"), {}) for n in raiz.findall(qn("w:num"))}

    def _marca_lista(self, ppr):
        """'•' o '1.' / 'a)' según la numeración del párrafo (None si no es lista)."""
        num = ppr.find(qn("w:numPr")) if ppr is not None else None
        if num is None:
            pid = _val(ppr, "w:pStyle") if ppr is not None else None
            for st in self.estilos.cadena(pid):
                spp = st.find(qn("w:pPr"))
                if spp is not None and spp.find(qn("w:numPr")) is not None:
                    num = spp.find(qn("w:numPr"))
                    break
        if num is None:
            return None
        num_id, ilvl = _val(num, "w:numId"), _val(num, "w:ilvl") or "0"
        if not num_id or num_id == "0":
            return None
        fmt, texto, inicio, self._ind_lista = self.numeracion.get(num_id, {}).get(ilvl, ("bullet", "•", 1, None))
        if fmt == "bullet":
            return "•" if not texto or ord(texto[0]) > 0xF000 or texto in ("", "o") else html.escape(texto)
        if fmt == "none":
            return ""
        clave = (num_id, ilvl)
        n = self.contadores.get(clave, inicio - 1) + 1
        self.contadores[clave] = n
        for k in list(self.contadores):  # reinicia los niveles inferiores
            if k[0] == num_id and int(k[1]) > int(ilvl):
                del self.contadores[k]
        if fmt in ("lowerLetter", "upperLetter"):
            v = chr(ord("a") + (n - 1) % 26)
            v = v.upper() if fmt == "upperLetter" else v
        elif fmt in ("lowerRoman", "upperRoman"):
            romanos = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii"]
            v = romanos[(n - 1) % 12]
            v = v.upper() if fmt == "upperRoman" else v
        else:
            v = str(n)
        return html.escape(texto.replace(f"%{int(ilvl) + 1}", v).replace("%1", v))

    # ------------------------------------------------------------- imágenes
    def _dibujo(self, drawing, parte) -> str:
        """Imagen en línea dentro del párrafo; cuadros de texto y grupos anclados van aparte, justo antes
        del párrafo (un <div> no puede ir dentro de un <p>), en su posición respecto a él."""
        salida = self._imagen(drawing, parte)
        if salida.startswith("<div") and drawing.find("{%s}anchor" % _NS_WP) is not None:
            self._anclas.append(salida)
            return ""
        return salida

    def _imagen(self, drawing, parte) -> str:
        if drawing.find(".//{%s}wgp" % _NS_WPG) is not None:
            return self._grupo(drawing, parte)
        blip = drawing.find(".//{%s}blip" % _NS_A)
        if blip is None:
            return self._cuadro_texto(drawing, parte)
        rid = blip.get("{%s}embed" % _NS_R)
        try:
            img = parte.related_parts[rid]
        except KeyError:
            return ""
        ext = drawing.find(".//{%s}extent" % _NS_WP)
        ancho = _px(ext.get("cx"), EMU) if ext is not None else 0
        alto = _px(ext.get("cy"), EMU) if ext is not None else 0
        datos = base64.b64encode(img.blob).decode("ascii")
        estilo = f"width:{ancho}px;height:{alto}px;"
        ancla = drawing.find("{%s}anchor" % _NS_WP)
        if ancla is not None:
            izq, arriba = self._posicion(ancla, ancho)
            envuelve = any(ancla.find("{%s}%s" % (_NS_WP, w)) is not None
                           for w in ("wrapSquare", "wrapTight", "wrapThrough"))
            centrada = (ancla.find("{%s}positionH/{%s}align" % (_NS_WP, _NS_WP)) is not None
                        and ancla.find("{%s}positionH/{%s}align" % (_NS_WP, _NS_WP)).text == "center")
            if envuelve and centrada:  # centrada en la página: sola en su línea, al medio
                estilo += f"display:block;margin:{max(arriba, 0)}px auto 4px;"
            elif envuelve:  # el texto rodea la imagen: flota a un lado
                lado = "right" if izq > 300 else "left"
                estilo += f"float:{lado};margin:{max(arriba, 0)}px 8px 4px 0;"
            else:  # sin ajuste (delante/detrás del texto): posición absoluta respecto al párrafo
                estilo += f"position:absolute;left:{izq}px;top:{arriba}px;"
        return f'<img src="data:{img.content_type};base64,{datos}" style="{estilo}" alt="">'

    def _posicion(self, ancla, ancho=0):
        def off(tag):
            el = ancla.find("{%s}%s" % (_NS_WP, tag))
            if el is None:
                return 0, None, None
            o = el.find("{%s}posOffset" % _NS_WP)
            a = el.find("{%s}align" % _NS_WP)
            return ((_px(o.text, EMU) if o is not None and o.text else 0), el.get("relativeFrom"),
                    a.text if a is not None else None)
        izq, rel_h, alinear = off("positionH")
        arriba, rel_v, _ = off("positionV")
        if alinear:  # centrado / a la derecha del área de texto
            libre = getattr(self, "ancho_texto", 0) - ancho
            izq = {"center": libre / 2, "right": libre, "inside": 0, "outside": libre}.get(alinear, 0)
        elif rel_h == "page":
            izq -= self.margen_izq
        if rel_v == "page":  # respecto a la hoja (el párrafo ancla es el primero: arranca en el margen)
            arriba -= self.margen_sup
        elif rel_v in ("margin", "topMargin"):
            arriba = 0
        return izq, arriba

    def _cuadro_texto(self, drawing, parte) -> str:
        """Cuadro de texto: con su borde, relleno y tamaño; si está anclado, en su posición."""
        forma = drawing.find(".//{%s}wsp" % _NS_WPS)
        if forma is None:
            return ""
        txbx = forma.find(".//{%s}txbx" % _NS_WPS)
        geometria = forma.find(".//{%s}prstGeom" % _NS_A)
        geometria = geometria.get("prst") if geometria is not None else "rect"
        if txbx is None and geometria not in ("rect", "roundRect", "line"):
            return ""  # otras formas decorativas: no se dibujan
        ext = drawing.find(".//{%s}extent" % _NS_WP)
        ancho = _px(ext.get("cx"), EMU) if ext is not None else 0
        alto = _px(ext.get("cy"), EMU) if ext is not None else 0
        estilo = f"width:{ancho}px;min-height:{alto}px;" + self._estilo_forma(forma)
        if geometria == "roundRect":
            estilo += "border-radius:10px;"
        if geometria == "line":  # línea: solo su borde de arriba
            estilo = f"width:{ancho}px;height:0;" + self._estilo_forma(forma).replace("border:", "border-top:")
        if txbx is None:  # rectángulo sin texto (marco alrededor de un texto): no tapa nada
            estilo += "pointer-events:none;background:none;"
        ancla = drawing.find("{%s}anchor" % _NS_WP)
        if ancla is not None:
            izq, arriba = self._posicion(ancla, ancho)
            estilo += f"position:absolute;left:{izq}px;top:{arriba}px;z-index:1;"
        return f'<div class="txbx" style="{estilo}">{self._contenido_forma(forma, parte)}</div>'

    def _estilo_forma(self, forma) -> str:
        """Borde, relleno y márgenes internos de una forma (wps:wsp)."""
        estilo = "box-sizing:border-box;"
        sppr = forma.find("{%s}spPr" % _NS_WPS)
        if sppr is not None:
            linea = sppr.find("{%s}ln" % _NS_A)
            if linea is not None and linea.find("{%s}noFill" % _NS_A) is None:
                color = self._color_a(linea)
                grosor = max(_px(linea.get("w") or 9525, EMU), 1)
                if color:
                    estilo += f"border:{grosor}px solid {color};"
            relleno = sppr.find("{%s}solidFill" % _NS_A)
            if relleno is not None and self._color_a(sppr, directo=True):
                estilo += f"background:{self._color_a(sppr, directo=True)};"
        cuerpo = forma.find("{%s}bodyPr" % _NS_WPS)
        if cuerpo is not None:
            m = lambda k, d: _px(cuerpo.get(k) or d, EMU)
            estilo += f"padding:{m('tIns', 45720)}px {m('rIns', 91440)}px {m('bIns', 45720)}px {m('lIns', 91440)}px;"
        return estilo

    @staticmethod
    def _color_a(el, directo=False):
        relleno = el.find("{%s}solidFill" % _NS_A)
        if relleno is None:
            return None
        rgb = relleno.find("{%s}srgbClr" % _NS_A)
        if rgb is not None:
            return "#" + rgb.get("val")
        esquema = relleno.find("{%s}schemeClr" % _NS_A)
        if esquema is not None:
            return {"tx1": "#000000", "bg1": "#FFFFFF", "accent1": "#4472C4", "accent2": "#ED7D31"}.get(esquema.get("val"))
        return None

    def _contenido_forma(self, forma, parte) -> str:
        txbx = forma.find(".//{%s}txbx" % _NS_WPS)
        contenido = txbx.find(qn("w:txbxContent")) if txbx is not None else None
        return "" if contenido is None else self._bloques(contenido, parte)

    def _grupo(self, drawing, parte) -> str:
        """Grupo de formas (imagen + cuadro de texto...): cada parte en su lugar dentro del grupo."""
        grupo = drawing.find(".//{%s}wgp" % _NS_WPG)
        ext = drawing.find(".//{%s}extent" % _NS_WP)
        ancho = _px(ext.get("cx"), EMU) if ext is not None else 0
        alto = _px(ext.get("cy"), EMU) if ext is not None else 0
        xfrm = grupo.find("{%s}grpSpPr/{%s}xfrm" % (_NS_WPG, _NS_A))
        def caja(x):
            off, ex = x.find("{%s}off" % _NS_A), x.find("{%s}ext" % _NS_A)
            return int(off.get("x")), int(off.get("y")), int(ex.get("cx")), int(ex.get("cy"))
        if xfrm is not None and xfrm.find("{%s}chOff" % _NS_A) is not None:
            ch_off, ch_ext = xfrm.find("{%s}chOff" % _NS_A), xfrm.find("{%s}chExt" % _NS_A)
            cx0, cy0 = int(ch_off.get("x")), int(ch_off.get("y"))
            ex, ey = (int(xfrm.find("{%s}ext" % _NS_A).get("cx")) / max(int(ch_ext.get("cx")), 1),
                      int(xfrm.find("{%s}ext" % _NS_A).get("cy")) / max(int(ch_ext.get("cy")), 1))
        else:
            cx0 = cy0 = 0
            ex = ey = 1
        hijos = []
        for hijo in grupo:
            nombre = etree_local(hijo.tag)
            x = hijo.find(".//{%s}xfrm" % _NS_A)
            if x is None or nombre not in ("wsp", "pic"):
                continue
            hx, hy, hw, hh = caja(x)
            pos = (f"position:absolute;left:{_px((hx - cx0) * ex, EMU)}px;top:{_px((hy - cy0) * ey, EMU)}px;"
                   f"width:{_px(hw * ex, EMU)}px;height:{_px(hh * ey, EMU)}px;")
            if nombre == "pic":
                blip = hijo.find(".//{%s}blip" % _NS_A)
                try:
                    img = parte.related_parts[blip.get("{%s}embed" % _NS_R)]
                except (KeyError, AttributeError):
                    continue
                datos = base64.b64encode(img.blob).decode("ascii")
                hijos.append(f'<img src="data:{img.content_type};base64,{datos}" style="{pos}" alt="">')
            elif hijo.find(".//{%s}txbx" % _NS_WPS) is not None:
                hijos.append(f'<div class="txbx" style="{pos}{self._estilo_forma(hijo)}">{self._contenido_forma(hijo, parte)}</div>')
        estilo = f"width:{ancho}px;height:{alto}px;position:relative;display:inline-block;"
        ancla = drawing.find("{%s}anchor" % _NS_WP)
        if ancla is not None:
            izq, arriba = self._posicion(ancla, ancho)
            estilo = f"width:{ancho}px;height:{alto}px;position:absolute;left:{izq}px;top:{arriba}px;"
        return f'<div class="grupo" style="{estilo}">{"".join(hijos)}</div>'

    # ------------------------------------------------------------- texto
    def _run(self, r, ppr, parte) -> str:
        rpr = r.find(qn("w:rPr"))
        cadena = self.estilos.rprs(rpr, ppr)
        trozos = []
        for hijo in r:
            t = hijo.tag
            if t == qn("w:fldChar"):  # campos: el de número de página se cambia al paginar
                tipo = hijo.get(qn("w:fldCharType"))
                if tipo == "begin":
                    self._campo = ""
                elif tipo == "separate" and getattr(self, "_campo", None) is not None:
                    if self._campo.strip().upper().startswith("PAGE"):
                        trozos.append(PAGINA)
                        self._campo = "#saltar"
                    else:
                        self._campo = None
                elif tipo == "end":
                    self._campo = None
                continue
            if t == qn("w:instrText"):
                if getattr(self, "_campo", None) is not None and self._campo != "#saltar":
                    self._campo += hijo.text or ""
                continue
            if getattr(self, "_campo", None) == "#saltar":
                continue
            if t == qn("w:t"):
                trozos.append(html.escape(hijo.text or ""))
            elif t == qn("w:tab"):
                trozos.append('<span class="tab"></span>')
            elif t == qn("w:br"):
                trozos.append('<div class="salto-pagina"></div>' if hijo.get(qn("w:type")) == "page" else "<br>")
            elif t == qn("w:cr"):
                trozos.append("<br>")
            elif t == qn("w:drawing"):
                trozos.append(self._dibujo(hijo, parte))
            elif t == "{%s}AlternateContent" % _NS_MC:
                eleccion = hijo.find("{%s}Choice" % _NS_MC)
                d = eleccion.find(qn("w:drawing")) if eleccion is not None else None
                if d is not None:
                    trozos.append(self._dibujo(d, parte))
            elif t == qn("w:sym"):
                trozos.append("&#x%s;" % (hijo.get(qn("w:char")) or "25A1"))
        texto = "".join(trozos)
        if not texto:
            return ""
        css = []
        if _primero_on(cadena, "w:b"):
            css.append("font-weight:bold")
        if _primero_on(cadena, "w:i"):
            css.append("font-style:italic")
        u = _primero(cadena, "w:u")
        if u and u != "none":
            css.append("text-decoration:underline")
        if _primero_on(cadena, "w:strike"):
            css.append("text-decoration:line-through")
        if _primero_on(cadena, "w:caps"):
            css.append("text-transform:uppercase")
        if _primero_on(cadena, "w:vanish"):
            return ""
        sz = _primero(cadena, "w:sz")
        if sz:
            css.append(f"font-size:{int(sz) / 2}pt")
        color = _primero(cadena, "w:color")
        if color and color not in ("auto", "000000"):
            css.append(f"color:#{color}")
        fuente = self._fuente(cadena)
        if fuente:
            css.append(f"font-family:'{fuente}',Arial,sans-serif")
        resaltado = _primero(cadena, "w:highlight")
        if resaltado and resaltado != "none":
            css.append(f"background:{resaltado}")
        va = _primero(cadena, "w:vertAlign")
        if va == "superscript":
            css.append("vertical-align:super;font-size:smaller")
        elif va == "subscript":
            css.append("vertical-align:sub;font-size:smaller")
        return f'<span style="{";".join(css)}">{texto}</span>' if css else texto

    def _inline(self, contenedor, ppr, parte) -> str:
        """Runs del párrafo, entrando en hyperlink / smartTag / sdt / ins."""
        salida = []
        for hijo in contenedor:
            t = hijo.tag
            if t == qn("w:r"):
                salida.append(self._run(hijo, ppr, parte))
            elif t in (qn("w:hyperlink"), qn("w:smartTag"), qn("w:ins"), qn("w:fldSimple")):
                salida.append(self._inline(hijo, ppr, parte))
            elif t == qn("w:sdt"):
                c = hijo.find(qn("w:sdtContent"))
                if c is not None:
                    salida.append(self._inline(c, ppr, parte))
        return "".join(salida)

    def _parrafo(self, p, parte, en_celda=False) -> str:
        anclas_previas, self._anclas = getattr(self, "_anclas", []), []
        html_p = self._parrafo_html(p, parte, en_celda)
        anclas, self._anclas = self._anclas, anclas_previas
        if anclas:
            html_p = f'<div class="anclas" style="position:relative;height:0">{"".join(anclas)}</div>' + html_p
        return html_p

    def _parrafo_html(self, p, parte, en_celda=False) -> str:
        ppr = p.find(qn("w:pPr"))
        cadena = self.estilos.pprs(ppr)
        css = []
        jc = _primero(cadena, "w:jc")
        css.append("text-align:" + {"center": "center", "right": "right", "end": "right",
                                    "both": "justify", "distribute": "justify"}.get(jc, "left"))
        self._ind_lista = None
        marca = self._marca_lista(ppr)
        ind = _primer_hijo(cadena, "w:ind")
        if marca is not None and ind is None:
            ind = self._ind_lista  # la sangría de la lista (numbering.xml)
        colgante = 0
        if ind is not None:
            izq = ind.get(qn("w:left")) or ind.get(qn("w:start"))
            der = ind.get(qn("w:right")) or ind.get(qn("w:end"))
            colgante = _px(ind.get(qn("w:hanging"))) if ind.get(qn("w:hanging")) else 0
            if izq or colgante:  # la sangría francesa nunca saca el texto fuera de la celda/página
                css.append(f"margin-left:{max(_px(izq) if izq else 0, colgante)}px")
            if der:
                css.append(f"margin-right:{_px(der)}px")
            if ind.get(qn("w:firstLine")):
                css.append(f"text-indent:{_px(ind.get(qn('w:firstLine')))}px")
            elif ind.get(qn("w:hanging")):
                css.append(f"text-indent:-{_px(ind.get(qn('w:hanging')))}px")
        antes = _primero(cadena, "w:spacing", "before")
        despues = _primero(cadena, "w:spacing", "after")
        css.append(f"margin-top:{_px(antes) if antes else 0}px")
        css.append(f"margin-bottom:{_px(despues) if despues else 0}px")
        linea = _primero(cadena, "w:spacing", "line")
        regla = _primero(cadena, "w:spacing", "lineRule") or "auto"
        if linea:
            if regla == "auto":
                css.append(f"line-height:{round(int(linea) / 240 * 1.15, 3)}")
            else:
                css.append(f"line-height:{max(_px(linea), 1)}px")
        sombra = _primer_hijo(cadena, "w:shd")
        if sombra is not None and sombra.get(qn("w:fill")) not in (None, "auto", "FFFFFF"):
            css.append(f"background:#{sombra.get(qn('w:fill'))}")
        if _primer_hijo([ppr], "w:pBdr") is not None:
            pbdr = ppr.find(qn("w:pBdr"))
            for lado in ("top", "bottom", "left", "right"):
                b = pbdr.find(qn("w:" + lado))
                if b is not None and b.get(qn("w:val")) not in ("nil", "none"):
                    css.append(f"border-{lado}:1px solid #000")
        # tamaño del párrafo (para que los vacíos ocupen su alto, como en Word)
        rpr_p = ppr.find(qn("w:rPr")) if ppr is not None else None
        sz = _primero(self.estilos.rprs(rpr_p, ppr), "w:sz")
        if sz:
            css.append(f"font-size:{int(sz) / 2}pt")
        contenido = self._inline(p, ppr, parte)
        if p.find(".//" + qn("w:drawing")) is not None:
            css.append("position:relative")
        if marca is not None:  # con sangría francesa el texto empieza donde termina la sangría (como en Word)
            ancho = f' style="min-width:{colgante}px;padding-right:0"' if ind is not None and colgante else ""
            contenido = f'<span class="vineta"{ancho}>{marca}</span>' + (contenido or "")
        return f'<p style="{";".join(css)}">{contenido or "&nbsp;"}</p>'

    # ------------------------------------------------------------- tablas
    def _borde_css(self, b) -> str:
        if b is None:
            return None
        if b.get(qn("w:val")) in ("nil", "none"):
            return "none"
        grosor = max(round(int(b.get(qn("w:sz")) or 4) / 8 * 96 / 72, 2), 1)
        color = b.get(qn("w:color"))
        color = "#000" if not color or color == "auto" else "#" + color
        estilo = "double" if b.get(qn("w:val")) == "double" else ("dashed" if "dash" in (b.get(qn("w:val")) or "") else "solid")
        return f"{grosor}px {estilo} {color}"

    def _tabla(self, tbl, parte) -> str:
        tblpr = tbl.find(qn("w:tblPr"))
        cols = [_px(g.get(qn("w:w"))) for g in tbl.findall(qn("w:tblGrid") + "/" + qn("w:gridCol"))]
        bordes = self.estilos.bordes_tabla(tblpr)
        borde_def = {}
        for lado in ("top", "bottom", "left", "right", "insideH", "insideV"):
            borde_def[lado] = self._borde_css(bordes.find(qn("w:" + lado))) if bordes is not None else None
        mar = self.estilos.margen_celdas(tblpr)
        pad_izq = _px(mar.find(qn("w:left")).get(qn("w:w"))) if mar is not None and mar.find(qn("w:left")) is not None else 7.2
        pad_der = _px(mar.find(qn("w:right")).get(qn("w:w"))) if mar is not None and mar.find(qn("w:right")) is not None else 7.2
        jc = _val(tblpr, "w:jc")
        total_grid = sum(cols) or 0
        # centrada: si es más ancha que el área de texto se sale igual por los dos lados (como en Word)
        margen = f"margin-left:calc(50% - {total_grid / 2}px);" if jc == "center" and total_grid else (
            "margin-left:auto;margin-right:auto;" if jc == "center" else "")
        ind = _val(tblpr, "w:tblInd", "w") if jc != "center" else None
        if ind:
            margen += f"margin-left:{_px(ind)}px;"

        filas = tbl.findall(qn("w:tr"))
        # 1) matriz de celdas con su columna de inicio y su vMerge
        matriz = []
        for tr in filas:
            trpr = tr.find(qn("w:trPr"))
            col = int(_val(trpr, "w:gridBefore") or 0)
            celdas = []
            for tc in tr.findall(qn("w:tc")):
                tcpr = tc.find(qn("w:tcPr"))
                span = int(_val(tcpr, "w:gridSpan") or 1)
                vm = tcpr.find(qn("w:vMerge")) if tcpr is not None else None
                vm = None if vm is None else (vm.get(qn("w:val")) or "continue")
                celdas.append({"tc": tc, "col": col, "span": span, "vm": vm})
                col += span
            matriz.append((tr, celdas))
        # 2) rowspan de cada "restart" = filas siguientes con "continue" en la misma columna
        for i, (_, celdas) in enumerate(matriz):
            for c in celdas:
                if c["vm"] == "restart":
                    n = 1
                    for _, siguientes in matriz[i + 1:]:
                        if any(x["col"] == c["col"] and x["vm"] == "continue" for x in siguientes):
                            n += 1
                        else:
                            break
                    c["rowspan"] = n

        total = sum(cols) or None
        partes = [f'<table style="{margen}{"width:%spx;" % total if total else ""}">']
        if cols:
            partes.append("<colgroup>" + "".join(f'<col style="width:{w}px">' for w in cols) + "</colgroup>")
        ultima = len(matriz) - 1
        for i, (tr, celdas) in enumerate(matriz):
            trpr = tr.find(qn("w:trPr"))
            alto = _val(trpr, "w:trHeight")
            regla = _val(trpr, "w:trHeight", "hRule")
            estilo_tr = ""
            if alto:
                estilo_tr = f' style="height:{_px(alto)}px"'
            partes.append(f"<tr{estilo_tr}>")
            for c in celdas:
                if c["vm"] == "continue":
                    continue
                tc = c["tc"]
                tcpr = tc.find(qn("w:tcPr"))
                css = [f"padding:0 {pad_der}px 0 {pad_izq}px"]
                va = _val(tcpr, "w:vAlign")
                css.append("vertical-align:" + {"center": "middle", "bottom": "bottom"}.get(va, "top"))
                sombra = tcpr.find(qn("w:shd")) if tcpr is not None else None
                if sombra is not None and sombra.get(qn("w:fill")) not in (None, "auto"):
                    css.append(f"background:#{sombra.get(qn('w:fill'))}")
                ultima_fila = i + c.get("rowspan", 1) - 1 >= ultima
                propios = tcpr.find(qn("w:tcBorders")) if tcpr is not None else None
                for lado, interno, extremo in (("top", "insideH", i == 0), ("bottom", "insideH", ultima_fila),
                                               ("left", "insideV", c["col"] == 0),
                                               ("right", "insideV", c["col"] + c["span"] >= len(cols))):
                    b = self._borde_css(propios.find(qn("w:" + lado))) if propios is not None else None
                    if b is None:
                        b = borde_def[lado] if extremo else borde_def[interno]
                    if b and b != "none":
                        css.append(f"border-{lado}:{b}")
                attrs = ""
                if c["span"] > 1:
                    attrs += f' colspan="{c["span"]}"'
                if c.get("rowspan", 1) > 1:
                    attrs += f' rowspan="{c["rowspan"]}"'
                if regla == "exact" and alto and c.get("rowspan", 1) == 1:
                    css.append(f"height:{_px(alto)}px;overflow:hidden")
                contenido = self._bloques(tc, parte, True)
                direccion = _val(tcpr, "w:textDirection")
                if direccion in ("btLr", "tbRl", "tbRlV", "tbLrV"):  # texto vertical (encabezados angostos)
                    giro = "transform:rotate(180deg);" if direccion == "btLr" else ""
                    alto_v = _px(alto) - 4 if alto else 0
                    contenido = (f'<div class="vertical" style="{giro}{"height:%spx;" % alto_v if alto_v > 0 else ""}">'
                                 f'{contenido}</div>')
                partes.append(f'<td{attrs} style="{";".join(css)}">{contenido}</td>')
            partes.append("</tr>")
        partes.append("</table>")
        return "".join(partes)

    # ------------------------------------------------------------- bloques
    def _bloques(self, contenedor, parte, en_celda=False) -> str:
        salida = []
        for hijo in contenedor:
            if hijo.tag == qn("w:p"):
                salida.append(self._parrafo(hijo, parte, en_celda))
            elif hijo.tag == qn("w:tbl"):
                salida.append(self._tabla(hijo, parte))
            elif hijo.tag == qn("w:sdt"):
                c = hijo.find(qn("w:sdtContent"))
                if c is not None:
                    salida.append(self._bloques(c, parte, en_celda))
        return "".join(salida)

    @staticmethod
    def _medidas(sect):
        pgsz, pgmar = sect.find(qn("w:pgSz")), sect.find(qn("w:pgMar"))
        ancho = _px(pgsz.get(qn("w:w"))) if pgsz is not None else 816
        alto = _px(pgsz.get(qn("w:h"))) if pgsz is not None else 1056
        m = {k: (_px(pgmar.get(qn("w:" + k))) if pgmar is not None else 96)
             for k in ("top", "right", "bottom", "left", "header", "footer")}
        return ancho, alto, m

    def _paginas(self, cuerpo):
        """[(elementos, sectPr)] por hoja: corta en los saltos de página manuales y en cada cambio de
        sección (así una sección horizontal se ve con su ancho). Lo demás va seguido, como en el resto
        de visores (los saltos que Word calcula al acomodar el texto no quedan en el archivo)."""
        final = cuerpo.find(qn("w:sectPr"))
        paginas, actual, secciones = [], [], []
        for hijo in cuerpo:
            if hijo.tag == qn("w:sectPr"):
                continue
            if hijo.tag == qn("w:p"):
                salto_antes = hijo.find("./" + qn("w:pPr") + "/" + qn("w:pageBreakBefore")) is not None
                if salto_antes and any(e.tag == qn("w:p") and e.find(".//" + qn("w:t")) is not None
                                       or e.tag == qn("w:tbl") for e in actual):
                    paginas.append(actual)
                    actual = []
            actual.append(hijo)
            if hijo.tag == qn("w:p"):
                sect = hijo.find("./" + qn("w:pPr") + "/" + qn("w:sectPr"))
                manual = any(br.get(qn("w:type")) == "page" for br in hijo.iter(qn("w:br")))
                if sect is not None or manual:
                    paginas.append(actual)
                    actual = []
                    if sect is not None:
                        secciones.append((len(paginas), sect))
        if actual:
            paginas.append(actual)
        salida, k = [], 0
        for n, elementos in enumerate(paginas):
            while k < len(secciones) and secciones[k][0] <= n:
                k += 1
            salida.append((elementos, secciones[k][1] if k < len(secciones) else final))
        return salida

    def convertir(self, paginas: bool = False) -> str:
        seccion = self.doc.sections[-1]
        ancho, alto, m = self._medidas(seccion._sectPr)
        self.margen_izq, self.margen_sup = m["left"], m["top"]
        self.ancho_texto = ancho - m["left"] - m["right"]

        def cabecera_o_pie(hf):
            try:
                if hf is None or hf.is_linked_to_previous:
                    return ""
                return self._bloques(hf._element, hf.part)
            except Exception:
                return ""

        primera = self.doc.sections[0]
        usa_primera = primera.different_first_page_header_footer
        enc = cabecera_o_pie(primera.first_page_header if usa_primera else primera.header)
        pie = cabecera_o_pie(primera.first_page_footer if usa_primera else primera.footer)
        if paginas:  # una hoja por página, cada una con el tamaño y márgenes de su sección
            hojas = []
            for n, (elementos, sect) in enumerate(self._paginas(self.doc.element.body), 1):
                ancho_p, alto_p, mp = self._medidas(sect)
                self.margen_izq, self.margen_sup = mp["left"], mp["top"]
                self.ancho_texto = ancho_p - mp["left"] - mp["right"]
                contenido = self._bloques(elementos, self.doc.part)
                arriba = f'<div class="encabezado" style="top:{mp["header"]}px;left:{mp["left"]}px;right:{mp["right"]}px">' \
                         f'{enc.replace(PAGINA, str(n))}</div>' if enc.strip() else ""
                abajo = f'<div class="pie" style="bottom:{mp["footer"] or 24}px;left:{mp["left"]}px;right:{mp["right"]}px">' \
                        f'{pie.replace(PAGINA, str(n))}</div>' if pie.strip() else ""
                hojas.append(f'<div class="hoja pagina" style="width:{ancho_p - mp["left"] - mp["right"]}px;'
                             f'min-height:{alto_p - mp["top"] - mp["bottom"]}px;padding:{mp["top"]}px {mp["right"]}px '
                             f'{mp["bottom"]}px {mp["left"]}px">{arriba}{contenido}{abajo}</div>')
            cuerpo_html = "".join(hojas)
        else:
            cuerpo_html = f'<div class="hoja"><div class="encabezado">{enc.replace(PAGINA, "1")}</div>' \
                          f'{self._bloques(self.doc.element.body, self.doc.part)}' \
                          f'<div class="pie">{pie.replace(PAGINA, "1")}</div></div>'
        rpr_def = self.estilos.rprs(None, None)
        fuente = self._fuente(rpr_def) or "Calibri"
        sz = _primero(rpr_def, "w:sz")
        tam = f"{int(sz) / 2}pt" if sz else "11pt"
        return f"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1"><title>Vista previa</title>
<style>
  html {{ background:#e5e5e5; }}
  body {{ margin:0; padding:16px 0; font-family:'{fuente}',Arial,sans-serif; font-size:{tam}; color:#000; }}
  .hoja {{ background:#fff; width:{ancho - m['left'] - m['right']}px; margin:0 auto;
          padding:{m['top']}px {m['right']}px {m['bottom']}px {m['left']}px; box-shadow:0 1px 4px rgba(0,0,0,.25);
          position:relative; }}
  .hoja.pagina {{ margin:0 auto 18px; overflow:visible; }}
  .hoja.pagina > .encabezado {{ position:absolute; margin:0; }}
  .hoja.pagina > .pie {{ position:absolute; margin:0; }}
  .hoja.pagina .salto-pagina {{ display:none; }}
  p {{ margin:0; min-height:1em; }}
  table {{ border-collapse:collapse; table-layout:fixed; }}
  td {{ word-wrap:break-word; }}
  td > p:last-child {{ margin-bottom:0; }}
  td > .vertical {{ writing-mode:vertical-rl; margin:0 auto; white-space:normal; }}
  .tab {{ display:inline-block; width:48px; }}
  .vineta {{ display:inline-block; min-width:18px; padding-right:4px; text-indent:0; }}
  .salto-pagina {{ border-top:2px dashed #bbb; margin:24px -{m['left']}px; }}
  .encabezado {{ margin-bottom:12px; }} .pie {{ margin-top:12px; }}
  .encabezado:empty, .pie:empty {{ display:none; }}
  .txbx {{ display:inline-block; }}
  .grupo .txbx {{ display:block; }}
</style></head><body>{cuerpo_html}
<script>/* la hoja ocupa el ancho del visor (como "ajustar a la página"): achica en pantallas angostas
   y agranda hasta 1.4x en las anchas para aprovechar la pantalla */
function ajustar() {{ document.body.style.zoom = 1;
  var w = Math.max.apply(null, Array.prototype.map.call(document.querySelectorAll('.hoja'), function (h) {{ return h.offsetWidth; }}));
  var z = (window.innerWidth - 32) / (w + 16); document.body.style.zoom = Math.min(z, 1.4); }}
window.addEventListener('load', ajustar); window.addEventListener('resize', ajustar);</script>
</body></html>"""


def docx_a_html(contenido: bytes, paginas: bool = False) -> bytes:
    """Bytes de un .docx -> página HTML (utf-8) para el visor. paginas=True: una hoja por página
    (donde Word cortó las páginas la última vez), para documentos armados como diapositivas."""
    return _Conversor(Document(io.BytesIO(contenido))).convertir(paginas).encode("utf-8")
