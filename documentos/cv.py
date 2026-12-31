# Currículum Vitae ABET del docente (carpeta 02 · Faculty Vitae), generado desde la base.
#
# generar_docx_cv() arma el Word con el MISMO formato de los CV ABET aprobados de la Escuela
# (base/archivos/2.1 Ejemplo CV ABET.pdf): hoja A4, escudo UCSM arriba a la
# izquierda, títulos en Arial negrita y la tabla de 2 columnas (rubro | viñetas) del formato oficial.
#   Con marcas=True (Word interactivo de la web) en cada celda va su marca ⟦cv:campo⟧ y la web
#   pone ahí la lista editable.
#
# El CV es del DOCENTE, uno por año (Manual de nomenclatura: "Único archivo anual"):
#   base/txt/cv/<COD_DOC>_<AÑO>.txt (JSON). Ver app/modelo.py (leer_cv / guardar_cv).
import io
import re

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from documentos.abet import ESCUDO, MARCA, _documento, _run, ordenar_xml

# Filas de la tabla, en el orden del formato oficial: (campo, rubro de la columna izquierda).
FILAS = [
    ("cNombre", "Nombre"),
    ("aGrados", "Grados Académicos"),
    ("aTitulos", "Título Profesional"),
    ("aColegiatura", "Colegiatura Profesional"),
    ("aExpAcademica", "Experiencia Académica"),
    ("aExpProfesional", "Experiencia Profesional"),
    ("aOrganizaciones", "Miembro de Organizaciones Profesionales"),
    ("aPremios", "Premios y Reconocimientos"),
    ("aOtrasAcademicas", "Otras Actividades Académicas"),
    ("aPublicaciones", "Publicaciones más Relevantes"),
    ("aCongresos", "Participación como Asistente en Congresos, Conferencias, Cursos"),
    ("aOtras", "Otras Actividades"),
    ("aIdiomas", "Idiomas"),
    ("aEnlaces", "Enlaces"),
]
LISTAS = [campo for campo, _ in FILAS if campo.startswith("a")]
# Enlaces: rubro en negrita + dirección. Un CV nuevo trae los del formato oficial.
ENLACES_FORMATO = ["RENACYT", "ORCID", "LinkedIn", "CTI VITAE CONCYTEC"]

# Medidas de los CV aprobados (puntos, hoja A4): márgenes, tabla y viñetas.
MARGEN_IZQ, MARGEN_DER, MARGEN_SUP, MARGEN_INF = 56.7, 56.7, 56.7, 42.55
ANCHOS = (127.6, 368.55)       # rubro | contenido (tabla de 496 pt, un poco más ancha que el margen)
SANGRIA_TABLA = -1.7
VINETA_IZQ, VINETA_COLGANTE = 9.05, 9   # "•" al borde de la celda y el texto 9 pt adentro
ESPACIO_CELDA = 6              # antes y después de cada celda (entre viñetas seguidas: nada)
ESPACIOS_TITULOS = (13, 8, 26, 13.7)  # espacio después de cada título (hasta la tabla)
ESCUDO_X, ESCUDO_Y, ESCUDO_ANCHO, ESCUDO_ALTO = 22.5, 18.4, 62.35, 62.95  # respecto a la hoja
AZUL_ENLACE = "0563C1"
_RE_URL = re.compile(r"(https?://\S+|www\.\S+)")


# =============================================================== datos
def cv_vacio(ctx: dict) -> dict:
    """CV nuevo: el nombre del docente y los enlaces del formato oficial, lo demás en blanco."""
    datos = {campo: [] for campo in LISTAS}
    datos["cNombre"] = nombre_docente(ctx)
    datos["aEnlaces"] = [{"etiqueta": e, "valor": ""} for e in ENLACES_FORMATO]
    return datos


def nombre_docente(ctx: dict) -> str:
    """'Juan Carlos Pérez Gómez' (nombres y apellidos, como en los CV aprobados)."""
    nombre = f"{ctx.get('cNombres') or ''} {ctx.get('cApellidos') or ''}".strip() or ctx.get("cNombreDocente") or ""
    if nombre.isupper():  # solo el NOMBRE COMPLETO de la hoja DOCENTES
        nombre = " ".join(p.capitalize() for p in nombre.split())
    return nombre


def normalizar_cv(datos: dict) -> dict:
    """Deja el CV con todas sus filas: textos sin espacios de más y sin viñetas vacías."""
    limpio = lambda t: re.sub(r"[ \t]+", " ", str(t or "")).strip()
    salida = {"cNombre": limpio(datos.get("cNombre"))}
    for campo in LISTAS:
        items = datos.get(campo) or []
        if campo == "aEnlaces":
            salida[campo] = [{"etiqueta": limpio(e.get("etiqueta")), "valor": limpio(e.get("valor"))}
                             for e in items if isinstance(e, dict) and (limpio(e.get("etiqueta")) or limpio(e.get("valor")))]
        else:
            salida[campo] = [t for t in ("\n".join(limpio(l) for l in str(i or "").splitlines()).strip() for i in items) if t]
    return salida


# =============================================================== piezas de Word
def _escudo(parrafo):
    """Escudo UCSM flotando arriba a la izquierda, fuera del margen (como en los CV aprobados)."""
    if not ESCUDO.exists():
        return
    run = parrafo.add_run()
    run.add_picture(str(ESCUDO), width=Pt(ESCUDO_ANCHO), height=Pt(ESCUDO_ALTO))
    inline = run._element.find(".//" + qn("wp:inline"))
    ancla = OxmlElement("wp:anchor")
    for k, v in (("distT", "0"), ("distB", "0"), ("distL", "114300"), ("distR", "114300"), ("simplePos", "0"),
                 ("relativeHeight", "251659264"), ("behindDoc", "0"), ("locked", "0"), ("layoutInCell", "1"),
                 ("allowOverlap", "1")):
        ancla.set(k, v)
    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    ancla.append(simple)
    for eje, pt in (("wp:positionH", ESCUDO_X), ("wp:positionV", ESCUDO_Y)):
        pos = OxmlElement(eje)
        pos.set("relativeFrom", "page")
        off = OxmlElement("wp:posOffset")
        off.text = str(int(pt * 12700))
        pos.append(off)
        ancla.append(pos)
    for hijo in list(inline):
        if hijo.tag == qn("wp:extent"):
            ancla.append(hijo)
            ancla.append(OxmlElement("wp:effectExtent"))
            ancla[-1].attrib.update({"l": "0", "t": "0", "r": "0", "b": "0"})
            ancla.append(OxmlElement("wp:wrapNone"))
        elif hijo.tag != qn("wp:effectExtent"):
            ancla.append(hijo)
    inline.getparent().replace(inline, ancla)


def _modo_word_2013(doc):
    """Compatibilidad Word 2013+ (como el formato oficial): la sangría de la tabla se mide hasta su borde."""
    for el in doc.settings.element.iter(qn("w:compatSetting")):
        if el.get(qn("w:name")) == "compatibilityMode":
            el.set(qn("w:val"), "15")


def _titulo(doc, texto, tam, despues=0, interlineado=1.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = p.paragraph_format
    fmt.space_after = Pt(despues)
    fmt.line_spacing = interlineado
    if texto:
        _run(p, texto, negrita=True, tam=tam)
    else:  # línea en blanco del tamaño del título
        p._p.get_or_add_pPr().append(_rpr_tamano(tam))
    return p


def _rpr_tamano(tam):
    rpr = OxmlElement("w:rPr")
    for etiqueta in ("w:sz", "w:szCs"):
        el = OxmlElement(etiqueta)
        el.set(qn("w:val"), str(int(tam * 2)))
        rpr.append(el)
    return rpr


def _vinetas(doc) -> str:
    """Numeración de viñetas "•" (Symbol) con la sangría del formato. Devuelve su numId."""
    numeracion = doc.part.numbering_part.element
    ids = [int(a.get(qn("w:abstractNumId"))) for a in numeracion.findall(qn("w:abstractNum"))]
    abstracto = OxmlElement("w:abstractNum")
    abstracto.set(qn("w:abstractNumId"), str(max(ids, default=0) + 1))
    tipo = OxmlElement("w:multiLevelType")
    tipo.set(qn("w:val"), "hybridMultilevel")
    abstracto.append(tipo)
    nivel = OxmlElement("w:lvl")
    nivel.set(qn("w:ilvl"), "0")
    for etiqueta, valor in (("w:start", "1"), ("w:numFmt", "bullet"), ("w:lvlText", ""), ("w:lvlJc", "left")):
        el = OxmlElement(etiqueta)
        el.set(qn("w:val"), valor)
        nivel.append(el)
    ppr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(round(VINETA_IZQ * 20)))
    ind.set(qn("w:hanging"), str(round(VINETA_COLGANTE * 20)))
    ppr.append(ind)
    nivel.append(ppr)
    rpr = OxmlElement("w:rPr")
    fuentes = OxmlElement("w:rFonts")
    for atributo in ("w:ascii", "w:hAnsi"):
        fuentes.set(qn(atributo), "Symbol")
    fuentes.set(qn("w:hint"), "default")
    rpr.append(fuentes)
    nivel.append(rpr)
    abstracto.append(nivel)
    # los abstractNum van antes que los num
    primero_num = numeracion.find(qn("w:num"))
    if primero_num is not None:
        primero_num.addprevious(abstracto)
    else:
        numeracion.append(abstracto)
    nums = [int(n.get(qn("w:numId"))) for n in numeracion.findall(qn("w:num"))]
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(max(nums, default=0) + 1))
    ref = OxmlElement("w:abstractNumId")
    ref.set(qn("w:val"), abstracto.get(qn("w:abstractNumId")))
    num.append(ref)
    numeracion.append(num)
    return num.get(qn("w:numId"))


def _formato_celda(p, num_id=None, sigue=False, justificar=True):
    """Espaciado de la celda (6 pt arriba y abajo; entre viñetas seguidas nada) y la viñeta.
    sigue=True: otra línea de la misma viñeta (sin "•", alineada con su texto)."""
    fmt = p.paragraph_format
    fmt.space_before = Pt(ESPACIO_CELDA)
    fmt.space_after = Pt(ESPACIO_CELDA)
    if not (num_id or sigue):
        return p
    ppr = p._p.get_or_add_pPr()
    if num_id:
        num = OxmlElement("w:numPr")
        for etiqueta, valor in (("w:ilvl", "0"), ("w:numId", num_id)):
            el = OxmlElement(etiqueta)
            el.set(qn("w:val"), valor)
            num.append(el)
        ppr.insert(0, num)
    else:
        fmt.left_indent = Pt(VINETA_IZQ)
    # contextualSpacing va justo después de spacing / ind (orden del esquema de Word)
    ultimo = ppr.find(qn("w:ind"))
    (ultimo if ultimo is not None else ppr.find(qn("w:spacing"))).addnext(OxmlElement("w:contextualSpacing"))
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justificar else WD_ALIGN_PARAGRAPH.LEFT
    return p


def _texto(p, texto, negrita=False):
    """Texto con saltos de línea dentro de la misma viñeta (como "Magister…\\nUniversidad…")."""
    for i, linea in enumerate(texto.split("\n")):
        r = _run(p, linea, negrita=negrita)
        if i:  # salto de línea al comienzo del run (después de su formato)
            salto, rpr = OxmlElement("w:br"), r._element.rPr
            if rpr is not None:
                rpr.addnext(salto)
            else:
                r._element.insert(0, salto)


def _enlace(p, url):
    """Dirección web como hipervínculo (azul y subrayado, como lo deja Word)."""
    destino = url if url.lower().startswith("http") else "http://" + url
    rid = p.part.relate_to(destino, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), AZUL_ENLACE)
    subrayado = OxmlElement("w:u")
    subrayado.set(qn("w:val"), "single")
    rpr.extend([color, subrayado])
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = url
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    link.append(r)
    p._p.append(link)


def _texto_con_enlaces(p, texto):
    for parte in _RE_URL.split(texto):
        if not parte:
            continue
        if _RE_URL.fullmatch(parte):
            _enlace(p, parte)
        else:
            _texto(p, parte)


def _tabla(doc, filas: int):
    tabla = doc.add_table(rows=filas, cols=2)
    tblpr = tabla._tbl.tblPr
    caja = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement("w:" + lado)
        for k, v in (("w:val", "single"), ("w:sz", "4"), ("w:space", "0"), ("w:color", "auto")):
            b.set(qn(k), v)
        caja.append(b)
    tblpr.append(caja)
    tabla.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(round(SANGRIA_TABLA * 20)))
    ind.set(qn("w:type"), "dxa")
    tblpr.append(ind)
    ancho = OxmlElement("w:tblW")
    ancho.set(qn("w:w"), str(round(sum(ANCHOS) * 20)))
    ancho.set(qn("w:type"), "dxa")
    viejo = tblpr.find(qn("w:tblW"))
    if viejo is not None:
        tblpr.remove(viejo)
    tblpr.append(ancho)
    for col, w in zip(tabla._tbl.tblGrid.findall(qn("w:gridCol")), ANCHOS):
        col.set(qn("w:w"), str(round(w * 20)))
    for fila in tabla.rows:
        for celda, w in zip(fila.cells, ANCHOS):
            celda.width = Pt(w)
    return tabla


# =============================================================== documento
def generar_docx_cv(datos: dict, marcas: bool = False) -> bytes:
    doc = _documento()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Pt(595.3), Pt(841.9)
    sec.left_margin, sec.right_margin = Pt(MARGEN_IZQ), Pt(MARGEN_DER)
    sec.top_margin, sec.bottom_margin = Pt(MARGEN_SUP), Pt(MARGEN_INF)
    _modo_word_2013(doc)

    # Encabezado como en los CV aprobados: escudo a la izquierda y títulos centrados en negrita.
    _escudo(_titulo(doc, "UNIVERSIDAD CATÓLICA DE SANTA MARÍA", 16, despues=ESPACIOS_TITULOS[0]))
    _titulo(doc, "FACULTAD DE CIENCIAS E INGENIERÍAS FÍSICAS Y FORMALES", 14, despues=ESPACIOS_TITULOS[1])
    _titulo(doc, "ESCUELA PROFESIONAL DE INGENIERÍA DE SISTEMAS", 14, despues=ESPACIOS_TITULOS[2])
    _titulo(doc, "Curriculum Vitae del Docente", 14, despues=ESPACIOS_TITULOS[3])

    num_id = _vinetas(doc)
    tabla = _tabla(doc, len(FILAS))
    for (campo, rubro), fila in zip(FILAS, tabla.rows):
        izq, der = fila.cells
        izq.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _texto(_formato_celda(izq.paragraphs[0]), rubro)
        if marcas:
            _formato_celda(der.paragraphs[0]).add_run(MARCA.format("cv:" + campo))
            continue
        valor = datos.get(campo)
        if campo == "cNombre":
            _texto(_formato_celda(der.paragraphs[0]), valor or "")
            continue
        items = valor or []
        if not items:  # fila sin datos: la celda queda en blanco
            _formato_celda(der.paragraphs[0])
            continue
        nuevo = iter([der.paragraphs[0]])
        parrafo = lambda: next(nuevo, None) or der.add_paragraph()
        for item in items:
            # los enlaces van a la izquierda: una dirección larga no estira la línea del rubro
            p = _formato_celda(parrafo(), num_id, justificar=campo != "aEnlaces")
            if campo == "aEnlaces":
                if item.get("etiqueta"):
                    _texto(p, item["etiqueta"] + ":", negrita=True)
                if item.get("valor"):
                    if item.get("etiqueta"):
                        _texto(p, " ")
                    _texto_con_enlaces(p, item["valor"])
                continue
            # cada línea de más de la viñeta va en su propio párrafo alineado con el texto (así la
            # línea corta no se estira al justificar, como en los CV aprobados)
            primera, *otras = item.split("\n")
            _texto(p, primera)
            for linea in otras:
                _texto(_formato_celda(parrafo(), sigue=True), linea)

    ordenar_xml(doc)
    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()
