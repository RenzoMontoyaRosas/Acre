# Sílabo ABET (documento 01) generado desde la base (contexto de la sección).
#
# generar_docx_silabo_abet() arma el Word con el MISMO formato del sílabo ABET aprobado por la
# Escuela (base/archivos/1.1 Ejemplo Sílabo ABET Programacion I 2025.pdf): escudo UCSM a la
# izquierda del encabezado, Arial 11, información general sin recuadro (ETIQUETA : valor),
# secciones I a IX con sus sangrías y la tabla de Resultados del Estudiante (D / I).
#   Con marcas=True (Word interactivo de la web) en vez de cada dato editable va su marca
#   ⟦grupo:campo⟧; la web convierte el Word a HTML y pone en cada marca el campo editable.
import io
import re
import unicodedata
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from app import catalogos

FUENTE = "Arial"
TAMANO = 11
MARCA = "⟦{}⟧"  # modo editable: ⟦cur:nSemestre⟧, ⟦sil:unidades⟧, ⟦so:4a⟧...
_RE_SO = re.compile(r"^\s*(\d+)\s*\.?\s*([ab])?\s*\.", re.IGNORECASE)  # "4.a. Ética..." -> "4a" (lo usa mejoras.py)
ESCUDO = Path(__file__).resolve().parent / "recursos" / "escudo_ucsm.png"

# Medidas del sílabo aprobado (puntos, hoja carta): márgenes y sangrías.
MARGEN_IZQ, MARGEN_DER, MARGEN_SUP, MARGEN_INF = 85, 82, 70, 70
SANGRIA_COMPETENCIAS = 18   # "1. Compara e introduce..." empieza 18 pt adentro
SANGRIA_METODOLOGIA = 7.2   # metodología y fórmula, levemente adentro
SANGRIA_LIBRO, COLGANTE_LIBRO = 36, 18  # bibliografía: número a 18 pt, texto a 36 pt

# Tabla IX tal como en el sílabo aprobado (nombre y descripción de cada Resultado del Estudiante).
RESULTADOS_ABET = [
    ("1", "1. Solución de Problemas de Ingeniería",
     "Identifica, formula y resuelve problemas complejos de ingeniería de sistemas, aplicando principios de "
     "ingeniería, ciencias y matemáticas, usando técnicas, métodos, herramientas y normas apropiadas."),
    ("2", "2. Diseño en Ingeniería",
     "Diseña un sistema, producto o proceso en el campo de la ingeniería de sistemas que satisface necesidades "
     "y requerimientos, considerando salud pública, seguridad y bienestar, así como factores globales, "
     "culturales, sociales, ambientales y económicos."),
    ("3", "3. Comunicación Efectiva",
     "Se comunica de manera clara y efectiva en forma oral, escrita y gráfica según los diferentes tipos de "
     "interlocutores o audiencias."),
    ("4a", "4.a. Ética y Responsabilidad Profesional",
     "Desarrolla un comportamiento ético y asume responsabilidad por los proyectos y trabajos realizados, "
     "tomando decisiones de manera informada y justa."),
    ("4b", "4.b. Impacto de la Ingeniería",
     "Comprende y evalúa el impacto que las soluciones de ingeniería de sistemas tienen sobre las personas y "
     "la sociedad en contextos local, global, económico y ambiental."),
    ("5a", "5.a. Trabajo en Equipo",
     "Se integra y participa efectivamente en equipos de trabajo, aportando con liderazgo para crear un "
     "ambiente colaborativo e inclusivo."),
    ("5b", "5.b. Gestión de Proyectos",
     "Dentro del contexto del trabajo en equipo, planifica y gestiona proyectos de ingeniería de sistemas "
     "definiendo objetivos, utilizando efectivamente los recursos y logrando metas."),
    ("6", "6. Experimentación y Pruebas",
     "Desarrolla y conduce experimentos de manera apropiada, analiza datos, interpreta resultados, y aplica "
     "criterios de ingeniería para formular conclusiones."),
    ("7", "7. Aprendizaje Autónomo",
     "Adquiriere y aplica nuevo conocimiento para permanecer vigente y actualizado, usando estrategias de "
     "aprendizaje apropiadas."),
]
# El aporte se marca D (Aporte) o I (Relacionado). Los sílabos guardados antes con A/R se leen así:
APORTE_ANTERIOR = {"A": "D", "R": "I"}
# Fórmula del promedio final: la misma para todos los cursos (la de la Escuela), una pareja
# teoría / prácticas por fase. Va sola en el sílabo: no se edita.
def formula_promedio(fases: int = 3) -> str:
    fases = fases if isinstance(fases, int) and 1 <= fases <= 4 else 3
    sumandos = " + ".join(f"(ET{f}*0.5) + (EP{f}*0.5)" for f in range(1, fases + 1))
    return f"PF = ({sumandos}) / {fases}"


def _fases(ctx) -> int:
    datos = ctx.get("cDatosUcsm") or {}
    return (datos.get("identificacion") or {}).get("fases") or len(
        {e.get("fase") for e in datos.get("evaluacion") or [] if e.get("fase")}) or 3


GRUPOS_BIBLIOGRAFIA = [("BASICA", "BÁSICA"), ("COMPLEMENTARIA", "COMPLEMENTARIA"), ("WEB", "EXTERNA ENLACE WEB")]


def _norm(texto: str) -> str:
    sin_tildes = "".join(c for c in unicodedata.normalize("NFD", texto or "") if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", sin_tildes).strip().upper()


# =============================================================== piezas de Word
def _fuentes(rpr, nombre):
    fuentes = rpr.find(qn("w:rFonts"))
    if fuentes is None:
        fuentes = OxmlElement("w:rFonts")
        rpr.insert(0, fuentes)
    for atributo in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fuentes.set(qn(atributo), nombre)


def _documento() -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Pt(612), Pt(792)
    sec.left_margin, sec.right_margin = Pt(MARGEN_IZQ), Pt(MARGEN_DER)
    sec.top_margin, sec.bottom_margin = Pt(MARGEN_SUP), Pt(MARGEN_INF)
    # Valores por defecto: Arial 11, interlineado sencillo y sin espacio entre párrafos.
    defecto = doc.styles.element.find(qn("w:docDefaults"))
    rpr = defecto.find(qn("w:rPrDefault") + "/" + qn("w:rPr"))
    for viejo in rpr.findall(qn("w:rFonts")):
        rpr.remove(viejo)
    _fuentes(rpr, FUENTE)
    for etiqueta in ("w:sz", "w:szCs"):
        rpr.find(qn(etiqueta)).set(qn("w:val"), str(TAMANO * 2))
    rpr.find(qn("w:lang")).set(qn("w:val"), "es-PE")
    espaciado = defecto.find(qn("w:pPrDefault") + "/" + qn("w:pPr") + "/" + qn("w:spacing"))
    espaciado.set(qn("w:after"), "0")
    espaciado.set(qn("w:line"), "240")
    zoom = doc.settings.element.find(qn("w:zoom"))  # la plantilla de python-docx lo trae incompleto
    if zoom is not None:
        zoom.set(qn("w:percent"), "100")
    return doc


def _run(p, texto, negrita=False, cursiva=False, fuente=None, tam=None, color=None):
    r = p.add_run(texto)
    r.bold, r.italic = negrita, cursiva
    if fuente:
        _fuentes(r._element.get_or_add_rPr(), fuente)
    if tam:
        r.font.size = Pt(tam)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


# Párrafo: partes = [(texto, {negrita, cursiva, fuente, tam, color})] o [texto].
def _p(contenedor, partes=(), alin=None, sangria=0, colgante=0, borde_abajo=False, antes=0):
    p = contenedor.add_paragraph()
    fmt = p.paragraph_format
    if sangria:
        fmt.left_indent = Pt(sangria)
    if colgante:
        fmt.first_line_indent = Pt(-colgante)
    if antes:
        fmt.space_before = Pt(antes)
    if alin:
        p.alignment = alin
    for parte in partes:
        texto, estilo = (parte, {}) if isinstance(parte, str) else parte
        _run(p, texto, **estilo)
    if borde_abajo:
        pbdr = OxmlElement("w:pBdr")
        b = OxmlElement("w:bottom")
        for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "auto")):
            b.set(qn(k), v)
        pbdr.append(b)
        p._p.get_or_add_pPr().append(pbdr)
    return p


def _vacio(contenedor):
    return _p(contenedor)


def _titulo(doc, texto, fuente=None, tam=None):
    return _p(doc, [(texto, {"negrita": True, "fuente": fuente, "tam": tam})])


# Escudo de la UCSM flotando a la izquierda del encabezado, fuera del margen (como en el aprobado).
def _escudo(parrafo):
    if not ESCUDO.exists():
        return
    run = parrafo.add_run()
    run.add_picture(str(ESCUDO), width=Pt(76), height=Pt(78))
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
    for eje, relativo, pt in (("wp:positionH", "page", 36), ("wp:positionV", "margin", 0)):
        pos = OxmlElement(eje)
        pos.set("relativeFrom", relativo)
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


def _sin_bordes_tabla(tabla, bordes="nil", ancho="0"):
    tblpr = tabla._tbl.tblPr
    caja = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement("w:" + lado)
        b.set(qn("w:val"), bordes)
        if bordes != "nil":
            b.set(qn("w:sz"), ancho)
            b.set(qn("w:space"), "0")
            b.set(qn("w:color"), "000000")
        caja.append(b)
    tblpr.append(caja)


def _anchos(tabla, anchos_pt, sangria_pt=0, margen_celda_pt=0):
    tabla.autofit = False
    tblpr = tabla._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    if sangria_pt:
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:w"), str(int(sangria_pt * 20)))
        ind.set(qn("w:type"), "dxa")
        tblpr.append(ind)
    mar = OxmlElement("w:tblCellMar")
    for lado in ("left", "right"):
        m = OxmlElement("w:" + lado)
        m.set(qn("w:w"), str(int(margen_celda_pt * 20)))
        m.set(qn("w:type"), "dxa")
        mar.append(m)
    tblpr.append(mar)
    grid = tabla._tbl.tblGrid
    for col, w in zip(grid.findall(qn("w:gridCol")), anchos_pt):
        col.set(qn("w:w"), str(int(w * 20)))
    for fila in tabla.rows:
        for celda, w in zip(fila.cells, anchos_pt):
            celda.width = Pt(w)


def _texto_celda(celda, partes, alin=None):
    p = celda.paragraphs[0]
    if alin:
        p.alignment = alin
    for parte in partes:
        texto, estilo = (parte, {}) if isinstance(parte, str) else parte
        _run(p, texto, **estilo)
    return p


def _sombra(celda, color):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    celda._tc.get_or_add_tcPr().append(shd)


# Word es estricto con el ORDEN de las propiedades (pPr, tcPr, tblPr): lo que se agregó a mano se
# reordena según el esquema y, si una propiedad quedó dos veces, vale la última.
_ORDEN_XML = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
           "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
           "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection "
           "textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark "
            "headers cellIns cellDel cellMerge tcPrChange",
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing "
             "tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange",
}


def ordenar_xml(doc):
    for etiqueta, orden in _ORDEN_XML.items():
        posicion = {qn("w:" + t): i for i, t in enumerate(orden.split())}
        for props in doc.element.body.iter(qn("w:" + etiqueta)):
            hijos = list(props)
            ultimos = {h.tag: h for h in hijos}  # la última de cada una
            for h in hijos:
                props.remove(h)
            for h in sorted((h for h in hijos if ultimos[h.tag] is h), key=lambda h: posicion.get(h.tag, 999)):
                props.append(h)


# =============================================================== secciones
def _encabezado(doc, ctx):
    _escudo(_p(doc))  # línea en blanco arriba que lleva el escudo
    _p(doc, [(catalogos.UNIVERSIDAD, {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, [(" ", {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, [(catalogos.FACULTAD, {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, [(catalogos.ESCUELA, {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, borde_abajo=True)  # línea bajo el encabezado
    _vacio(doc)
    _p(doc, [((ctx.get("cNomCur") or "").upper(), {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.CENTER)
    _vacio(doc)
    _vacio(doc)


def _horas(ctx) -> str:
    teo = int(ctx.get("nHorasTeo") or 0)
    pra = int(ctx.get("nHorasPra") or 0) + int(ctx.get("nHorasLab") or 0)
    partes = [f"{n} {nombre}" for n, nombre in ((teo, "Teoría"), (pra, "prácticas")) if n]
    return f"{teo + pra}  ({' + '.join(partes)})" if partes else ""


def _info_general(doc, ctx, marcas):
    m = (lambda campo: MARCA.format(campo)) if marcas else None
    filas = [
        ("CODIGO", [f"{ctx.get('cCodCur') or ''} {ctx.get('cNomCur') or ''}".strip()]),
        ("SEMESTRE", [m("cur:nSemestre") if marcas else str(ctx.get("nSemestre") or "")]),
        ("CREDITOS", [m("cur:nCreditos") if marcas else str(ctx.get("nCreditos") or "")]),
        ("HORAS POR SEMANA", [m("cur:horas") if marcas else _horas(ctx)]),
        ("PRERREQUISITOS", [m("cur:cPrerrequisitos") if marcas else (ctx.get("cPrerrequisitos") or "")]),
        ("CONDICION", [m("cur:cCondicion") if marcas else (ctx.get("cCondicion") or "")]),
    ]
    docente = f"{ctx.get('cNombres') or ''} {ctx.get('cApellidos') or ''}".strip() or ctx.get("cNombreDocente") or ""
    profesor = [docente]
    if ctx.get("cEmail"):
        profesor += [(" E-MAIL: ", {"negrita": True, "fuente": "Calibri", "tam": 10}),
                     (ctx["cEmail"], {"fuente": "Calibri", "tam": 10})]
    filas.append(("PROFESOR", profesor))
    tabla = doc.add_table(rows=len(filas), cols=3)
    _sin_bordes_tabla(tabla)
    _anchos(tabla, [128, 13, 612 - MARGEN_IZQ - MARGEN_DER - 141])
    for fila, (etiqueta, valor) in zip(tabla.rows, filas):
        _texto_celda(fila.cells[0], [(etiqueta, {"negrita": True})])
        _texto_celda(fila.cells[1], [(":", {"negrita": True})])
        _texto_celda(fila.cells[2], valor)


def _texto_libre(doc, texto, sangria=0, **estilo):
    lineas = [l.strip() for l in (texto or "").splitlines() if l.strip()]
    for linea in lineas or [""]:
        _p(doc, [(linea, estilo)] if linea else [], alin=WD_ALIGN_PARAGRAPH.JUSTIFY, sangria=sangria)


# Bibliografía en el orden del formato: BÁSICA, COMPLEMENTARIA y EXTERNA ENLACE WEB (numeración seguida).
def orden_bibliografia(refs: list) -> list[tuple[str, dict]]:
    tipo = lambda r: (r.get("tipo") if isinstance(r, dict) else None) or "BASICA"
    salida = []
    for clave, _ in GRUPOS_BIBLIOGRAFIA:
        salida += [(clave, r if isinstance(r, dict) else {"referencia": str(r)}) for r in refs if tipo(r) == clave]
    return salida


def _bibliografia(doc, refs):
    titulos = dict(GRUPOS_BIBLIOGRAFIA)
    grupo_actual = None
    lista = orden_bibliografia(refs)
    if not lista:
        _p(doc, [(titulos["BASICA"], {"negrita": True})])
        _vacio(doc)
        return
    for n, (grupo, r) in enumerate(lista, 1):
        if grupo != grupo_actual:
            if grupo_actual is not None:
                _vacio(doc)
            _p(doc, [(titulos[grupo], {"negrita": True})])
            if grupo != "WEB":
                _vacio(doc)
            grupo_actual = grupo
        if grupo == "WEB":
            _p(doc, [f"{n}. {r.get('referencia', '')}"])
        else:
            _p(doc, [(f"{n}.\t", {"tam": 10}), r.get("referencia", "")], alin=WD_ALIGN_PARAGRAPH.LEFT,
               sangria=SANGRIA_LIBRO, colgante=COLGANTE_LIBRO)


def _aporte(doc, aporte, marcas):
    _p(doc, ["El curso a aporta al logro de los siguientes Resultados del Estudiante:"])
    _vacio(doc)
    _p(doc, [("D: Aporte I: Relacionado En blanco: No trabaja el Resultado", {"negrita": True})])
    _vacio(doc)
    tabla = doc.add_table(rows=1 + len(RESULTADOS_ABET), cols=3)
    _sin_bordes_tabla(tabla, "single", "4")
    _anchos(tabla, [120.7, 298, 72.7], sangria_pt=35.3 - MARGEN_IZQ, margen_celda_pt=0.75)
    cab = tabla.rows[0].cells
    for celda in cab:
        _sombra(celda, "EDEDED")
    _texto_celda(cab[1], [("Resultados del Estudiante", {"negrita": True})], WD_ALIGN_PARAGRAPH.CENTER)
    _texto_celda(cab[2], [("Contribución", {"negrita": True})], WD_ALIGN_PARAGRAPH.CENTER)
    for fila, (cod, nombre, desc) in zip(tabla.rows[1:], RESULTADOS_ABET):
        c = fila.cells
        _texto_celda(c[0], [(nombre, {"negrita": True})])
        _texto_celda(c[1], [desc], WD_ALIGN_PARAGRAPH.JUSTIFY)
        valor = MARCA.format("so:" + cod) if marcas else APORTE_ANTERIOR.get(aporte.get(cod), aporte.get(cod) or "")
        _texto_celda(c[2], [(valor, {"fuente": "Times New Roman", "tam": 12, "color": "000099"})],
                     WD_ALIGN_PARAGRAPH.CENTER)
        c[2].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


# =============================================================== documento
# plantilla: ya no se usa (el formato se arma aquí, igual al sílabo aprobado); se deja por compatibilidad.
def generar_docx_silabo_abet(plantilla: bytes | None, ctx: dict, marcas: bool = False) -> bytes:
    doc = _documento()
    sil = (lambda clave: MARCA.format("sil:" + clave)) if marcas else None
    _encabezado(doc, ctx)

    _titulo(doc, "I.  INFORMACIÓN GENERAL")
    _vacio(doc)
    _info_general(doc, ctx, marcas)
    _vacio(doc)

    _titulo(doc, "II. SUMILLA DEL CURSO")
    _vacio(doc)
    _texto_libre(doc, sil("sumilla") if marcas else ctx.get("cSumilla"))
    _vacio(doc)

    _titulo(doc, "III.  COMPETENCIAS DEL CURSO")
    _vacio(doc)
    if marcas:
        _p(doc, [sil("competencias")])
    else:
        for i, c in enumerate(ctx.get("cCompetencias") or [], 1):
            _p(doc, [f"{i}. {c}"], alin=WD_ALIGN_PARAGRAPH.JUSTIFY, sangria=SANGRIA_COMPETENCIAS)
    _vacio(doc)

    _titulo(doc, "IV. UNIDADES DE APRENDIZAJE")
    _vacio(doc)
    if marcas:
        _p(doc, [sil("unidades")])
    else:
        for n, u in enumerate(ctx.get("cUnidades") or [], 1):
            horas = f" ({u['horas']} horas)" if u.get("horas") else ""
            _p(doc, [(f"{n}. {u.get('titulo', '')}{horas}", {"negrita": True})], alin=WD_ALIGN_PARAGRAPH.JUSTIFY)
            if u.get("temas"):
                _p(doc, [" / ".join(u["temas"])], alin=WD_ALIGN_PARAGRAPH.JUSTIFY)
            _vacio(doc)

    _titulo(doc, "V. LABORATORIOS Y EXPERIENCIAS PRACTICAS")
    _vacio(doc)
    if marcas:
        _p(doc, [sil("laboratorios")])
    else:
        for n, lab in enumerate(ctx.get("cLaboratorios") or [], 1):
            _p(doc, [f"{n}° SESIÓN: {lab.get('titulo', '')}"])
    _vacio(doc)

    _titulo(doc, "VI.  METODOLOGIA")
    _vacio(doc)
    _texto_libre(doc, sil("metodologia") if marcas else ctx.get("cMetodologia"), sangria=SANGRIA_METODOLOGIA)
    _vacio(doc)

    _titulo(doc, "VII. FÓRMULA DE EVALUACIÓN", fuente="Calibri", tam=12)
    _vacio(doc)
    _p(doc, ["Sistema de Evaluación. Cálculo del Promedio Final:"], sangria=SANGRIA_METODOLOGIA)
    _p(doc, [(formula_promedio(_fases(ctx)), {"negrita": True, "fuente": "Calibri", "tam": 10})],
       sangria=SANGRIA_METODOLOGIA)  # automática: la misma para todos
    _vacio(doc)
    if marcas:
        _p(doc, [sil("detalle")])
    else:
        for linea in (ctx.get("cDetalleEval") or "").splitlines():
            if linea.strip():
                _p(doc, [linea.strip()])
    _vacio(doc)

    _titulo(doc, "VIII.  BIBLIOGRAFIA")
    _vacio(doc)
    if marcas:
        _p(doc, [sil("bibliografia")])
    else:
        _bibliografia(doc, ctx.get("cBibliografia") or [])
    _vacio(doc)

    _titulo(doc, "IX. APORTE DEL CURSO AL LOGRO DE LOS RESULTADOS DEL ESTUDIANTE")
    _vacio(doc)
    _aporte(doc, ctx.get("cAporteResultados") or {}, marcas)

    ordenar_xml(doc)
    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()
