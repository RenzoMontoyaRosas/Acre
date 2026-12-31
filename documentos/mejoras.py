# Informe de Mejoras (documento 04) generado desde la base: llena el Word OFICIAL
# guardado en Plantilla (MEJORAS_FORMATO), igual que abet.py con el Sílabo ABET.
#
#   cabecera()             -> curso, horas, docente y fecha: salen del sílabo/curso de la sección.
#   generar_docx_mejoras() -> el formato llenado con la cabecera + las mejoras EJECUTADAS
#                             (el formato trae 2 bloques de 10 filas: 9 Student Outcomes + "Otro:";
#                             si hay más mejoras se agregan bloques copiando el último: MEJ03, MEJ04...).
#                             Con marcas=True (Word interactivo de la web) cada celda editable lleva su
#                             marca ⟦mej:<bloque>:<campo>⟧ y la web pone ahí el campo; la cabecera va llena.
import copy
import io
from datetime import date

from docx import Document
from docx.image.image import Image as ImagenDocx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor

from documentos.abet import MARCA, _RE_SO, _norm

FUENTE = "Arial"


# Valores de la cabecera del formato. ctx = una fila de vSeccionContexto.
def cabecera(ctx: dict, fecha: date | None = None) -> dict:
    horas = lambda n: str(n) if n else "--"  # como en el ejemplo oficial: 0 horas -> "--"
    # Las horas de laboratorio se cuentan como práctica (igual que en el Sílabo ABET).
    practica = int(ctx.get("nHorasPra") or 0) + int(ctx.get("nHorasLab") or 0)
    return {
        "curso": (ctx.get("cNomCur") or "").upper(),
        "horasTeo": horas(ctx.get("nHorasTeo")),
        "horasPra": horas(practica),
        "horasLab": "--",
        "docente": f"{ctx.get('cNombres') or ''} {ctx.get('cApellidos') or ''}".strip(),
        "fecha": (fecha or date.today()).strftime("%d/%m/%Y"),
    }


# Celdas de la fila sin repetir las combinadas horizontalmente (gridSpan).
def _celdas(fila) -> list:
    unicas = []
    for c in fila.cells:
        if not unicas or unicas[-1]._tc is not c._tc:
            unicas.append(c)
    return unicas


# Reemplaza el texto de la celda conservando el párrafo del formato (alineación, sangría,
# interlineado). Sin tamano queda el del formato (Arial 11 pt), igual que el ejemplo oficial.
def _escribir(celda, texto, tamano=None, negrita=False):
    p = celda.paragraphs[0]
    for r in list(p.runs):
        p._p.remove(r._r)
    run = p.add_run(texto or "")
    run.bold = negrita or None
    run.font.name = FUENTE
    if tamano:
        run.font.size = Pt(tamano)


_ETIQUETAS = {"CURSO": "curso", "HR. TEORIA": "horasTeo", "HR. PRACTICA AULA": "horasPra",
              "HR. LABORATORIO": "horasLab", "DOCENTE": "docente", "FECHA": "fecha"}


# Cada valor va en la celda que sigue a su etiqueta ("Hr. Teoría" | 2 | ...).
def _llenar_cabecera(tabla, datos: dict):
    hechas = set()
    for fila in tabla.rows:
        celdas = _celdas(fila)
        for etiqueta, valor in zip(celdas, celdas[1:]):
            clave = _ETIQUETAS.get(_norm(etiqueta.text))
            if clave and clave not in hechas:  # "Curso" está combinada en 2 filas: solo la 1ra
                _escribir(valor, datos[clave])
                hechas.add(clave)


# Bloques de filas por mejora: los agrupa la celda "N°", combinada verticalmente.
def _bloques(tabla) -> list:
    bloques = []
    for fila in tabla.rows[1:]:
        if not bloques or bloques[-1][0]._tc is not fila.cells[0]._tc:
            bloques.append((fila.cells[0], []))
        bloques[-1][1].append(fila)
    return bloques


# Agrega bloques (copias en blanco del último) hasta tener uno por mejora y numera la celda "N°".
def _asegurar_bloques(tabla, cantidad: int) -> list:
    bloques = _bloques(tabla)
    if bloques and cantidad > len(bloques):
        modelo = [copy.deepcopy(f._tr) for f in bloques[-1][1]]  # copia ANTES de llenar: sale en blanco
        for _ in range(cantidad - len(bloques)):
            ultimo = tabla.rows[-1]._tr
            for tr in modelo:
                nuevo = copy.deepcopy(tr)
                ultimo.addnext(nuevo)
                ultimo = nuevo
        bloques = _bloques(tabla)
    for n, (celda_n, _) in enumerate(bloques, 1):
        _escribir(celda_n, str(n))
    return bloques


def _llenar_mejoras(tabla, mejoras: list):
    bloques = _asegurar_bloques(tabla, len(mejoras))
    for (_, filas), m in zip(bloques, mejoras):
        for celda, texto in zip(_celdas(filas[0])[1:4], (m["cDescripcion"], m["cCausa"], m["cResultado"])):
            _escribir(celda, texto)  # mismo tamaño que el formato (11 pt), como el ejemplo
        aporte = set((m.get("cAporte") or "").split(","))
        for fila in filas:
            celdas = _celdas(fila)
            if so := _RE_SO.match(celdas[-1].text):  # "4.a. Ética..." -> 4a
                if so.group(1) + (so.group(2) or "").lower() in aporte:
                    _escribir(celdas[-2], "X")  # en el ejemplo oficial la X va sin negrita
            elif _norm(celdas[-1].text).startswith("OTRO") and m.get("cOtroAporte"):
                _escribir(celdas[-1], f"Otro: {m['cOtroAporte']}")


# Modo editable: `cantidad` bloques (mínimo los 2 del formato), con marcas en vez de textos.
def _marcar_mejoras(tabla, cantidad: int):
    for i, (celda_n, filas) in enumerate(_asegurar_bloques(tabla, cantidad)):
        _escribir(celda_n, MARCA.format(f"mej:{i}:num"))
        for celda, campo in zip(_celdas(filas[0])[1:4], ("desc", "causa", "res")):
            _escribir(celda, MARCA.format(f"mej:{i}:{campo}"))
        for fila in filas:
            celdas = _celdas(fila)
            if so := _RE_SO.match(celdas[-1].text):
                _escribir(celdas[-2], MARCA.format(f"mej:{i}:so:{so.group(1)}{(so.group(2) or '').lower()}"))
            elif _norm(celdas[-1].text).startswith("OTRO"):
                _escribir(celdas[-1], "Otro: " + MARCA.format(f"mej:{i}:otro"))


# El recuadro de "Evidencia" del formato: la tabla de una celda que sigue al título "Evidencia".
def _tabla_evidencia(doc):
    visto = False
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            visto = visto or _norm("".join(t.text or "" for t in el.iter(qn("w:t")))) == "EVIDENCIA"
        elif el.tag == qn("w:tbl") and visto:
            return next((t for t in doc.tables if t._tbl is el), None)
    return None


# Evidencias = [(n, bytes de la imagen)]: en el recuadro "Evidencia", una columna por mejora con "MEJORA n" en
# rojo y su imagen debajo, como el ejemplo oficial 4.1. Sin evidencias el recuadro queda como en el formato.
def _llenar_evidencia(doc, evidencias: list):
    tabla = _tabla_evidencia(doc)
    if tabla is None or not evidencias:
        return
    sec = doc.sections[0]
    ancho = sec.page_width - sec.left_margin - sec.right_margin - Cm(0.6)   # menos los márgenes de la celda
    columna = int(ancho / len(evidencias))
    # alto máximo de la imagen: la hoja menos márgenes, el título "Evidencia", "MEJORA n" y los párrafos finales
    alto_max = int(sec.page_height - sec.top_margin - sec.bottom_margin - Cm(4.2))
    celda = tabla.rows[0].cells[0]
    interna = celda.add_table(rows=1, cols=len(evidencias))   # python-docx agrega el párrafo final que pide Word
    for p in [p for p in celda._tc.findall(qn("w:p")) if p.getnext() is not None]:
        celda._tc.remove(p)                                    # los párrafos vacíos del formato, antes de la tabla
    for c, (n, imagen) in zip(interna.rows[0].cells, evidencias):
        c.width = Emu(columna)
        titulo = c.paragraphs[0]
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run(f"MEJORA {n}")
        run.bold, run.font.name, run.font.size, run.font.color.rgb = True, FUENTE, Pt(12), RGBColor(0xFF, 0, 0)
        foto = c.add_paragraph()
        foto.alignment = WD_ALIGN_PARAGRAPH.CENTER
        info = ImagenDocx.from_blob(imagen)
        ancho_img = min(columna - int(Cm(0.4)), int(alto_max * info.px_width / info.px_height))  # que no pase de página
        foto.add_run().add_picture(io.BytesIO(imagen), width=Emu(ancho_img))


# plantilla = bytes del formato oficial; mejoras = filas de Mejora (EJECUTADA), en orden.
# marcas=True: Word interactivo con `bloques` bloques editables (las mejoras no se escriben).
# evidencias = [(n, imagen)] para el recuadro "Evidencia" (también en el Word interactivo: es solo para ver).
def generar_docx_mejoras(plantilla: bytes, ctx: dict, mejoras: list, fecha: date | None = None,
                         marcas: bool = False, bloques: int = 0, evidencias: list | None = None) -> bytes:
    doc = Document(io.BytesIO(plantilla))
    if doc.tables:
        _llenar_cabecera(doc.tables[0], cabecera(ctx, fecha))
    if len(doc.tables) >= 2:
        if marcas:
            _marcar_mejoras(doc.tables[1], max(bloques, len(mejoras)))
        else:
            _llenar_mejoras(doc.tables[1], mejoras)
    _llenar_evidencia(doc, evidencias or [])
    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()
