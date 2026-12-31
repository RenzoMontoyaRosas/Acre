# Endpoints de la Medición de Resultados del Estudiante (carpeta 03): el Excel oficial editable en la
# web (con sus fórmulas calculadas en Python, documentos/formulas.py) y el Word 3.1 con sus tablas
# llenas desde el Excel. Datos: fila F3 de la sección (base/txt/resultados/, ver app/modelo.py).
import io
import random
import zipfile
from datetime import date, timedelta
from typing import Optional

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

from app import catalogos, ia, modelo
from app.comun import HTML, MIME_DOCX, PLANTILLA_INDICACIONES, PLANTILLA_RESULTADOS, XLSX, respuesta_archivo
from documentos import resultados as R

router = APIRouter()


def _plantilla() -> R.Plantilla:
    return R.Plantilla.de(modelo.leer_plantilla(PLANTILLA_RESULTADOS)["bContenido"])


# Al arrancar (main.py): si falta el archivo, el aviso sale igual al abrir la pestaña.
def precargar():
    try:
        _plantilla()
    except Exception:
        pass


def _guardado(nCodSec: str, p: R.Plantilla) -> tuple[dict, dict, bool]:
    """(celdas, correcciones del Word, ¿ya se guardó?) de la sección. Un curso nuevo parte de la
    plantilla sin los estudiantes de muestra."""
    datos = modelo.leer_resultados(nCodSec)
    if not datos:
        return R.entradas_iniciales(p), {}, False
    return R.limpiar_entradas(p, datos.get("celdas") or {}), _word(datos.get("word")), True


def _word(word) -> dict:
    return {str(k)[:40]: str(v)[:4000] for k, v in (word or {}).items() if isinstance(k, str)} \
        if isinstance(word, dict) else {}


class ResultadosIn(BaseModel):
    celdas: Optional[dict] = None   # {hoja: {"C8": "texto"}}; None = lo guardado
    word: Optional[dict] = None     # {id: texto} correcciones del Word 3.1; None = lo guardado
    hoja: int = 0                   # pestaña del Excel que se muestra al armarlo


def _datos(nCodSec: str, body: ResultadosIn | None):
    modelo.seccion(nCodSec)  # 404 si no existe
    p = _plantilla()
    celdas, word, guardado = _guardado(nCodSec, p)
    if body is not None and body.celdas is not None:
        celdas = R.limpiar_entradas(p, body.celdas)
    if body is not None and body.word is not None:
        word = _word(body.word)
    return p, celdas, word, guardado


@router.get("/api/secciones/{nCodSec}/resultados")
def obtener_resultados(nCodSec: str):
    p, celdas, word, guardado = _datos(nCodSec, None)
    return {"celdas": celdas, "word": word, "bGuardado": guardado, "hojas": p.visibles,
            "editables": R.EDITABLES}


@router.put("/api/secciones/{nCodSec}/resultados")
def guardar_resultados(nCodSec: str, body: ResultadosIn):
    p, celdas, word, _ = _datos(nCodSec, body)
    modelo.guardar_resultados(nCodSec, celdas, word)
    return {"ok": True, "bGuardado": True}


# El Excel como página editable (con lo que viene en el cuerpo: así no se pierde lo que no se guardó).
@router.post("/api/secciones/{nCodSec}/resultados/editable")
def excel_editable(nCodSec: str, body: ResultadosIn):
    p, celdas, _, _ = _datos(nCodSec, body)
    return respuesta_archivo(R.html_editable(p, celdas, body.hoja), HTML)


@router.get("/api/secciones/{nCodSec}/resultados/editable")
def excel_editable_guardado(nCodSec: str, hoja: int = 0):
    p, celdas, _, _ = _datos(nCodSec, None)
    return respuesta_archivo(R.html_editable(p, celdas, hoja), HTML)


# Lo que cambia al recalcular: texto y colores de las celdas con fórmula (sin volver a armar la página).
@router.post("/api/secciones/{nCodSec}/resultados/calcular")
def recalcular(nCodSec: str, body: ResultadosIn):
    p, celdas, _, _ = _datos(nCodSec, body)
    return R.parche(p, celdas)


def _nombre(nCodSec: str, detalle: str, extension: str) -> str:
    ctx = modelo.seccion(nCodSec)
    # Manual de nomenclatura: STUDENT_OUTCOMES_<CURSO>_ABET_<PERIODO>
    return catalogos.nombre_archivo("STUDENT", detalle, ctx["cNomCorto"], ctx["cPeriodo"], extension)


# El Excel descargado es la plantilla oficial tal cual con los datos (pura, pedido del docente), con solo las
# fórmulas internas corregidas (Rango en % y hoja oculta A) para que Excel calcule lo mismo que la web;
# ?formato=sistema da la versión de antes (además semáforo 75/85 y filas vacías ocultas).
@router.get("/api/secciones/{nCodSec}/resultados/xlsx")
def descargar_excel(nCodSec: str, formato: str = "pura"):
    p, celdas, _, _ = _datos(nCodSec, None)
    try:
        contenido = R.generar_xlsx(p, celdas, pura=formato != "sistema")
    except Exception as e:
        raise HTTPException(400, f"No se pudo llenar el Excel de Medición: {e}")
    return respuesta_archivo(contenido, XLSX, _nombre(nCodSec, "OUTCOMES", "xlsx"), descargar=True)


# ---------------------------------------------------------------- Word 3.1 (Indicaciones)
def _word_31() -> bytes:
    return modelo.leer_plantilla(PLANTILLA_INDICACIONES)["bContenido"]


@router.post("/api/secciones/{nCodSec}/resultados/word/editable")
def word_editable(nCodSec: str, body: ResultadosIn):
    p, celdas, word, _ = _datos(nCodSec, body)
    return respuesta_archivo(R.word_31_editable(_word_31(), p, celdas, word), HTML)


@router.get("/api/secciones/{nCodSec}/resultados/docx")
def descargar_word(nCodSec: str):
    p, celdas, word, _ = _datos(nCodSec, None)
    contenido = R.word_31_docx(_word_31(), p, celdas, word)
    return respuesta_archivo(contenido, MIME_DOCX, _nombre(nCodSec, "OUTCOMES_INFORME", "docx"), descargar=True)


# ---------------------------------------------------------------- descarga de todo
# Todo resuelto en un .zip: el Excel de Medición (con sus resultados) y el Word 3.1, de lo guardado.
@router.get("/api/secciones/{nCodSec}/resultados/zip")
def descargar_todo(nCodSec: str):
    p, celdas, word, _ = _datos(nCodSec, None)
    try:
        excel = R.generar_xlsx(p, celdas, pura=True)
    except Exception as e:
        raise HTTPException(400, f"No se pudo llenar el Excel de Medición: {e}")
    salida = io.BytesIO()
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(_nombre(nCodSec, "OUTCOMES", "xlsx"), excel)
        z.writestr(_nombre(nCodSec, "OUTCOMES_INFORME", "docx"), R.word_31_docx(_word_31(), p, celdas, word))
    return respuesta_archivo(salida.getvalue(), "application/zip", _nombre(nCodSec, "OUTCOMES", "zip"), descargar=True)


# ---------------------------------------------------------------- acciones de mejora con IA
class AccionesIAIn(BaseModel):
    celdas: Optional[dict] = None          # lo que hay en el editor (sin guardar)
    fila: Optional[int] = None             # 5-16: solo esa acción; None = todas las de la hoja
    instrucciones: Optional[str] = None    # prompt libre del docente


def _silabo_para_ia(nCodSec: str):
    """Sumilla, competencias y unidades del curso (como en Mejoras); sin sílabo, la IA trabaja sin él."""
    from app.rutas_gestion import _silabo_con_sumilla  # aquí: rutas_gestion es otro módulo de rutas
    try:
        return _silabo_con_sumilla(nCodSec)
    except HTTPException:
        return None


# Acciones de Mejora (hoja del Excel, E5:E16) escritas por la IA a partir de los resultados de cada
# capacidad: porcentaje por nivel, nivel de logro e instrumentos (ia.generar_acciones_mejora). No guarda:
# devuelve {"cambios": {"E5": texto}, "analisis": {k: texto}} para el editor.
@router.post("/api/secciones/{nCodSec}/resultados/acciones-ia")
def acciones_ia(nCodSec: str, body: AccionesIAIn):
    p, celdas, _, _ = _datos(nCodSec, ResultadosIn(celdas=body.celdas))
    return _acciones_ia(nCodSec, p, celdas, body.fila, body.instrucciones)


def fecha_estimada(cPeriodo: str, i: int, rng: random.Random) -> str:
    """Fecha para completar la i-ésima acción (0-2) de una capacidad, en el semestre del curso: impar (I) =
    enero a junio, par (II) = julio a diciembre. Las 3 se reparten a 1/4, 1/2 y 3/4 del semestre (± una semana)
    y caen de lunes a viernes. Texto "dd/mm/aaaa" (así lo convierte el Excel a fecha)."""
    anio, sem = modelo.anio_sem(cPeriodo)
    try:
        anio = int(anio)
    except ValueError:
        anio = date.today().year
    inicio, fin = (date(anio, 1, 1), date(anio, 6, 30)) if sem == "1" else (date(anio, 7, 1), date(anio, 12, 31))
    dia = inicio + timedelta(days=round((fin - inicio).days * (i + 1) / 4) + rng.randint(-7, 7))
    while dia.weekday() >= 5:
        dia += timedelta(days=1)
    return f"{min(max(dia, inicio), fin):%d/%m/%Y}"


def _acciones_ia(nCodSec: str, p, celdas: dict, fila: int | None = None, instrucciones: str | None = None) -> dict:
    """Lo de acciones_ia: HTTPException si no se puede."""
    calc, _ = R.calcular(p, celdas)
    datos = R.datos_excel(p, calc)
    # la descripción y los porcentajes salen de Resultados Porcentuales, por el código de la capacidad
    capacidades = {c["codigo"]: (r, c) for r in datos["resultados"] for c in r["capacidades"]}
    grupos, vistas, verdes = [], {}, []
    for a in datos["acciones"]:
        filas = [5 + 3 * a["k"] + i for i in range(3)]
        actuales = [str(calc.valor(R.ACCIONES, f, 5) or "").strip() for f in filas]
        # la plantilla a veces repite una capacidad en dos grupos (empates de nivel): la IA lo sabe y no repite
        repetida = vistas.get(a["codigo"])
        vistas.setdefault(a["codigo"], []).extend(t for t in actuales if t)
        # sin capacidad válida (la plantilla da #N/A o 0 cuando hay empates) no hay nada que analizar
        if a["codigo"] not in capacidades or a["nivel"] is None or (fila is not None and fila not in filas):
            continue
        if a["nivel"] > R.SEMAFORO_VERDE:  # verde: no lleva acciones de mejora (solo rojos y amarillos)
            if fila is not None:
                raise HTTPException(400, f"La capacidad {a['codigo']} está en verde (más de "
                                         f"{round(R.SEMAFORO_VERDE * 100)}%): no lleva acciones de mejora.")
            verdes += filas
            continue
        res, cap = capacidades[a["codigo"]]
        grupos.append({
            "k": a["k"], "resultado": res["nombre"] or a["resultado"], "codigo": a["codigo"],
            "desc": cap["desc"] or a["desc"], "nivel": a["nivel"], "n": cap["n"], "pct": cap["pct"],
            "instrumentos": cap["instrumentos"],
            "actuales": actuales, "repetida": list(repetida or []),
            "pedir": [filas.index(fila)] if fila is not None else [0, 1, 2]})
    if not grupos:
        if verdes:
            return {"cambios": {f"{col}{f}": "" for f in verdes for col in "EF"}, "analisis": {}, "capacidades": {}}
        raise HTTPException(400, "Todavía no hay capacidades medidas en Acciones de Mejora: llena Instrumentos "
                                 "(con sus X) y Nota de Estudiantes." if fila is None else
                                 "Esa fila no tiene una capacidad medida.")
    try:
        salida = ia.generar_acciones_mejora(modelo.seccion(nCodSec), _silabo_para_ia(nCodSec), grupos,
                                            R.SEMAFORO_AMARILLO, (instrucciones or "").strip() or None,
                                            verde=R.SEMAFORO_VERDE)
    except RuntimeError as e:
        raise HTTPException(502, str(e))
    cambios = {f"{col}{f}": "" for f in verdes for col in "EF"}  # las verdes quedan sin acciones ni fechas
    cPeriodo, rng = modelo.seccion(nCodSec)["cPeriodo"], random.Random()
    for g in salida:
        for i, texto in g["acciones"].items():
            f = 5 + 3 * g["k"] + i
            cambios[f"E{f}"] = texto
            # fecha estimada para hacerla, en el semestre del curso; al cambiar una sola, la que ya tenía queda
            if fila is None or calc.valor(R.ACCIONES, f, 6) in (None, ""):
                cambios[f"F{f}"] = fecha_estimada(cPeriodo, i, rng)
    return {"cambios": cambios, "analisis": {g["k"]: g["analisis"] for g in salida if g["analisis"]},
            "capacidades": {g["k"]: {"codigo": g["codigo"], "nivel": g["nivel"]} for g in grupos}}
