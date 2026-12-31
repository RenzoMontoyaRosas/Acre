# Endpoints de gestión: secciones (selector), información general del curso, Mejoras
# (doc 04: datos + IA + Word oficial llenado), Currículum del docente (doc 02: Word editable y
# CV subido -> extraído) y catálogo de Student Outcomes.
# Datos: base/Acreditacion.xlsx + base/txt (ver app/modelo.py).
import hashlib
import io
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Optional

from fastapi import APIRouter, File, HTTPException, UploadFile
from pydantic import BaseModel

from app import base, catalogos, modelo
from app.comun import (MIME_DOCX, PLANTILLA_FORMATO_MEJORAS, TAMANO_MAXIMO_ARCHIVO, como_vista, mime_de,
                       respuesta_archivo)
from app.ia import PROMPT_MEJORAS, generar_fila_mejora, generar_propuestas
from documentos.cv import LISTAS, generar_docx_cv, nombre_docente, normalizar_cv
from documentos.cv_subido import RUBROS, cv_a_abet, parsear_cv, unir_enlaces
from documentos.mejoras import cabecera, generar_docx_mejoras
from documentos.ucsm import ucsm_a_abet

router = APIRouter()


# ======================================================================= secciones y cursos
# Contexto completo (curso, docente, periodo) para poblar el selector del frontend.
@router.get("/api/secciones")
def listar_secciones():
    return modelo.listar_secciones()


@router.get("/api/cursos")
def listar_cursos():
    return base.leer().get("CURSOS", [])


@router.get("/api/docentes")
def listar_docentes():
    return base.leer().get("DOCENTES", [])


# I. Información general: vive en la hoja CURSOS, pero se edita junto al sílabo.
class CursoInfoGeneralIn(BaseModel):
    nSemestre: Optional[int] = None
    nCreditos: Optional[int] = None
    nHorasTeo: int = 0
    nHorasPra: int = 0
    nHorasLab: int = 0
    cCondicion: Optional[str] = None
    cPrerrequisitos: Optional[str] = None


@router.put("/api/secciones/{nCodSec}/curso")
def actualizar_info_general(nCodSec: str, body: CursoInfoGeneralIn):
    b = body
    return modelo.actualizar_curso(modelo.seccion(nCodSec)["cCodCur"], {
        "SEMESTRE": b.nSemestre, "CREDITOS": b.nCreditos, "CT": b.nHorasTeo, "CP": b.nHorasPra, "CL": b.nHorasLab,
        "CONDICION": b.cCondicion, "PRERREQUISITOS": b.cPrerrequisitos})


# ======================================================================= mejoras (doc 04)
class MejoraIn(BaseModel):
    nNumero: int
    cTipo: str                          # PROPUESTA | EJECUTADA
    cDescripcion: str
    cCausa: Optional[str] = None
    cResultado: Optional[str] = None
    cAporte: Optional[str] = None       # '1,4a,7' — validado contra catalogos.py
    cOtroAporte: Optional[str] = None
    cRutaEvidencia: Optional[str] = None
    nCodMejOrigen: Optional[str] = None
    cSugeridoIA: Optional[dict] = None  # lo que propuso la IA (si se usó) -> la fila queda VERIFICADO


def _datos_mejora(body: MejoraIn) -> dict:
    datos = body.model_dump()
    if datos["cAporte"]:  # '1, 4A ' -> '1,4a'
        datos["cAporte"] = ",".join(c.strip().lower() for c in datos["cAporte"].split(",") if c.strip()) or None
    if datos["cAporte"]:
        try:
            catalogos.validar_aporte(datos["cAporte"])
        except ValueError as e:
            raise HTTPException(400, str(e))
    if datos["cTipo"] not in ("PROPUESTA", "EJECUTADA"):
        raise HTTPException(400, "cTipo debe ser PROPUESTA o EJECUTADA")
    if not 1 <= datos["nNumero"] <= 99:
        raise HTTPException(400, "El número de mejora va de 1 a 99")
    if datos["cTipo"] == "PROPUESTA":  # una PROPUESTA aún no tiene resultados, evidencia ni origen
        datos.update(cResultado=None, cRutaEvidencia=None, nCodMejOrigen=None)
    if not (datos["cDescripcion"] or "").strip():
        raise HTTPException(400, "Falta la mejora o cambio (descripción)")
    datos["cEstadoIA"] = "VERIFICADO" if datos["cSugeridoIA"] else "MANUAL"  # guardado por el docente = revisado
    return datos


@router.get("/api/secciones/{nCodSec}/mejoras")
def listar_mejoras(nCodSec: str):
    return modelo.listar_mejoras(nCodSec)


# Agrega la mejora; si ya existe el mismo número y tipo en la sección, la ACTUALIZA.
@router.post("/api/secciones/{nCodSec}/mejoras", status_code=201)
def crear_mejora(nCodSec: str, body: MejoraIn):
    return modelo.guardar_mejora(nCodSec, _datos_mejora(body))


@router.put("/api/mejoras/{nCodMej}")
def actualizar_mejora(nCodMej: str, body: MejoraIn):
    return modelo.actualizar_mejora(nCodMej, _datos_mejora(body))


@router.delete("/api/mejoras/{nCodMej}", status_code=204)
def eliminar_mejora(nCodMej: str):
    modelo.eliminar_mejora(nCodMej)


# Sumilla (txt del curso) + competencias/unidades del sílabo de la sección; 400 si no hay sumilla.
def _silabo_con_sumilla(nCodSec: str) -> dict:
    silabo = modelo.leer_silabo(modelo.seccion(nCodSec))
    if not silabo.get("cSumilla") and silabo.get("cDatosUcsm"):  # sumilla solo en la extracción completa
        extraido = ucsm_a_abet(silabo["cDatosUcsm"])
        silabo = {**silabo, **{c: silabo.get(c) or extraido.get(c) for c in ("cSumilla", "cCompetencias", "cUnidades")}}
    if not (silabo.get("cSumilla") or "").strip():
        raise HTTPException(400, "Este curso no tiene sumilla: escríbela en base/txt (columna SUMILLA de CURSOS) "
                                 'o sube su sílabo UCSM en la pestaña "Sílabo".')
    return silabo


class MejoraIAIn(BaseModel):
    cTipo: str = "EJECUTADA"
    cDescripcion: Optional[str] = None  # si viene, la IA la respeta y rehace causas/resultados/aporte
    cInstrucciones: Optional[str] = None  # prompt libre del docente para la IA
    nNumero: Optional[int] = None  # la fila que se está editando (no se lista como "ya registrada")


# Borrador de IA para una tarjeta (no guarda nada: el docente revisa y guarda).
@router.post("/api/secciones/{nCodSec}/mejoras/ia")
def generar_mejora_ia(nCodSec: str, body: MejoraIAIn):
    ctx = modelo.seccion(nCodSec)
    silabo = _silabo_con_sumilla(nCodSec)
    existentes = [m for m in modelo.listar_mejoras(nCodSec, ctx)
                  if not (m["nNumero"] == body.nNumero and m["cTipo"] == body.cTipo)]
    try:
        return generar_fila_mejora(ctx, body.cTipo, (body.cDescripcion or "").strip() or None, silabo,
                                   (body.cInstrucciones or "").strip() or None, existentes)
    except RuntimeError as e:
        raise HTTPException(502, str(e))


# Prompt predeterminado: base/txt/prompts/P0001.txt (si no existe se crea con el del sistema).
def _prompt_predeterminado() -> str:
    texto = base.leer_txt(modelo.PROMPT_MEJORAS_ARCHIVO, base.PROMPTS)
    if not texto:
        base.escribir_txt(modelo.PROMPT_MEJORAS_ARCHIVO, PROMPT_MEJORAS, base.PROMPTS)
        texto = PROMPT_MEJORAS
    return texto


@router.get("/api/mejoras/prompt")
def prompt_mejoras():
    return {"prompt": _prompt_predeterminado()}


# El prompt original del sistema (botón "Restaurar"): no lee ningún txt.
@router.get("/api/mejoras/prompt/sistema")
def prompt_sistema():
    return {"prompt": PROMPT_MEJORAS}


# El prompt de la sección: el txt de la columna PROMPT de su fila F4 (o el predeterminado).
@router.get("/api/secciones/{nCodSec}/mejoras/prompt")
def prompt_de_seccion(nCodSec: str):
    return {"prompt": modelo.prompt_de_seccion(nCodSec) or _prompt_predeterminado()}


class PromptIn(BaseModel):
    cPrompt: str


# Guarda el prompt editado en su txt (base/txt/prompts/). Si varias secciones usan el mismo
# archivo (p.ej. P0001.txt), el cambio vale para todas.
@router.put("/api/secciones/{nCodSec}/mejoras/prompt")
def guardar_prompt(nCodSec: str, body: PromptIn):
    if not body.cPrompt.strip():
        raise HTTPException(400, "El prompt está vacío")
    archivo = modelo.guardar_prompt_de_seccion(nCodSec, body.cPrompt)
    usan = sum(1 for s in modelo.listar_secciones() if modelo.prompt_archivo(s["nCodSec"]) == archivo)
    return {"archivo": archivo, "secciones": usan}


class PropuestasIAIn(BaseModel):
    cPrompt: Optional[str] = None  # vacío = el de la fila (columna PROMPT) o el predeterminado


# Sumilla + mejoras anteriores del curso -> 2 propuestas (mejora, causa, resultado, aporte).
# No guarda nada: el formulario las muestra para revisar.
@router.post("/api/secciones/{nCodSec}/mejoras/ia/propuestas")
def generar_propuestas_ia(nCodSec: str, body: PropuestasIAIn):
    silabo = _silabo_con_sumilla(nCodSec)
    prompt = (body.cPrompt or "").strip() or modelo.prompt_de_seccion(nCodSec) or _prompt_predeterminado()
    try:
        return generar_propuestas(prompt, silabo["cSumilla"], modelo.mejoras_del_curso(nCodSec))
    except RuntimeError as e:
        raise HTTPException(502, str(e))


# Curso, horas, docente y fecha del formato (solo lectura en Mejoras).
@router.get("/api/secciones/{nCodSec}/mejoras/cabecera")
def cabecera_mejoras(nCodSec: str):
    return cabecera(modelo.seccion(nCodSec))


# Imágenes de evidencia de las mejoras: base/evidencias/<archivo>, donde <archivo> es la "Ruta evidencia" de la
# mejora (cRutaEvidencia; .png o .jpg). Devuelve [(n, bytes)] con n = número de la mejora en el formato.
DIR_EVIDENCIAS = base.DIR_BASE / "evidencias"


def _evidencias(ejecutadas: list) -> list:
    salida = []
    for n, m in enumerate(ejecutadas, 1):
        nombre = Path(m.get("cRutaEvidencia") or "").name
        ruta = DIR_EVIDENCIAS / nombre
        if nombre and ruta.suffix.lower() in (".png", ".jpg", ".jpeg") and ruta.is_file():
            salida.append((n, ruta.read_bytes()))
    return salida


# El formato oficial de Mejoras llenado con la sección, sus mejoras EJECUTADAS y sus evidencias.
def _docx_mejoras(nCodSec: str, marcas: bool = False, bloques: int = 0) -> tuple[bytes, dict]:
    plantilla = modelo.leer_plantilla(PLANTILLA_FORMATO_MEJORAS)
    ctx = modelo.contexto(nCodSec)
    ejecutadas = [m for m in modelo.listar_mejoras(nCodSec) if m["cTipo"] == "EJECUTADA"]
    try:
        return generar_docx_mejoras(plantilla["bContenido"], ctx, [] if marcas else ejecutadas, marcas=marcas,
                                    bloques=bloques, evidencias=_evidencias(ejecutadas)), ctx
    except Exception as e:
        raise HTTPException(400, f"No se pudo llenar el formato de Mejoras: {e}")


@router.get("/api/secciones/{nCodSec}/mejoras/docx")
def descargar_mejoras_docx(nCodSec: str):
    contenido, ctx = _docx_mejoras(nCodSec)
    nombre = catalogos.nombre_archivo("INFORME", "MEJORAS", ctx["cNomCorto"], ctx["cPeriodo"], "docx")  # manual: INFORME_MEJORAS_<CURSO>_ABET_<PERIODO>
    return respuesta_archivo(contenido, MIME_DOCX, nombre, descargar=True)


# Lo mismo que /mejoras/docx, como página HTML para el visor.
@router.get("/api/secciones/{nCodSec}/mejoras/docx/vista")
def ver_mejoras_docx(nCodSec: str):
    return respuesta_archivo(*como_vista(_docx_mejoras(nCodSec)[0], MIME_DOCX))


# Word interactivo: el formato con la cabecera llena y `bloques` bloques de mejora con marcas ⟦...⟧.
@router.get("/api/secciones/{nCodSec}/mejoras/docx/editable")
def ver_mejoras_editable(nCodSec: str, bloques: int = 2):
    return respuesta_archivo(*como_vista(_docx_mejoras(nCodSec, marcas=True, bloques=min(max(bloques, 0), 99))[0], MIME_DOCX))


# ======================================================================= currículum (doc 02)
# El CV del docente de la sección, del año de la sección (uno por docente y año: app/modelo.py).
class CvIn(BaseModel):
    cNombre: Optional[str] = None
    aGrados: list[str] = []
    aTitulos: list[str] = []
    aColegiatura: list[str] = []
    aExpAcademica: list[str] = []
    aExpProfesional: list[str] = []
    aOrganizaciones: list[str] = []
    aPremios: list[str] = []
    aOtrasAcademicas: list[str] = []
    aPublicaciones: list[str] = []
    aCongresos: list[str] = []
    aOtras: list[str] = []
    aIdiomas: list[str] = []
    aEnlaces: list[dict] = []


# Lo extraído del CV subido (cDatosCv) no viaja con el CV: se pide aparte (/cv/extraido).
def _cv_para_web(cv: dict) -> dict:
    return {k: v for k, v in cv.items() if k != "cDatosCv"}


@router.get("/api/secciones/{nCodSec}/cv")
def obtener_cv(nCodSec: str):
    return _cv_para_web(modelo.leer_cv(modelo.seccion(nCodSec)))


@router.put("/api/secciones/{nCodSec}/cv")
def guardar_cv(nCodSec: str, body: CvIn):
    return _cv_para_web(modelo.guardar_cv(modelo.seccion(nCodSec), body.model_dump()))


@router.get("/api/secciones/{nCodSec}/cv/docx")
def descargar_cv_docx(nCodSec: str):
    ctx = modelo.seccion(nCodSec)
    contenido = generar_docx_cv(modelo.leer_cv(ctx))
    # Manual de nomenclatura: CV_APELLIDOS_NOMBRES_ABET_2026 (único archivo anual, sin semestre)
    persona = modelo.nombre_corto(f"{ctx.get('cApellidos') or ''} {ctx.get('cNombres') or ''}".strip()
                                  or ctx.get("cNombreDocente") or "DOCENTE")
    return respuesta_archivo(contenido, MIME_DOCX, f"CV_{persona}_ABET_{ctx['nAnio']}.docx", descargar=True)


# Word interactivo: el formato con una marca ⟦cv:campo⟧ en cada celda (la web pone ahí la lista editable).
@router.get("/api/secciones/{nCodSec}/cv/docx/editable")
def ver_cv_editable(nCodSec: str):
    return respuesta_archivo(*como_vista(generar_docx_cv({}, marcas=True), MIME_DOCX))


# ----------------------------------------------------------------------- CV subido (PDF o Word)
# Como el sílabo UCSM: el docente sube su CV, se extrae todo (documentos/cv_subido.py), se guarda el
# archivo (base/cv_subidos/) con lo extraído y se llenan las filas del CV ABET que el CV trae (las que
# no trae quedan como estaban). Si el MISMO archivo ya estaba guardado (mismo SHA-256) no se pisa lo
# editado: solo se actualizan las filas que el docente no tocó (siguen igual a la extracción
# anterior) o que están vacías.
_FILAS_CV = ["cNombre", *LISTAS]


def _tipo_cv(contenido: bytes) -> str:
    if contenido.startswith(b"%PDF"):
        return "pdf"
    if contenido.startswith(b"PK"):
        try:
            with zipfile.ZipFile(io.BytesIO(contenido)) as z:
                if "word/document.xml" in z.namelist():
                    return "docx"
        except zipfile.BadZipFile:
            pass
    if contenido.startswith(b"\xd0\xcf\x11\xe0"):
        raise HTTPException(400, "Es un Word antiguo (.doc): ábrelo en Word, guárdalo como .docx o PDF y vuelve a subirlo.")
    raise HTTPException(400, "El CV debe ser PDF o Word (.docx).")


# ¿El nombre del CV es el del docente del curso? (al menos 2 nombres/apellidos en común)
def _aviso_docente(ctx: dict, nombre: str | None) -> str | None:
    if not nombre:
        return None
    propios = {t for t in modelo.clave_nombre(f"{ctx.get('cApellidos') or ''} {ctx.get('cNombres') or ''}").split() if len(t) >= 3}
    comunes = propios & set(modelo.clave_nombre(nombre).split())
    if not propios or len(comunes) >= min(2, len(propios)):
        return None
    return f"El CV es de {nombre} y el docente del curso es {nombre_docente(ctx)}: revisa que sea su CV."


@router.post("/api/secciones/{nCodSec}/cv/subir")
async def subir_cv(nCodSec: str, archivo: UploadFile = File(...)):
    contenido = await archivo.read()
    if len(contenido) > TAMANO_MAXIMO_ARCHIVO:
        raise HTTPException(400, "El archivo supera los 20 MB")
    extension = _tipo_cv(contenido)
    ctx = modelo.seccion(nCodSec)
    actual = modelo.leer_cv(ctx)
    sha = hashlib.sha256(contenido).hexdigest()
    duplicado = actual.get("cSha256Cv") == sha
    try:
        extraido = parsear_cv(contenido)
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el CV: {e}")
    if not extraido["filas"]:
        raise HTTPException(400, "No se encontró texto en el CV. Si es un PDF escaneado (imagen), súbelo en Word "
                                 "o como un PDF con texto.")

    nuevo = normalizar_cv({c: extraido.get(c) or ([] if c != "cNombre" else "") for c in _FILAS_CV})
    anterior = normalizar_cv(cv_a_abet(actual["cDatosCv"])) if duplicado and actual.get("cDatosCv") else {}
    cv, actualizados = {c: actual.get(c) for c in _FILAS_CV}, []
    for campo in _FILAS_CV:
        valor = nuevo.get(campo)
        if valor in (None, "", []) or valor == cv[campo]:
            continue
        if campo == "aEnlaces":
            valor = unir_enlaces(cv[campo], valor, pisar=not duplicado)
            if valor == cv[campo]:
                continue
        elif duplicado and cv[campo] not in (None, "", []) and cv[campo] != anterior.get(campo):
            continue  # el docente lo editó después de subir este mismo CV: no se pisa
        cv[campo] = valor
        actualizados.append(RUBROS[campo])

    archivo_cv = modelo.nombre_cv_subido(ctx, extension)
    previo = actual.get("cArchivoCv")  # mismo docente y año con otra extensión (.pdf -> .docx): se reemplaza
    base.guardar_cv_subido(archivo_cv, contenido,
                           reemplaza=previo if previo and previo.rsplit(".", 1)[0] == archivo_cv.rsplit(".", 1)[0] else None)
    guardado = modelo.guardar_cv(ctx, cv, subido={
        "cDatosCv": extraido["datosCv"], "dExtraidoCv": datetime.now().isoformat(timespec="seconds"),
        "cArchivoCv": archivo_cv, "cNombreArchivoCv": archivo.filename or f"cv.{extension}", "cSha256Cv": sha})

    aviso = _aviso_docente(ctx, extraido["datosCv"].get("nombre"))
    if duplicado:
        mensaje = (f"Este CV ya estaba guardado ({nombre_docente(ctx)} · {guardado['nAnio']}). "
                   + ("Se volvió a leer; se actualizó: " + ", ".join(actualizados) + "." if actualizados else "Está al día."))
    else:
        mensaje = (f'"{archivo.filename}" se guardó y se extrajeron sus datos. '
                   + ("Se llenó: " + ", ".join(actualizados) + "." if actualizados else "No cambió ninguna fila."))
    if aviso:
        mensaje += " Ojo: " + aviso
    return {"duplicado": duplicado, "cv": _cv_para_web(guardado), "datosCv": extraido["datosCv"],
            "mensaje": mensaje, "actualizados": actualizados, "bOtroDocente": bool(aviso),
            "avisos": ([aviso] if aviso else []) + extraido["avisos"], "resumen": extraido["resumen"]}


def _cv_subido(nCodSec: str) -> tuple[dict, bytes]:
    cv = modelo.leer_cv(modelo.seccion(nCodSec))
    if not cv.get("cArchivoCv"):
        raise HTTPException(404, "Este docente todavía no tiene un CV subido: usa «Subir CV» en la pestaña Currículum.")
    contenido = base.leer_cv_subido(cv["cArchivoCv"])
    if not contenido:
        raise HTTPException(404, "No se encuentra el archivo del CV subido (base/cv_subidos/): vuelve a subirlo "
                                 "(lo ya extraído no se pierde).")
    return cv, contenido


# El CV tal cual se subió (PDF o Word).
@router.get("/api/secciones/{nCodSec}/cv/subido")
def descargar_cv_subido(nCodSec: str, descargar: bool = False):
    cv, contenido = _cv_subido(nCodSec)
    return respuesta_archivo(contenido, mime_de(cv["cArchivoCv"]), cv.get("cNombreArchivoCv") or cv["cArchivoCv"], descargar)


# Para la columna de al lado: el PDF tal cual o el Word como página.
@router.get("/api/secciones/{nCodSec}/cv/subido/vista")
def ver_cv_subido(nCodSec: str):
    cv, contenido = _cv_subido(nCodSec)
    return respuesta_archivo(*como_vista(contenido, mime_de(cv["cArchivoCv"])))


# Todo lo extraído del CV subido + el mismo resumen/avisos que al subirlo.
@router.get("/api/secciones/{nCodSec}/cv/extraido")
def obtener_cv_extraido(nCodSec: str):
    ctx = modelo.seccion(nCodSec)
    cv = modelo.leer_cv(ctx)
    if not cv.get("cDatosCv"):
        raise HTTPException(404, "Este docente todavía no tiene un CV subido")
    traducido = cv_a_abet(cv["cDatosCv"])
    aviso = _aviso_docente(ctx, cv["cDatosCv"].get("nombre"))
    return {"cDatosCv": cv["cDatosCv"], "dExtraidoCv": cv.get("dExtraidoCv"), "cNombreArchivoCv": cv.get("cNombreArchivoCv"),
            "resumen": traducido["resumen"], "avisos": ([aviso] if aviso else []) + traducido["avisos"]}


# Los Student Outcomes vigentes (catalogos.py), para el selector de aporte.
@router.get("/api/catalogos/resultados-estudiante")
def catalogo_resultados():
    return catalogos.RESULTADOS_ESTUDIANTE[catalogos.TAXONOMIA_VIGENTE]
