# Endpoints del Sílabo: plantillas oficiales, sílabo UCSM (subir PDF -> crea curso/docentes/
# sección en el Excel -> extrae todo -> llena el Sílabo ABET) y Sílabo ABET (guardar campos,
# Word oficial llenado). Datos: base/Acreditacion.xlsx + base/txt (ver app/modelo.py).
import hashlib
import re
from datetime import datetime
from functools import lru_cache
from typing import Optional

from fastapi import APIRouter, File, HTTPException, UploadFile
from pydantic import BaseModel

from app import base, catalogos, modelo
from app.comun import MIME_DOCX, PDF, PLANTILLA_FORMATO_ABET, TAMANO_MAXIMO_ARCHIVO, como_vista, respuesta_archivo
from documentos.abet import generar_docx_silabo_abet
from documentos.ucsm import parsear_silabo_pdf_ucsm, prerrequisitos_validos, ucsm_a_abet

router = APIRouter()


# ======================================================================= formatos oficiales
# Los 15 archivos de la carpeta de formatos (base/archivos/, nombre original, intactos).
@router.get("/api/plantillas")
def listar_plantillas():
    return modelo.listar_plantillas()


# El archivo tal cual (descarga con su nombre original).
@router.get("/api/plantillas/{cCodPla}")
def descargar_plantilla(cCodPla: str, descargar: bool = False):
    fila = modelo.leer_plantilla(cCodPla)
    return respuesta_archivo(fila["bContenido"], fila["cTipoMime"], fila["cNombreArchivo"], descargar)


# Los formatos oficiales no cambian: su vista (el Excel de Resultados tarda 2-3 s) se arma una vez
# por archivo y la clave es el contenido, así un archivo reemplazado se vuelve a armar.
_vista_formato = lru_cache(maxsize=8)(como_vista)


# Para el visor: el PDF tal cual, el .docx o el .xlsx como página HTML.
@router.get("/api/plantillas/{cCodPla}/vista")
def ver_plantilla(cCodPla: str, paginas: bool = False):
    fila = modelo.leer_plantilla(cCodPla)
    return respuesta_archivo(*_vista_formato(fila["bContenido"], fila["cTipoMime"], paginas))


# ======================================================================= sección desde el UCSM
# Curso por código UCSM (COD_CUR o ALIAS) o por nombre sin tildes; si no existe, se crea
# en CURSOS con el código UCSM. Docentes: todos los de la tabla, por email (hoja DOCENTES).
# Sección: año/semestre del sílabo + curso + PRIMER docente + T, con sus filas F1 y F4.
# Periodo: "Semestre Par 2025" -> 2025-II (cronograma o, si no, el nombre del archivo).
_ROMANOS = {"I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"}


# 'LENGUAJES DE PROGRAMACIÓN I' -> 'Lenguajes de Programación I'.
def _nombre_bonito(nombre: str) -> str:
    return " ".join(p.upper() if p.upper() in _ROMANOS
                    else p.lower() if i > 0 and modelo.sin_tildes(p.upper()) in modelo._MINUSCULAS
                    else p[:1].upper() + p[1:].lower()
                    for i, p in enumerate(nombre.split()))


def periodo_del_silabo(datos: dict, nombre_archivo: str | None) -> str | None:
    for t in [(datos.get("investigacionFormativa") or {}).get("cronograma", ""),
              (datos.get("responsabilidadSocial") or {}).get("cronograma", ""), nombre_archivo or ""]:
        t = modelo.sin_tildes(t).upper()
        m = re.search(r"\b(IMPAR|PAR)\b\D{0,5}(\d{4})", t) or re.search(r"(\d{4})\D{0,5}\b(IMPAR|PAR)\b", t)
        if m:
            paridad, anio = (m.group(1), m.group(2)) if m.group(1) in ("PAR", "IMPAR") else (m.group(2), m.group(1))
            return f"{anio}-{'I' if paridad == 'IMPAR' else 'II'}"
    return None



# Campos de curso del UCSM -> columnas de la hoja CURSOS.
_CURSO_A_EXCEL = {"nSemestre": "SEMESTRE", "nCreditos": "CREDITOS", "nHorasTeo": "CT", "nHorasPra": "CP",
                  "nHorasLab": "CL", "cCondicion": "CONDICION", "cPrerrequisitos": "PRERREQUISITOS",
                  "cPlanEstudio": "PLAN"}


def _buscar_o_crear_curso(t, ident: dict, creados: list) -> str:
    codigo, nombre = (ident.get("codigo") or "").strip(), (ident.get("nombre") or "").strip()
    if not codigo and not nombre:
        raise HTTPException(400, "El PDF no trae nombre ni código de la asignatura: ¿es un sílabo UCSM?")
    cursos = t.hoja("CURSOS")
    for c in cursos:  # 1) por código (oficial o alias)
        alias = [a.strip() for a in (c.get("ALIAS") or "").split(",") if a.strip()]
        if codigo and (codigo == c["COD_CUR"] or codigo in alias):
            return c["COD_CUR"]
    for c in cursos:  # 2) por nombre, sin tildes ni mayúsculas
        if nombre and modelo.clave_nombre(c.get("DESCRIPCIÓN") or "") == modelo.clave_nombre(nombre):
            return c["COD_CUR"]
    if not codigo:
        raise HTTPException(400, f'No se encontró el código de la asignatura "{nombre}" en el PDF.')
    bonito = _nombre_bonito(nombre or codigo)
    cursos.append({"COD_CUR": codigo, "DESCRIPCIÓN": bonito, "NOM_CORTO": modelo.nombre_corto(nombre or codigo),
                   "PLAN": ident.get("planEstudio"), "SEMESTRE": ident.get("semestre"), "SUMILLA": f"{codigo}.txt"})
    creados.append(f"Curso {codigo} · {bonito}")
    return codigo


def _buscar_o_crear_docente(t, d: dict, creados: list) -> dict:
    docentes = t.hoja("DOCENTES")
    email = modelo.clave_email(d["email"])
    for x in docentes:
        if modelo.clave_email(x.get("EMAIL")) == email:
            if x.get("EMAIL") != email:  # corrige un correo guardado partido ('...edu.p e')
                x["EMAIL"] = email
            if not x.get("CATEGORIA") and d.get("categoria"):
                x["CATEGORIA"] = d["categoria"]
            return x
    apellidos, _, nombres = d["nombre"].partition(",")
    apellidos, nombres = apellidos.strip().title(), (nombres.strip() or "-").title()
    base_cod = re.sub(r"[^A-Z0-9]", "", modelo.sin_tildes(d["email"].split("@")[0]).upper()) or "DOC"
    usados = {x["COD_DOC"] for x in docentes}
    codigo, n = base_cod, 1
    while codigo in usados:  # código libre: JPEREZ, JPEREZ2, ...
        n += 1
        codigo = f"{base_cod}{n}"
    nuevo = {"COD_DOC": codigo, "NOMBRE": f"{nombres} {apellidos}".upper(), "APELLIDOS": apellidos,
             "NOMBRES": nombres, "EMAIL": email, "CATEGORIA": d.get("categoria")}
    docentes.append(nuevo)
    creados.append(f"Docente {apellidos}, {nombres}")
    return nuevo


# Devuelve (id de sección, lista de lo que se creó). No duplica nada.
def resolver_seccion(datos: dict, nombre_archivo: str | None) -> tuple[str, list]:
    creados = []
    if not (cPeriodo := periodo_del_silabo(datos, nombre_archivo)):
        raise HTTPException(400, 'No se pudo saber el periodo (p.ej. "Semestre Par 2025") ni por el PDF '
                                 'ni por el nombre del archivo. Renombra el archivo incluyendo "2025 Par" o '
                                 '"2026 Impar" y vuelve a subirlo.')
    if not (docentes := datos.get("docentes") or []):
        raise HTTPException(400, 'El PDF no trae la tabla "Docentes y jefes de práctica".')
    anio, sem = modelo.anio_sem(cPeriodo)
    with base.editar() as t:
        cod_cur = _buscar_o_crear_curso(t, datos.get("identificacion") or {}, creados)
        docs = [_buscar_o_crear_docente(t, d, creados) for d in docentes]  # todos (incluye JP)
        hoja = t.hoja(anio)
        # Si el curso ya tiene sección este semestre con uno de estos docentes (p.ej. el que se eligió
        # como docente a cargo), se usa esa; si no, una nueva con el primer docente del PDF.
        codigos = [d["COD_DOC"] for d in docs]
        ya = next((f["COD_DOC"] for f in hoja if f.get("COD_CUR") == cod_cur and str(f.get("SEM.") or "1") == sem
                   and (f.get("T/P") or "T") == "T" and f.get("COD_DOC") in codigos), None)
        elegido = next((d for d in docs if d["COD_DOC"] == ya), docs[0])
        clave = {"SEM.": sem, "COD_CUR": cod_cur, "COD_DOC": elegido["COD_DOC"], "T/P": "T"}
        sid = modelo.id_seccion(anio, clave)
        existentes = {(f.get("FORMATO") or "").upper() for f in hoja if modelo.id_seccion(anio, f) == sid}
        if not existentes:
            creados.append(f"Sección {cPeriodo} · {elegido['NOMBRE']}")
        for formato, prompt in ((modelo.F_SILABO, None), (modelo.F_MEJORAS, modelo.PROMPT_MEJORAS_ARCHIVO)):
            if formato not in existentes:
                hoja.append({"FORMATO": formato, **clave, "NOMBRE": elegido["NOMBRE"], "PROMPT": prompt,
                             "DATOS": base.siguiente_nombre("D", t, "DATOS")})
    return sid, creados


# Vuelca lo traducido del UCSM sobre CURSOS y el sílabo (F1). Solo pisa lo que el UCSM sí
# trajo. Con datos_ucsm (subida nueva) guarda además la extracción completa y el PDF.
def _aplicar_ucsm(sid: str, extraido: dict, datos_pdf: dict | None = None) -> dict:
    ctx = modelo.seccion(sid)
    cambios = {_CURSO_A_EXCEL[k]: v for k, v in (extraido.get("curso") or {}).items() if k in _CURSO_A_EXCEL}
    with base.editar() as t:
        for c in t.hoja("CURSOS"):
            if c["COD_CUR"] == ctx["cCodCur"]:
                c.update({k: v for k, v in cambios.items() if v not in (None, "")})
                alias = [a.strip() for a in (c.get("ALIAS") or "").split(",") if a.strip()]
                if extraido.get("cAlias") and extraido["cAlias"] != c["COD_CUR"] and extraido["cAlias"] not in alias:
                    c["ALIAS"] = ",".join(alias + [extraido["cAlias"]])
    campos = {c: extraido.get(c) for c in ("cSumilla", "cMetodologia", "cFormulaEval", "cDetalleEval", "cCompetencias",
                                           "cUnidades", "cLaboratorios", "cBibliografia", "cAporteResultados",
                                           "cResolucion")}
    if datos_pdf:
        campos.update(datos_pdf)
    return modelo.guardar_silabo(sid, campos, conservar=True)


# ======================================================================= sílabo UCSM
# Campos del Sílabo ABET que salen del UCSM. Al volver a subir el mismo PDF solo se reemplazan
# los que el docente no tocó (siguen igual a la extracción anterior) o están vacíos.
_CAMPOS_RELEER = {"cSumilla": "Sumilla", "cCompetencias": "Competencias", "cUnidades": "Unidades y temas",
                  "cMetodologia": "Metodología", "cDetalleEval": "Leyenda de evaluación",
                  "cBibliografia": "Bibliografía", "cResolucion": "Resolución"}


def _clave_campo(campo: str, valor):
    if valor in (None, "", [], {}):
        return None
    if campo == "cUnidades":
        return [((u.get("titulo") or "").strip(), tuple(t.strip() for t in u.get("temas") or []), u.get("horas"))
                for u in valor]
    if campo == "cBibliografia":
        return [((b.get("referencia") or "").strip(), b.get("tipo")) if isinstance(b, dict) else (str(b).strip(), None)
                for b in valor]
    if campo == "cCompetencias":
        return [str(c).strip() for c in valor]
    return str(valor).strip()


def _releer_duplicado(sec: dict, sil: dict, contenido: bytes, nombre: str | None) -> dict:
    sid = sec["nCodSec"]
    archivo_pdf = sil.get("cArchivoPdfUcsm") or catalogos.nombre_archivo("SILABO", "UCSM", sec["cNomCorto"], sec["cPeriodo"])
    recuperado = not base.leer_pdf_ucsm(archivo_pdf)
    if recuperado:  # el txt lo nombraba pero el archivo ya no estaba (p.ej. se copió el proyecto sin base/silabos_ucsm)
        base.guardar_pdf_ucsm(archivo_pdf, contenido)
    try:
        nuevo = parsear_silabo_pdf_ucsm(contenido)
    except Exception:
        nuevo = None
    actualizados = []
    campos = {"cArchivoPdfUcsm": archivo_pdf}
    if nuevo:
        anterior = ucsm_a_abet(sil["cDatosUcsm"]) if sil.get("cDatosUcsm") else {}
        campos.update({"cDatosUcsm": nuevo["datosUcsm"], "dExtraidoUcsm": datetime.now().isoformat(timespec="seconds")})
        for campo, etiqueta in _CAMPOS_RELEER.items():
            actual, nuevo_valor = _clave_campo(campo, sil.get(campo)), _clave_campo(campo, nuevo.get(campo))
            if nuevo_valor is not None and nuevo_valor != actual and (
                    actual is None or actual == _clave_campo(campo, anterior.get(campo))):
                campos[campo] = nuevo[campo]
                actualizados.append(etiqueta)
        with base.editar() as t:  # docentes del PDF (y correos corregidos)
            for d in nuevo["datosUcsm"].get("docentes") or []:
                _buscar_o_crear_docente(t, d, [])
    silabo = modelo.guardar_silabo(sid, campos, conservar=True)
    hechos = (["se recuperó el PDF"] if recuperado else []) + (
        ["se actualizó: " + ", ".join(actualizados)] if actualizados else [])
    mensaje = (f'Este sílabo UCSM ya estaba guardado ({sec["cNomCur"]} · {sec["cPeriodo"]}). '
               + (("Se volvió a leer: " + "; ".join(hechos) + ".") if hechos else "Está al día."))
    datos = silabo.get("cDatosUcsm")
    traducido = nuevo or (ucsm_a_abet(datos) if datos else {})
    return {"duplicado": True, "nCodSec": sid, "creados": [], "silabo": silabo, "mensaje": mensaje,
            "datosUcsm": datos, "avisos": traducido.get("avisos", []), "resumen": traducido.get("resumen", [])}


# Sube el sílabo UCSM (sin elegir sección), crea lo que falte, guarda la extracción
# completa y el PDF (base/archivos) y llena el Sílabo ABET. Si el mismo PDF ya está
# guardado no se re-extrae: responde duplicado=True y su sección.
@router.post("/api/silabo-ucsm")
async def subir_silabo_pdf_ucsm(archivo: UploadFile = File(...)):
    contenido = await archivo.read()
    if not contenido.startswith(b"%PDF"):
        raise HTTPException(400, "El archivo no es un PDF válido")
    if len(contenido) > TAMANO_MAXIMO_ARCHIVO:
        raise HTTPException(400, "El archivo supera los 20 MB")
    sha = hashlib.sha256(contenido).hexdigest()
    for s in modelo.listar_secciones():
        sil = modelo.leer_silabo(s)
        if sil.get("cSha256PdfUcsm") == sha:
            return _releer_duplicado(s, sil, contenido, archivo.filename)
    try:
        extraido = parsear_silabo_pdf_ucsm(contenido)
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el PDF: {e}")
    sid, creados = resolver_seccion(extraido["datosUcsm"], archivo.filename)
    sec = modelo.seccion(sid)  # nombre según el Manual de nomenclatura: SILABO_UCSM_<CURSO>_ABET_<PERIODO>.pdf
    archivo_pdf = catalogos.nombre_archivo("SILABO", "UCSM", sec["cNomCorto"], sec["cPeriodo"])
    base.guardar_pdf_ucsm(archivo_pdf, contenido)
    silabo = _aplicar_ucsm(sid, extraido, {
        "cRutaPdfUcsm": f"/api/secciones/{sid}/silabo/ucsm/pdf", "cDatosUcsm": extraido["datosUcsm"],
        "dExtraidoUcsm": datetime.now().isoformat(timespec="seconds"), "cArchivoPdfUcsm": archivo_pdf,
        "cNombrePdfUcsm": archivo.filename or "silabo_ucsm.pdf", "cSha256PdfUcsm": sha})
    mensaje = f'"{archivo.filename}" se guardó y se extrajeron sus datos.'
    if creados:
        mensaje += " Se creó: " + "; ".join(creados) + "."
    return {"duplicado": False, "nCodSec": sid, "creados": creados, "silabo": silabo,
            "datosUcsm": extraido["datosUcsm"], "mensaje": mensaje,
            "avisos": extraido["avisos"], "resumen": extraido["resumen"]}


# El PDF del sílabo UCSM tal cual se subió.
@router.get("/api/secciones/{nCodSec}/silabo/ucsm/pdf")
def ver_pdf_ucsm(nCodSec: str):
    sil = modelo.leer_silabo(modelo.seccion(nCodSec))
    if not sil.get("cArchivoPdfUcsm"):
        raise HTTPException(404, "Esta sección todavía no tiene un sílabo UCSM subido")
    contenido = base.leer_pdf_ucsm(sil["cArchivoPdfUcsm"])
    if not contenido:
        raise HTTPException(404, "No se encuentra el PDF guardado de este sílabo UCSM: vuelve a subirlo en la pestaña "
                                 '"Sílabo UCSM" (los datos ya extraídos no se pierden).')
    return respuesta_archivo(contenido, PDF)


# Todo lo extraído del sílabo UCSM + el mismo resumen/avisos que al subirlo.
@router.get("/api/secciones/{nCodSec}/silabo/ucsm")
def obtener_datos_ucsm(nCodSec: str):
    sil = modelo.leer_silabo(modelo.seccion(nCodSec))
    if not sil.get("cDatosUcsm"):
        raise HTTPException(404, "Esta sección todavía no tiene un sílabo UCSM extraído")
    traducido = ucsm_a_abet(sil["cDatosUcsm"])
    return {"cRutaPdfUcsm": sil["cRutaPdfUcsm"], "cDatosUcsm": sil["cDatosUcsm"], "dExtraidoUcsm": sil["dExtraidoUcsm"],
            "resumen": traducido["resumen"], "avisos": traducido["avisos"]}


# Vuelve a llenar el Sílabo ABET con los datos UCSM ya guardados, sin re-subir el PDF.
@router.post("/api/secciones/{nCodSec}/silabo/ucsm/aplicar")
def reaplicar_ucsm(nCodSec: str):
    sil = modelo.leer_silabo(modelo.seccion(nCodSec))
    if not sil.get("cDatosUcsm"):
        raise HTTPException(404, "Esta sección todavía no tiene un sílabo UCSM extraído")
    extraido = ucsm_a_abet(sil["cDatosUcsm"])
    return {"silabo": _aplicar_ucsm(nCodSec, extraido), "avisos": extraido["avisos"], "resumen": extraido["resumen"]}


# ======================================================================= docente a cargo
# Los docentes del sílabo UCSM de la sección (un curso teórico suele tener 3 o 4) y cuál está a cargo.
@router.get("/api/secciones/{nCodSec}/docentes")
def docentes_de_seccion(nCodSec: str):
    ctx = modelo.seccion(nCodSec)
    lista = (modelo.leer_silabo(ctx).get("cDatosUcsm") or {}).get("docentes") or []
    por_email = {modelo.clave_email(d.get("EMAIL")): d for d in base.leer().get("DOCENTES", []) if d.get("EMAIL")}
    salida = []
    for d in lista:
        x = por_email.get(modelo.clave_email(d.get("email")))
        salida.append({"cEmail": modelo.clave_email(d.get("email")), "cNombre": d.get("nombre"),
                       "cCategoria": d.get("categoria"),
                       "cRol": d.get("rol") or ("Jefe de prácticas" if "JEFE" in (d.get("categoria") or "").upper() else "Docente"),
                       "cCodDoc": x and x["COD_DOC"], "bActual": bool(x) and x["COD_DOC"] == ctx["cCodDoc"]})
    if salida and not any(d["bActual"] for d in salida):  # el docente actual no está en el PDF
        salida.insert(0, {"cEmail": modelo.clave_email(ctx.get("cEmail")), "cNombre": ctx["cNombreDocente"],
                          "cCategoria": None, "cRol": "Docente", "cCodDoc": ctx["cCodDoc"], "bActual": True})
    return salida


class DocenteIn(BaseModel):
    cEmail: str


# Cambia el docente a cargo de la sección (por su correo en el sílabo UCSM). Sus datos no se pierden;
# cambia el id de la sección (lleva el código del docente) y se devuelve el nuevo.
@router.put("/api/secciones/{nCodSec}/docente")
def cambiar_docente(nCodSec: str, body: DocenteIn):
    ctx = modelo.seccion(nCodSec)
    lista = (modelo.leer_silabo(ctx).get("cDatosUcsm") or {}).get("docentes") or []
    d = next((x for x in lista if modelo.clave_email(x.get("email")) == modelo.clave_email(body.cEmail)), None)
    if not d:
        raise HTTPException(404, "Ese docente no está en el sílabo UCSM de este curso.")
    with base.editar() as t:
        x = _buscar_o_crear_docente(t, d, [])
        nuevo = modelo.cambiar_docente(t, nCodSec, x["COD_DOC"], x["NOMBRE"])
    return {"nCodSec": nuevo, "mensaje": f"Docente a cargo: {x['NOMBRE'].title()}."}


# ======================================================================= Sílabo ABET (doc 01)
class SilaboIn(BaseModel):
    cFormato: str
    cResolucion: Optional[str] = None
    cSumilla: Optional[str] = None
    cCompetencias: Optional[list] = None
    cUnidades: Optional[list] = None
    cLaboratorios: Optional[list] = None
    cBibliografia: Optional[list] = None
    cAporteResultados: Optional[dict] = None
    cMetodologia: Optional[str] = None
    cFormulaEval: Optional[str] = None
    cDetalleEval: Optional[str] = None
    cRutaPdf: Optional[str] = None


# El sílabo de la sección (F1 + sumilla del curso). 404 si todavía no tiene nada.
@router.get("/api/secciones/{nCodSec}/silabo")
def obtener_silabo(nCodSec: str):
    sil = modelo.leer_silabo(modelo.seccion(nCodSec))
    if not sil["tieneSilabo"]:
        raise HTTPException(404, "Esta sección todavía no tiene sílabo")
    # Para el seleccionable de PRERREQUISITOS: los que trae el sílabo UCSM (sin el mismo curso).
    ident = (sil.get("cDatosUcsm") or {}).get("identificacion") or {}
    opciones = [f"{p['codigo']} {p['nombre']}" for p in prerrequisitos_validos(ident)]
    return {**{k: v for k, v in sil.items() if k != "cDatosUcsm"}, "aPrerrequisitosUcsm": opciones}


# Guarda el sílabo de la sección: campos en su DATOS (F1) y la sumilla en el txt del curso.
@router.put("/api/secciones/{nCodSec}/silabo")
def guardar_silabo(nCodSec: str, body: SilaboIn):
    # La sumilla viene del sílabo UCSM ya aprobado: no se modifica desde aquí.
    sil = modelo.guardar_silabo(nCodSec, body.model_dump(exclude={"cSumilla"}), conservar=False)
    return {k: v for k, v in sil.items() if k != "cDatosUcsm"}


def _docx_abet(nCodSec: str, marcas: bool = False) -> tuple[bytes, dict]:
    plantilla = modelo.leer_plantilla(PLANTILLA_FORMATO_ABET)
    ctx = modelo.contexto(nCodSec)
    try:
        return generar_docx_silabo_abet(plantilla["bContenido"], ctx, marcas), ctx
    except Exception as e:
        raise HTTPException(400, f"No se pudo llenar el formato ABET: {e}")


# El formato oficial del Sílabo ABET (Word) llenado al vuelo con los datos de la sección.
@router.get("/api/secciones/{nCodSec}/silabo/abet-docx")
def descargar_silabo_abet_docx(nCodSec: str):
    contenido, ctx = _docx_abet(nCodSec)
    nombre = catalogos.nombre_archivo("SILABO", "ABET", ctx["cNomCorto"], ctx["cPeriodo"], "docx")
    return respuesta_archivo(contenido, MIME_DOCX, nombre, descargar=True)


# Lo mismo que /abet-docx, como página HTML para el visor.
@router.get("/api/secciones/{nCodSec}/silabo/abet-docx/vista")
def ver_silabo_abet_docx(nCodSec: str):
    return respuesta_archivo(*como_vista(_docx_abet(nCodSec)[0], MIME_DOCX))


# Word interactivo: el formato como HTML con una marca ⟦...⟧ en cada campo editable (la web pone ahí el campo).
@router.get("/api/secciones/{nCodSec}/silabo/abet-docx/editable")
def ver_silabo_abet_editable(nCodSec: str):
    return respuesta_archivo(*como_vista(_docx_abet(nCodSec, marcas=True)[0], MIME_DOCX))
