# El modelo del sistema sobre la base de Excel + txt (app/base.py): secciones, contexto
# de una sección (lo que necesitan los documentos), sílabo (F1), mejoras (F4) y plantillas.
#
# Sección = una combinación (año, semestre, curso, docente, T/P) de las hojas de año.
# Cada FORMATO de esa sección (F1 Sílabo ABET, F4 Mejoras...) es una fila con su propio
# archivo DATOS (D00001.txt, JSON). Id de la sección: "2026-1-7107125-0001-T".
import re
import unicodedata
from datetime import datetime

from fastapi import HTTPException

from app import base

F_SILABO, F_RESULTADOS, F_MEJORAS = "F1", "F3", "F4"
PROMPT_MEJORAS_ARCHIVO = "P0001.txt"
_ROMANO = {"1": "I", "2": "II"}
_MINUSCULAS = {"DE", "DEL", "LA", "LAS", "LOS", "EL", "Y", "E", "EN", "A", "PARA", "CON", "POR"}


def sin_tildes(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto or "") if unicodedata.category(c) != "Mn")


def clave_email(email: str | None) -> str:
    """Correo comparable: sin espacios ni mayúsculas ('jperez@ucsm.edu.p e' = 'jperez@ucsm.edu.pe')."""
    return re.sub(r"\s+", "", email or "").lower()


def clave_nombre(texto: str) -> str:
    return re.sub(r"[^A-Z0-9]+", " ", sin_tildes(texto).upper()).strip()


def nombre_corto(nombre: str) -> str:
    """'Lenguaje de Programación II' -> 'LENGUAJE_DE_PROGRAMACION_II' (Manual de nomenclatura:
    MAYÚSCULAS, sin tildes ni ñ, guion bajo como separador; se conservan todas las palabras)."""
    return "_".join(clave_nombre(nombre).split()) or "CURSO"


def periodo(anio: str, sem: str) -> str:
    return f"{anio}-{_ROMANO.get(str(sem), str(sem))}"


def anio_sem(cPeriodo: str) -> tuple[str, str]:
    """'2025-II' -> ('2025', '2')."""
    anio, _, rom = cPeriodo.partition("-")
    return anio, "2" if rom == "II" else "1"


def id_seccion(anio: str, fila: dict) -> str:
    return f"{anio}-{fila.get('SEM.') or '1'}-{fila.get('COD_CUR')}-{fila.get('COD_DOC') or '0'}-{fila.get('T/P') or 'T'}"


def _num(v, defecto=None):
    try:
        return int(v) if v not in (None, "") else defecto
    except (TypeError, ValueError):
        return defecto


# ======================================================================= secciones
def _indice(tablas: dict) -> dict[str, dict]:
    """{id_sección: {"anio", "fila" (la 1ra), "formatos": {F1: fila, F4: fila...}}}."""
    secciones = {}
    for anio in sorted((h for h in tablas if base.es_hoja_anio(h)), reverse=True):
        for fila in tablas[anio]:
            if not fila.get("COD_CUR"):
                continue
            sid = id_seccion(anio, fila)
            s = secciones.setdefault(sid, {"anio": anio, "fila": fila, "formatos": {}})
            s["formatos"].setdefault((fila.get("FORMATO") or "").upper(), fila)
    return secciones


def _contexto(tablas: dict, sid: str, s: dict) -> dict:
    fila = s["fila"]
    cursos = {c["COD_CUR"]: c for c in tablas.get("CURSOS", [])}
    docentes = {d["COD_DOC"]: d for d in tablas.get("DOCENTES", [])}
    c = cursos.get(fila["COD_CUR"], {})
    d = docentes.get(fila.get("COD_DOC"), {})
    nom_cur = c.get("DESCRIPCIÓN") or fila["COD_CUR"]
    nombre_doc = d.get("NOMBRE") or fila.get("NOMBRE") or ""
    apellidos, nombres = d.get("APELLIDOS"), d.get("NOMBRES")
    if not (apellidos or nombres):
        nombres, apellidos = nombre_doc, ""
    cPeriodo = periodo(s["anio"], fila.get("SEM.") or "1")
    return {
        "nCodSec": sid, "cGrupo": "UNICO",
        "cTipoSeccion": "PRACTICA" if (fila.get("T/P") or "T").upper().startswith("P") else "TEORIA",
        "cPeriodo": cPeriodo, "nAnio": int(s["anio"]),
        "cCodCur": fila["COD_CUR"], "cNomCur": nom_cur, "cNomCorto": nombre_corto(c.get("NOM_CORTO") or nom_cur),
        "cPlanEstudio": c.get("PLAN"), "nSemestre": _num(c.get("SEMESTRE")), "nCreditos": _num(c.get("CREDITOS")),
        "nHorasTeo": _num(c.get("CT"), 0), "nHorasPra": _num(c.get("CP"), 0), "nHorasLab": _num(c.get("CL"), 0),
        "cCondicion": c.get("CONDICION"), "cPrerrequisitos": c.get("PRERREQUISITOS"),
        "cArchivoSumilla": c.get("SUMILLA"),
        "cCodDoc": fila.get("COD_DOC"), "cApellidos": apellidos or "", "cNombres": nombres or "",
        "cNombreDocente": nombre_doc or f"{apellidos}, {nombres}", "cEmail": d.get("EMAIL"),
        "cTelefono": d.get("TELEFONO"),
        "formatos": {f: r.get("DATOS") for f, r in s["formatos"].items()},
    }


def listar_secciones() -> list[dict]:
    tablas = base.leer()
    salida = [_contexto(tablas, sid, s) for sid, s in _indice(tablas).items()]
    salida.sort(key=lambda x: x["cNomCur"])
    salida.sort(key=lambda x: x["cPeriodo"], reverse=True)  # periodo más reciente primero
    return salida


def seccion(sid: str, tablas: dict | None = None) -> dict:
    tablas = tablas or base.leer()
    s = _indice(tablas).get(sid)
    if not s:
        raise HTTPException(404, "Sección inexistente")
    return _contexto(tablas, sid, s)


def contexto(sid: str) -> dict:
    """Todo lo de la sección + el sílabo (F1) y la sumilla: lo que usan los documentos."""
    ctx = seccion(sid)
    ctx.update(leer_silabo(ctx))
    return ctx


# ======================================================================= datos por formato
def archivo_formato(sid: str, formato: str, crear: bool = False, prompt: str | None = None) -> str | None:
    """Nombre del DATOS (D0000N.txt) del formato en la sección; con crear=True agrega la fila si falta."""
    ctx = seccion(sid)
    if ctx["formatos"].get(formato):
        return ctx["formatos"][formato]
    if not crear:
        return None
    anio, sem = anio_sem(ctx["cPeriodo"])
    with base.editar() as t:
        hoja = t.hoja(anio)
        for f in hoja:  # existe la fila pero sin DATOS
            if id_seccion(anio, f) == sid and (f.get("FORMATO") or "").upper() == formato:
                if not f.get("DATOS"):
                    f["DATOS"] = base.siguiente_nombre("D", t, "DATOS")
                return f["DATOS"]
        nombre = base.siguiente_nombre("D", t, "DATOS")
        hoja.append({"FORMATO": formato, "SEM.": sem, "COD_CUR": ctx["cCodCur"], "COD_DOC": ctx["cCodDoc"],
                     "NOMBRE": ctx["cNombreDocente"], "T/P": "P" if ctx["cTipoSeccion"] == "PRACTICA" else "T",
                     "PROMPT": prompt, "DATOS": nombre})
    base.escribir_json(nombre, {"cod_cur": ctx["cCodCur"], "curso": ctx["cNomCur"], formato: [] if formato == F_MEJORAS else {}},
                       base.carpeta_de_formato(formato))
    return nombre


# ======================================================================= sílabo (F1)
CAMPOS_SILABO = ("cFormato", "cResolucion", "cCompetencias", "cUnidades", "cLaboratorios", "cBibliografia",
                 "cAporteResultados", "cMetodologia", "cFormulaEval", "cDetalleEval", "cRutaPdf",
                 "cRutaPdfUcsm", "cDatosUcsm", "dExtraidoUcsm", "cArchivoPdfUcsm", "cNombrePdfUcsm", "cSha256PdfUcsm")


def leer_silabo(ctx: dict) -> dict:
    datos = base.leer_json(ctx["formatos"].get(F_SILABO), base.SILABOS).get(F_SILABO) or {}
    sil = {c: datos.get(c) for c in CAMPOS_SILABO}
    sil["cFormato"] = sil["cFormato"] or "SIMPLE"
    if sil.get("cArchivoPdfUcsm") and ctx.get("nCodSec"):  # la ruta sigue a la sección (cambia si cambia el docente)
        sil["cRutaPdfUcsm"] = f"/api/secciones/{ctx['nCodSec']}/silabo/ucsm/pdf"
    sil["cSumilla"] = base.leer_txt(ctx.get("cArchivoSumilla"), base.SUMILLAS) or None
    evaluacion = (sil.get("cDatosUcsm") or {}).get("evaluacion")
    if sil.get("cDetalleEval") and evaluacion:  # formato aprobado: la leyenda ET1/EP1... en vez de la tabla 8
        from documentos.ucsm import detalle_evaluacion_anterior, leyenda_evaluacion
        if sil["cDetalleEval"].strip() == (detalle_evaluacion_anterior(evaluacion) or "").strip():
            sil["cDetalleEval"] = leyenda_evaluacion(evaluacion)
    sil["tieneSilabo"] = bool(datos) or bool(sil["cSumilla"])
    return sil


def guardar_silabo(sid: str, cambios: dict, conservar: bool = False) -> dict:
    """Guarda los campos del sílabo. conservar=True: solo pisa los que vienen con valor.
    La sumilla va al txt del curso (CURSOS.SUMILLA)."""
    nombre = archivo_formato(sid, F_SILABO, crear=True)
    doc = base.leer_json(nombre, base.SILABOS)
    sil = doc.get(F_SILABO) if isinstance(doc.get(F_SILABO), dict) else {}
    for c, v in cambios.items():
        if c == "cSumilla" or (conservar and v in (None, "", [], {})):
            continue
        sil[c] = v
    doc[F_SILABO] = sil
    base.escribir_json(nombre, doc, base.SILABOS)
    if "cSumilla" in cambios and (cambios["cSumilla"] or not conservar):
        guardar_sumilla(seccion(sid)["cCodCur"], cambios["cSumilla"] or "")
    return {**leer_silabo(seccion(sid)), "nCodSec": sid}


def cambiar_docente(t, sid: str, cod_doc: str, nombre: str) -> str:
    """Pone otro docente a la sección (todas sus filas de formato en la hoja del año) y devuelve
    el id nuevo. Los datos (DATOS de cada formato) siguen con la sección. t = base.editar()."""
    anio = sid.split("-", 1)[0]
    hoja = t.hoja(anio)
    filas = [f for f in hoja if id_seccion(anio, f) == sid]
    if not filas:
        raise HTTPException(404, "Sección inexistente")
    nuevo = id_seccion(anio, {**filas[0], "COD_DOC": cod_doc})
    if nuevo != sid and any(id_seccion(anio, f) == nuevo for f in hoja):
        raise HTTPException(409, "Ese curso ya tiene una sección con ese docente en este semestre: elígela en la lista de cursos.")
    for f in filas:
        f["COD_DOC"], f["NOMBRE"] = cod_doc, nombre
    return nuevo


def guardar_sumilla(cod_cur: str, texto: str):
    with base.editar() as t:
        for c in t.hoja("CURSOS"):
            if c["COD_CUR"] == cod_cur:
                if not c.get("SUMILLA"):
                    c["SUMILLA"] = f"{cod_cur}.txt"
                archivo = c["SUMILLA"]
                break
        else:
            raise HTTPException(404, f"Curso {cod_cur} inexistente")
    base.escribir_txt(archivo, texto, base.SUMILLAS)


def actualizar_curso(cod_cur: str, cambios: dict) -> dict:
    """cambios con claves de columna de CURSOS (CT, CP, CL, SEMESTRE...)."""
    with base.editar() as t:
        for c in t.hoja("CURSOS"):
            if c["COD_CUR"] == cod_cur:
                c.update(cambios)
                return dict(c)
    raise HTTPException(404, f"Curso {cod_cur} inexistente")


# ======================================================================= mejoras (F4)
# En el txt: {"cod_cur", "curso", "F4": [{"id", "numero", "tipo", "titulo", "causa", "respuesta",
#             "aporte", "otro_aporte", "evidencia", "origen", "estado_ia", "sugerido_ia", "periodo"}]}
def _a_api(m: dict, i: int, sid: str, archivo: str) -> dict:
    return {"nCodMej": m.get("id") or f"{archivo[:-4]}-{i + 1}", "nCodSec": sid,
            "nNumero": _num(m.get("numero"), i + 1), "cTipo": (m.get("tipo") or "EJECUTADA").upper(),
            "cDescripcion": m.get("titulo") or "", "cCausa": m.get("causa"), "cResultado": m.get("respuesta"),
            "cAporte": m.get("aporte"), "cOtroAporte": m.get("otro_aporte"), "cRutaEvidencia": m.get("evidencia"),
            "nCodMejOrigen": m.get("origen"), "cEstadoIA": m.get("estado_ia") or "MANUAL",
            "cSugeridoIA": m.get("sugerido_ia"), "cPeriodo": m.get("periodo")}


def _de_api(d: dict, cPeriodo: str) -> dict:
    return {"numero": d["nNumero"], "tipo": d["cTipo"], "titulo": d["cDescripcion"], "causa": d.get("cCausa"),
            "respuesta": d.get("cResultado"), "aporte": d.get("cAporte"), "otro_aporte": d.get("cOtroAporte"),
            "evidencia": d.get("cRutaEvidencia"), "origen": d.get("nCodMejOrigen"),
            "estado_ia": d.get("cEstadoIA"), "sugerido_ia": d.get("cSugeridoIA"), "periodo": cPeriodo}


def _lista_f4(doc: dict) -> list:
    lista = doc.get(F_MEJORAS)
    return lista if isinstance(lista, list) else []


def listar_mejoras(sid: str, ctx: dict | None = None) -> list[dict]:
    ctx = ctx or seccion(sid)
    archivo = ctx["formatos"].get(F_MEJORAS)
    if not archivo:
        return []
    lista = [_a_api(m, i, sid, archivo) for i, m in enumerate(_lista_f4(base.leer_json(archivo, base.MEJORAS)))]
    return sorted(lista, key=lambda m: (m["cTipo"], m["nNumero"]))


def _nuevo_id(archivo: str, lista: list) -> str:
    usados = [int(m["id"].rsplit("-", 1)[1]) for m in lista if re.fullmatch(r"D\d+-\d+", str(m.get("id") or ""))]
    return f"{archivo[:-4]}-{max(usados + [len(lista)]) + 1}"


def _asegurar_ids(archivo: str, lista: list):
    """Completa id, número y tipo faltantes (p.ej. en un txt escrito a mano) antes de modificar la lista."""
    for i, m in enumerate(lista):
        m.setdefault("id", None)
        m["id"] = m["id"] or f"{archivo[:-4]}-{i + 1}"
        m["numero"] = _num(m.get("numero"), i + 1)
        m["tipo"] = (m.get("tipo") or "EJECUTADA").upper()


def guardar_mejora(sid: str, datos: dict) -> dict:
    """Agrega o actualiza (mismo número y tipo) una mejora de la sección."""
    ctx = seccion(sid)
    archivo = archivo_formato(sid, F_MEJORAS, crear=True, prompt=PROMPT_MEJORAS_ARCHIVO)
    doc = base.leer_json(archivo, base.MEJORAS)
    lista = _lista_f4(doc)
    _asegurar_ids(archivo, lista)
    nueva = _de_api(datos, ctx["cPeriodo"])
    for i, m in enumerate(lista):
        if _num(m.get("numero"), i + 1) == datos["nNumero"] and (m.get("tipo") or "EJECUTADA").upper() == datos["cTipo"]:
            m.update(nueva)
            break
    else:
        m = {"id": _nuevo_id(archivo, lista), **nueva}
        lista.append(m)
    doc[F_MEJORAS] = lista
    base.escribir_json(archivo, doc, base.MEJORAS)
    return _a_api(m, lista.index(m), sid, archivo)


def _buscar_mejora(nCodMej: str):
    archivo = f"{str(nCodMej).rsplit('-', 1)[0]}.txt"
    doc = base.leer_json(archivo, base.MEJORAS)
    lista = _lista_f4(doc)
    _asegurar_ids(archivo, lista)
    for m in lista:
        if m.get("id") == nCodMej:
            return archivo, doc, lista, m
    raise HTTPException(404, "Mejora inexistente")


def _seccion_de_archivo(archivo: str) -> str:
    tablas = base.leer()
    for sid, s in _indice(tablas).items():
        if any(r.get("DATOS") == archivo for r in s["formatos"].values()):
            return sid
    raise HTTPException(404, "La mejora no pertenece a ninguna sección del Excel")


def actualizar_mejora(nCodMej: str, datos: dict) -> dict:
    archivo, doc, lista, m = _buscar_mejora(nCodMej)
    sid = _seccion_de_archivo(archivo)
    m.update(_de_api(datos, seccion(sid)["cPeriodo"]))
    doc[F_MEJORAS] = lista
    base.escribir_json(archivo, doc, base.MEJORAS)
    return _a_api(m, lista.index(m), sid, archivo)


def eliminar_mejora(nCodMej: str):
    archivo, doc, lista, m = _buscar_mejora(nCodMej)
    lista.remove(m)
    doc[F_MEJORAS] = lista
    base.escribir_json(archivo, doc, base.MEJORAS)


def mejoras_del_curso(sid: str, limite: int = 6) -> list[dict]:
    """Mejoras ya registradas del mismo curso en este periodo y en los anteriores (más recientes primero)."""
    tablas = base.leer()
    ctx = seccion(sid, tablas)
    salida = []
    for otro, s in _indice(tablas).items():
        c = _contexto(tablas, otro, s)
        if c["cCodCur"] == ctx["cCodCur"] and c["cPeriodo"] <= ctx["cPeriodo"]:
            salida += [{**m, "cPeriodo": m.get("cPeriodo") or c["cPeriodo"]} for m in listar_mejoras(otro, c)]
    return sorted(salida, key=lambda m: (m["cPeriodo"] or ""), reverse=True)[:limite]


def guardar_prompt_de_seccion(sid: str, texto: str) -> str:
    """Guarda el prompt en el txt de la columna PROMPT de la fila F4 (base/txt/prompts/).
    Si la fila no tiene PROMPT, se le asigna el predeterminado (P0001.txt). Devuelve el nombre."""
    archivo_formato(sid, F_MEJORAS, crear=True, prompt=PROMPT_MEJORAS_ARCHIVO)
    nombre = None
    with base.editar() as t:
        for anio in t.anios():
            for f in t.hoja(anio):
                if id_seccion(anio, f) == sid and (f.get("FORMATO") or "").upper() == F_MEJORAS:
                    f["PROMPT"] = f.get("PROMPT") or PROMPT_MEJORAS_ARCHIVO
                    nombre = f["PROMPT"]
    base.escribir_txt(nombre or PROMPT_MEJORAS_ARCHIVO, texto, base.PROMPTS)
    return nombre or PROMPT_MEJORAS_ARCHIVO


def prompt_archivo(sid: str) -> str | None:
    """Nombre del txt de la columna PROMPT de la fila F4 de la sección."""
    s = _indice(base.leer()).get(sid)
    fila = s and s["formatos"].get(F_MEJORAS)
    return fila.get("PROMPT") if fila else None


def prompt_de_seccion(sid: str) -> str | None:
    """El txt de la columna PROMPT de la fila F4 de la sección (vacío si no hay)."""
    tablas = base.leer()
    s = _indice(tablas).get(sid)
    fila = s and s["formatos"].get(F_MEJORAS)
    return base.leer_txt(fila.get("PROMPT"), base.PROMPTS) if fila else ""


# ======================================================================= resultados del estudiante (F3)
# Lo que el docente escribió en el Excel de Medición (celdas por hoja) y sus correcciones al Word 3.1.
def leer_resultados(sid: str) -> dict | None:
    nombre = archivo_formato(sid, F_RESULTADOS)
    if not nombre:
        return None
    datos = base.leer_json(nombre, base.RESULTADOS).get(F_RESULTADOS)
    return datos if isinstance(datos, dict) and datos else None


def guardar_resultados(sid: str, celdas: dict, word: dict):
    nombre = archivo_formato(sid, F_RESULTADOS, crear=True)
    doc = base.leer_json(nombre, base.RESULTADOS)
    doc[F_RESULTADOS] = {"celdas": celdas, "word": word, "dGuardado": datetime.now().strftime("%Y-%m-%d %H:%M")}
    base.escribir_json(nombre, doc, base.RESULTADOS)


# ======================================================================= currículum (F2)
# El CV es del DOCENTE (no de la sección) y hay uno por año (Manual de nomenclatura: "Único
# archivo anual"): base/txt/cv/<COD_DOC>_<AÑO>.txt. Si el año todavía no tiene CV se parte del
# último guardado de ese docente (así no se vuelve a escribir todo cada año).
def _docente_y_anio(ctx: dict) -> tuple[str, int]:
    cod = (ctx.get("cCodDoc") or "").strip()
    if not cod or cod == "0":
        raise HTTPException(409, "Este curso no tiene docente: elígelo primero.")
    return re.sub(r"[^A-Za-z0-9_-]+", "_", cod), int(ctx["nAnio"])


# El CV que subió el docente (PDF o Word, ver documentos/cv_subido.py) va en el mismo txt, junto a las
# filas: lo extraído (cDatosCv), cuándo, el archivo guardado en base/cv_subidos/ y su SHA-256.
CAMPOS_CV_SUBIDO = ("cDatosCv", "dExtraidoCv", "cArchivoCv", "cNombreArchivoCv", "cSha256Cv")


# El txt del CV del año o, si el año todavía no tiene, el último anterior del docente: (datos, año de origen).
def _cv_guardado(cod: str, anio: int) -> tuple[dict, int | None]:
    datos = base.leer_json(f"{cod}_{anio}.txt", base.CV)
    if datos:
        return datos, None
    carpeta = base.DIR_TXT / base.CV
    anteriores = sorted(int(m.group(1)) for p in carpeta.glob(f"{cod}_*.txt")
                        if (m := re.fullmatch(rf"{re.escape(cod)}_(\d{{4}})\.txt", p.name)) and int(m.group(1)) < anio) \
        if carpeta.exists() else []
    if anteriores:
        return base.leer_json(f"{cod}_{anteriores[-1]}.txt", base.CV), anteriores[-1]
    return {}, None


def leer_cv(ctx: dict) -> dict:
    from documentos.cv import cv_vacio, normalizar_cv
    cod, anio = _docente_y_anio(ctx)
    datos, origen = _cv_guardado(cod, anio)  # año nuevo: el último CV anterior del docente
    cv = normalizar_cv(datos) if datos else cv_vacio(ctx)
    if not cv.get("cNombre"):
        cv["cNombre"] = cv_vacio(ctx)["cNombre"]
    subido = {k: datos[k] for k in CAMPOS_CV_SUBIDO if datos.get(k)}
    return {**cv, **subido, "nAnio": anio, "nAnioOrigen": origen, "bGuardado": bool(datos) and origen is None}


# subido = los datos del CV subido (CAMPOS_CV_SUBIDO); sin él se conservan los que ya había.
def guardar_cv(ctx: dict, datos: dict, subido: dict | None = None) -> dict:
    from documentos.cv import normalizar_cv
    cod, anio = _docente_y_anio(ctx)
    previo, _ = _cv_guardado(cod, anio)
    extra = {k: previo[k] for k in CAMPOS_CV_SUBIDO if previo.get(k)}
    extra.update(subido or {})
    base.escribir_json(f"{cod}_{anio}.txt", {**normalizar_cv(datos), **extra}, base.CV)
    return leer_cv(ctx)


# Nombre del CV subido en base/cv_subidos/: JPEREZ_2026.pdf (como su txt).
def nombre_cv_subido(ctx: dict, extension: str) -> str:
    cod, anio = _docente_y_anio(ctx)
    return f"{cod}_{anio}.{extension}"


# ======================================================================= formatos oficiales
# Catálogo fijo (app/comun.py FORMATOS): los archivos se leen de base/archivos/ con su nombre
# original y NO se modifican nunca.
def listar_plantillas() -> list[dict]:
    from app.comun import FORMATOS, mime_de
    salida = []
    for codigo, (archivo, descripcion, pestana) in FORMATOS.items():
        ruta = base.DIR_ARCHIVOS / archivo
        salida.append({"cCodPla": codigo, "cDescripcion": descripcion, "cNombreArchivo": archivo,
                       "cTipoMime": mime_de(archivo), "cPestana": pestana, "bExiste": ruta.exists(),
                       "nBytes": ruta.stat().st_size if ruta.exists() else None,
                       "dCargado": datetime.fromtimestamp(ruta.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
                       if ruta.exists() else None})
    return salida


def leer_plantilla(codigo: str) -> dict:
    from app.comun import FORMATOS, mime_de
    if codigo not in FORMATOS:
        raise HTTPException(404, f"Formato desconocido: {codigo}")
    archivo, descripcion, _ = FORMATOS[codigo]
    contenido = base.leer_archivo(archivo)
    if contenido is None:
        raise HTTPException(404, f'Falta el archivo "{archivo}" en base/archivos/. Cópialo ahí con ese nombre exacto.')
    return {"cCodPla": codigo, "cDescripcion": descripcion, "cNombreArchivo": archivo,
            "cTipoMime": mime_de(archivo), "bContenido": contenido}
