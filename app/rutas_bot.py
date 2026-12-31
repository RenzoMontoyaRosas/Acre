# Bot de UiPath (bot_uipath/AcreBot): UNA sola ruta que responde en TEXTO PLANO, así el bot solo manda
# un formulario y muestra lo que vuelve (nada de JSON del lado de UiPath).
#
#   POST /api/bot   accion = estado | cursos | resumen | curso | campos | valor | cambiar
#                   curso  = lo elegido en la lista de cursos ("... [id de la sección]") o el id
#                   doc    = silabo | cv | formato3
#                   campo  = lo elegido en la lista de campos (formato3: "<hoja>!<celda o rango>")
#                   valor  = el texto nuevo:  "|" separa líneas o elementos de una lista,
#                            "+" al inicio agrega a la lista, "-" solo deja el campo vacío
#                   salida = "texto": las listas (cursos, campos) vuelven numeradas, una por línea
#                            (bot de Studio Web, sin ventanas: ahí se escribe el número o parte del nombre)
#   curso, campo y doc aceptan también el número de la lista o parte del nombre (sin tildes ni mayúsculas).
#
# Chat de la web (botón "Bot"): el trabajo lo hace el ROBOT de UiPath. El proceso "AcreBotChat" corre en
# UiPath Assistant y pregunta en bucle POST /api/bot/siguiente (espera hasta 20 s); cuando el chat pide algo
# (POST /api/bot/uipath) se le entrega el pedido como formulario, el robot lo manda a /api/bot y esa
# respuesta vuelve al chat ("trabajo"). (UiRobot.exe execute no sirve: en esta PC responde "Acceso
# denegado".) POST /api/bot/interpretar pasa lo que escribe el usuario a esos datos con la IA (app/ia.py).
#
# Lee y guarda con las MISMAS funciones que la web (app/modelo.py, documentos/resultados.py): lo que
# cambia el bot se ve igual en la web y en los Word/Excel. Los errores vuelven como "ERROR: ..."
# (siempre 200: el bot solo mira si el texto empieza con ERROR).
import re
import threading
import time
import uuid
from datetime import datetime
from urllib.parse import urlencode

from fastapi import APIRouter, Form, HTTPException
from fastapi.responses import PlainTextResponse

from app import base, catalogos, ia, modelo
from app.rutas_gestion import CvIn
from app.rutas_resultados import _guardado, _plantilla
from documentos import resultados as R
from documentos.cv import FILAS as FILAS_CV, nombre_docente

router = APIRouter()

DOCS = {"silabo": "Sílabo ABET", "cv": "CV del docente", "formato3": "Formato 3 (Medición de Resultados)"}
AYUDA = '"|" = nueva línea o nuevo elemento · "+" al inicio = agregar a la lista · "-" = dejarlo vacío'
AYUDA_WEB = """ACREBOT · CÓMO USARLO (Studio Web)
En el panel de argumentos (Data Manager > Arguments) escribe los valores por defecto y pulsa Debug:

  in_Accion     qué hacer:
                  resumen  -> todo el proyecto
                  cursos   -> la lista de cursos (con su número)
                  curso    -> todo de un curso (necesita in_Curso)
                  campos   -> lo que se puede modificar (necesita in_Curso e in_Documento)
                  valor    -> el valor actual de un campo (in_Curso, in_Documento, in_Campo)
                  cambiar  -> guarda el valor nuevo (in_Curso, in_Documento, in_Campo, in_Valor)
  in_Curso      el número de la lista de cursos o parte del nombre (ejemplo: 3 o gestion)
  in_Documento  silabo, cv o formato3
  in_Campo      el número de la lista de campos o parte del nombre (ejemplo: 7 o resolucion);
                en formato3: hoja!celda (ejemplo: 3!E7, nota!C7:C30)
  in_Valor      el texto nuevo: "|" separa líneas o elementos, "+" al inicio agrega a la lista,
                "-" deja el campo vacío; en un rango del formato3, un valor por celda separados con "|"

La respuesta sale en el panel Output y en un .txt (Documentos\\AcreBot) que se abre en el Bloc de notas."""
MAX_VISTA = 700  # el valor actual que se muestra en el cuadro del bot (el completo está en el reporte)


@router.post("/api/bot", response_class=PlainTextResponse)
def bot(accion: str = Form(""), curso: str = Form(""), doc: str = Form(""), campo: str = Form(""),
        valor: str = Form(""), salida: str = Form(""), trabajo: str = Form("")):
    try:
        texto = _responder(_norm(accion), curso, _doc(doc), campo.strip(), valor, salida.strip().lower() == "texto")
    except HTTPException as e:
        texto = f"ERROR: {e.detail}"
    except Exception as e:  # el bot muestra el mensaje en vez de caerse
        texto = f"ERROR: {e}"
    if trabajo:  # lo pidió el chat a través del robot: se le entrega la respuesta
        _RESULTADOS[trabajo[:64]] = texto
    return PlainTextResponse(texto.replace("\r\n", "\n").replace("\n", "\r\n"))


# =============================================================== chat: el robot de UiPath hace el trabajo
_RESULTADOS: dict[str, str] = {}      # trabajo -> respuesta que obtuvo el robot
_COLA: list[tuple[str, str]] = []      # (trabajo, formulario) pedidos del chat que el robot aún no tomó
_HAY_PEDIDO = threading.Condition()
_LATIDO = {"t": 0.0}                    # última vez que el robot preguntó (para saber si está encendido)
ESPERA_ROBOT = 120                      # segundos como máximo por pedido


def _robot_encendido() -> bool:
    return time.time() - _LATIDO["t"] < 30


@router.get("/api/bot/uipath")
def estado_uipath():
    return {"bRobot": _robot_encendido(), "cProceso": "AcreBotChat"}


@router.post("/api/bot/siguiente", response_class=PlainTextResponse)
def siguiente_pedido():
    """El robot pregunta si hay algo que hacer: espera hasta 20 s; devuelve el formulario para /api/bot o ""."""
    fin = time.monotonic() + 20
    with _HAY_PEDIDO:
        _LATIDO["t"] = time.time()
        while not _COLA and time.monotonic() < fin:
            _HAY_PEDIDO.wait(timeout=1)
        return _COLA.pop(0)[1] if _COLA else ""


@router.post("/api/bot/uipath")
def por_uipath(accion: str = Form(""), curso: str = Form(""), doc: str = Form(""), campo: str = Form(""),
               valor: str = Form("")):
    """Le pasa el pedido del chat al robot de UiPath y espera lo que el robot obtuvo del sistema."""
    if not _robot_encendido():
        return {"ok": False, "texto": "El robot de UiPath no está encendido: en UiPath Assistant pulsa ▶ en «AcreBotChat»."}
    trabajo = uuid.uuid4().hex
    formulario = urlencode({"accion": accion, "curso": curso, "doc": doc, "campo": campo, "valor": valor,
                            "salida": "texto", "trabajo": trabajo})
    inicio = time.monotonic()
    with _HAY_PEDIDO:
        _COLA.append((trabajo, formulario))
        _HAY_PEDIDO.notify_all()
    while time.monotonic() - inicio < ESPERA_ROBOT and trabajo not in _RESULTADOS:
        time.sleep(0.2)
    texto = _RESULTADOS.pop(trabajo, None)
    if texto is None:
        with _HAY_PEDIDO:
            _COLA[:] = [x for x in _COLA if x[0] != trabajo]  # nadie lo tomó: se retira
        return {"ok": False, "texto": "El robot de UiPath no respondió a tiempo."}
    return {"ok": not texto.startswith("ERROR"), "segundos": round(time.monotonic() - inicio, 1), "texto": texto}


@router.post("/api/bot/interpretar")
def interpretar(texto: str = Form(...), curso: str = Form("")):
    """Lo que escribió el usuario -> {accion, curso, doc, campo, valor} (con la IA del proyecto)."""
    secciones = modelo.listar_secciones()
    cursos = [_etiqueta(s) for s in secciones]
    actual = next((i for i, s in enumerate(secciones, 1) if s["nCodSec"] == curso), None)
    try:
        ejemplo = list(_campos_silabo(secciones[actual - 1]["nCodSec"])) if actual else []
    except Exception:
        ejemplo = []
    pedido = f"""Eres el intérprete de AcreBot, un bot que lee y modifica los documentos ABET de una universidad.
Convierte el mensaje del usuario en UNA acción. Responde SOLO con un JSON:
{{"accion": "...", "curso": "...", "doc": "...", "campo": "...", "valor": "...", "mensaje": "..."}}
- accion: resumen (todo el proyecto) | cursos (lista de cursos) | curso (todo de un curso) | campos (qué se
  puede modificar de un documento) | valor (ver un campo) | cambiar (guardar un valor nuevo) | ninguna
- curso: el NÚMERO del curso en la lista de abajo. Vacío = el curso abierto en pantalla.
- doc: silabo (Sílabo ABET, incluye semestre, créditos, horas, unidades, bibliografía...) | cv (currículum del
  docente) | formato3 (Medición de Resultados del Estudiante, Excel con hojas y celdas)
- campo: el nombre del campo como lo diría el usuario (ej. resolucion, idiomas, unidad 2 horas). En formato3:
  hoja!celda (ej. nota!E7, instrumentos!AV8, rango!A3, acciones!E5).
- valor (solo para cambiar): el texto nuevo. "|" separa elementos de una lista, "+" al inicio AGREGA a la
  lista sin borrar lo que había, "-" deja el campo vacío.
- mensaje: si accion es ninguna, una respuesta corta y amable en español explicando qué puedes hacer.
Cursos:
{_ver_lista(cursos)}
Curso abierto en pantalla: {cursos[actual - 1] if actual else "ninguno"}
Campos del Sílabo ABET: {"; ".join(ejemplo) or "semestre, créditos, horas, resolución, competencias, unidades, bibliografía, aporte, metodología, evaluación"}
Campos del CV: {"; ".join(r for _, r in FILAS_CV)}
Hojas del Formato 3: {"; ".join(R.EDITABLES)}
Mensaje del usuario: {texto}"""
    try:
        d = ia._json_de(ia.llamar_ia(pedido))
    except Exception as e:
        return {"error": str(e)}
    limpio = lambda k: str(d.get(k) or "").strip()
    salida = {k: limpio(k) for k in ("accion", "curso", "doc", "campo", "valor", "mensaje")}
    salida["accion"] = _norm(salida["accion"])
    salida["doc"] = _doc(salida["doc"])
    if salida["curso"].isdigit() and 1 <= int(salida["curso"]) <= len(secciones):
        salida["curso"] = secciones[int(salida["curso"]) - 1]["nCodSec"]
    elif not salida["curso"] and actual:
        salida["curso"] = curso
    return salida


def _responder(accion, curso, doc, campo, valor, como_texto=False) -> str:
    lista = (lambda titulo, items: titulo + "\n" + _ver_lista(items)) if como_texto else (lambda _, items: ";".join(items))
    if accion in ("", "ayuda"):
        return AYUDA_WEB
    if accion == "estado":
        return "OK"
    if accion == "cursos":
        cursos = [_etiqueta(s) for s in modelo.listar_secciones()]
        return lista("Cursos (en Curso escribe el número o parte del nombre):", cursos) if cursos else "ERROR: No hay cursos en la base."
    if accion == "resumen":
        return _resumen()
    sid = _sid(curso)
    if accion == "curso":
        return _reporte(sid)
    if accion not in ("campos", "valor", "cambiar"):
        raise HTTPException(400, f"Acción desconocida: {accion or '(vacía)'}")
    if doc not in DOCS:
        raise HTTPException(400, "El documento es silabo, cv o formato3.")
    if doc == "formato3":
        if accion == "campos":
            return lista("Hojas del Formato 3 (en Campo escribe hoja!celda, por ejemplo 3!E7 o nota!C7:C30):",
                         [f"{h} (celdas {', '.join(r)})" for h, r in R.EDITABLES.items()])
        return _f3_valor(sid, campo) if accion == "valor" else _f3_cambiar(sid, campo, valor)
    campos = (_campos_silabo if doc == "silabo" else _campos_cv)(sid)
    if accion == "campos":
        return lista(f"Campos de {DOCS[doc]} (en Campo escribe el número o parte del nombre):", list(campos))
    campo = _elegir(campo, list(campos), "campo")
    leer, escribir = campos[campo]
    if accion == "valor":
        actual = leer() or "(vacío)"
        return actual if len(actual) <= MAX_VISTA else actual[:MAX_VISTA] + " … (completo en «Ver todo de un curso»)"
    if not valor.strip():
        return "Sin cambios: no escribiste nada."
    escribir(valor)
    ahora = (_campos_silabo if doc == "silabo" else _campos_cv)(sid).get(campo)  # lo guardado, leído otra vez
    return f"Listo: «{campo}» guardado en {DOCS[doc]}.\n\nAhora:\n{(ahora[0]() if ahora else '') or '(vacío)'}"


# =============================================================== cursos
def _limpio(t) -> str:
    return re.sub(r"\s+", " ", str(t or "")).replace(";", ",").strip()


def _etiqueta(s: dict) -> str:
    return f"{_limpio(s['cNomCur'])} — {_limpio(nombre_docente(s))} — {s['cPeriodo']} [{s['nCodSec']}]"


def _sid(curso: str) -> str:
    m = re.search(r"\[([^\]]+)\]\s*$", curso or "")
    sid = (m.group(1) if m else curso or "").strip()
    if not sid:
        raise HTTPException(400, "Falta el curso (su número en la lista de cursos o parte del nombre).")
    secciones = modelo.listar_secciones()
    if not any(s["nCodSec"] == sid for s in secciones):  # el número de la lista o parte del nombre
        sid = re.search(r"\[([^\]]+)\]\s*$", _elegir(sid, [_etiqueta(s) for s in secciones], "curso")).group(1)
    return sid


def _norm(t) -> str:
    return re.sub(r"[^a-z0-9]", "", modelo.sin_tildes(str(t or "")).lower())


def _doc(d: str) -> str:
    n = _norm(d)
    if n.startswith("sil"):
        return "silabo"
    if n.startswith(("cv", "curr")):
        return "cv"
    if n.startswith(("form", "f3", "res", "med")) or n == "3":
        return "formato3"
    return n


def _elegir(texto: str, opciones: list[str], que: str) -> str:
    """Una opción de la lista: tal cual, por su número (1, 2…) o por parte del nombre."""
    t = (texto or "").strip()
    if t in opciones:
        return t
    if not t:
        raise HTTPException(400, f"Falta el {que}.")
    if t.isdigit():
        if 1 <= int(t) <= len(opciones):
            return opciones[int(t) - 1]
        raise HTTPException(400, f"No hay {que} número {t} (son {len(opciones)}).")
    n = _norm(t)
    iguales = [o for o in opciones if _norm(o) == n]
    parecidos = iguales or [o for o in opciones if n and (n in _norm(o) or _norm(o) in n)]
    if len(parecidos) == 1:
        return parecidos[0]
    if parecidos:
        raise HTTPException(400, f"«{t}» coincide con varios: " + " · ".join(parecidos[:6]) + ". Usa el número.")
    raise HTTPException(400, f"No encontré el {que} «{t}». Pide la lista (accion cursos o campos).")


# =============================================================== reglas para lo que escribe el usuario
def _vaciar(v: str) -> bool:
    return v.strip() == "-"


def _texto(v: str, lineas: bool = True) -> str | None:
    if _vaciar(v):
        return None
    t = "\n".join(x.strip() for x in v.split("|")) if lineas else v
    return t.strip() or None


def _lista(actual: list, v: str) -> list:
    if _vaciar(v):
        return []
    agregar = v.lstrip().startswith("+")
    nuevos = [x.strip() for x in v.lstrip().lstrip("+").split("|") if x.strip()]
    return list(actual or []) + nuevos if agregar else nuevos


def _entero(v: str, vacio=None):
    if _vaciar(v):
        return vacio
    try:
        return int(v.strip())
    except ValueError:
        raise HTTPException(400, f"«{v.strip()}» no es un número entero.")


def _ver_lista(items) -> str:
    return "\n".join(f"{i}. {x}" for i, x in enumerate(items or [], 1))


# =============================================================== Sílabo ABET (+ Información general)
def _campos_silabo(sid: str) -> dict:
    ctx = modelo.seccion(sid)
    sil = modelo.leer_silabo(ctx)
    guardar = lambda clave, v: modelo.guardar_silabo(sid, {clave: v})
    curso = lambda col, v: modelo.actualizar_curso(ctx["cCodCur"], {col: v})
    c = {}

    # I. Información general (vive en la hoja CURSOS: es la del curso, igual que en la web)
    for etiqueta, clave, col, vacio in (("Semestre", "nSemestre", "SEMESTRE", None), ("Créditos", "nCreditos", "CREDITOS", None),
                                        ("Horas de teoría", "nHorasTeo", "CT", 0), ("Horas de práctica", "nHorasPra", "CP", 0),
                                        ("Horas de laboratorio", "nHorasLab", "CL", 0)):
        c[etiqueta] = (lambda k=clave: "" if ctx.get(k) is None else str(ctx.get(k)),
                       lambda v, col=col, vacio=vacio: curso(col, _entero(v, vacio)))

    def condicion(v):
        t = None if _vaciar(v) else v.strip().capitalize()
        if t not in (None, "Obligatorio", "Electivo"):
            raise HTTPException(400, "La condición es Obligatorio o Electivo.")
        curso("CONDICION", t)
    c["Condición (Obligatorio o Electivo)"] = (lambda: ctx.get("cCondicion") or "", condicion)
    c["Prerrequisitos"] = (lambda: ctx.get("cPrerrequisitos") or "", lambda v: curso("PRERREQUISITOS", _texto(v, False)))

    def formato(v):
        t = v.strip().upper()
        if t not in ("SIMPLE", "COMPETENCIAS"):
            raise HTTPException(400, "El formato es SIMPLE o COMPETENCIAS.")
        guardar("cFormato", t)
    c["Formato (SIMPLE o COMPETENCIAS)"] = (lambda: sil.get("cFormato") or "SIMPLE", formato)
    c["Resolución"] = (lambda: sil.get("cResolucion") or "", lambda v: guardar("cResolucion", _texto(v, False)))
    c["Competencias (lista)"] = (lambda: _ver_lista(sil.get("cCompetencias")),
                                 lambda v: guardar("cCompetencias", _lista(sil.get("cCompetencias"), v)))

    # Unidades: como la web al guardar (sin título = se quita; se numeran de nuevo)
    unidades = [dict(u) for u in sil.get("cUnidades") or []]

    def guardar_unidades():
        lista = [u for u in unidades if (u.get("titulo") or "").strip()]
        guardar("cUnidades", [{"numero": i, "titulo": u["titulo"].strip(), "horas": u.get("horas"),
                               "temas": u.get("temas") or []} for i, u in enumerate(lista, 1)])

    def poner(u, clave, valor):
        u[clave] = valor
        guardar_unidades()

    for n, u in enumerate(unidades, 1):
        c[f"Unidad {n} · Título (- la quita)"] = (lambda u=u: u.get("titulo") or "",
                                                 lambda v, u=u: poner(u, "titulo", "" if _vaciar(v) else v.strip()))
        c[f"Unidad {n} · Horas"] = (lambda u=u: "" if u.get("horas") is None else str(u["horas"]),
                                    lambda v, u=u: poner(u, "horas", _entero(v)))
        c[f"Unidad {n} · Temas (lista)"] = (lambda u=u: _ver_lista(u.get("temas")),
                                            lambda v, u=u: poner(u, "temas", _lista(u.get("temas"), v)))

    def nueva_unidad(v):
        unidades.append({"titulo": v.strip(), "horas": None, "temas": []})
        guardar_unidades()
    c["Agregar una unidad (escribe su título)"] = (lambda: f"Hay {len(unidades)} unidades.", nueva_unidad)

    labs = [lab.get("titulo") or "" for lab in sil.get("cLaboratorios") or []]
    c["Laboratorios (lista)"] = (lambda: _ver_lista(labs), lambda v: guardar(
        "cLaboratorios", [{"numero": i, "titulo": t} for i, t in enumerate(_lista(labs, v), 1)]))

    biblio = sil.get("cBibliografia") or []
    refs = [b.get("referencia") or "" for b in biblio]

    def bibliografia(v):  # conserva el tipo de las referencias que siguen
        tipo = {b.get("referencia"): b.get("tipo") for b in biblio if b.get("tipo")}
        guardar("cBibliografia", [{"referencia": r, "tipo": tipo[r]} if r in tipo else {"referencia": r}
                                  for r in _lista(refs, v)])
    c["Bibliografía (lista)"] = (lambda: _ver_lista(refs), bibliografia)

    aporte = dict(sil.get("cAporteResultados") or {})

    def ver_aporte():
        return ", ".join(f"{k}={v}" for k, v in aporte.items())

    def poner_aporte(v):
        validos = catalogos.codigos_resultados()
        nuevo = {} if _vaciar(v) else (dict(aporte) if v.lstrip().startswith("+") else {})
        for par in re.split(r"[,|]", "" if _vaciar(v) else v.lstrip().lstrip("+")):
            if not par.strip():
                continue
            k, _, nivel = par.replace(":", "=").partition("=")
            k, nivel = k.strip().lower().replace(".", ""), nivel.strip().upper()
            if k not in validos:
                raise HTTPException(400, f"«{k}» no es un Resultado del Estudiante (válidos: {', '.join(sorted(validos))}).")
            if nivel and nivel not in ("D", "I"):
                raise HTTPException(400, f"El nivel de {k} es D (aporte) o I (relacionado).")
            if nivel:
                nuevo[k] = nivel
            else:
                nuevo.pop(k, None)
        guardar("cAporteResultados", nuevo)
        aporte.clear()
        aporte.update(nuevo)
    c["Aporte a Resultados del Estudiante (ej. 1=I, 4b=D)"] = (ver_aporte, poner_aporte)

    for etiqueta, clave in (("Metodología", "cMetodologia"), ("Fórmula de evaluación", "cFormulaEval"),
                            ("Detalle de evaluación", "cDetalleEval")):
        c[etiqueta] = (lambda k=clave: sil.get(k) or "", lambda v, k=clave: guardar(k, _texto(v)))
    return c


# =============================================================== CV del docente
def _campos_cv(sid: str) -> dict:
    ctx = modelo.seccion(sid)
    cv = modelo.leer_cv(ctx)

    def guardar(clave, v):
        datos = {k: cv.get(k) for k in CvIn.model_fields}
        datos[clave] = v
        modelo.guardar_cv(ctx, CvIn(**datos).model_dump())

    c = {"Nombre": (lambda: cv.get("cNombre") or "", lambda v: guardar("cNombre", _texto(v, False)))}
    for clave, rubro in FILAS_CV[1:]:
        if clave == "aEnlaces":
            continue
        c[f"{rubro} (lista)"] = (lambda k=clave: _ver_lista(cv.get(k)),
                                 lambda v, k=clave: guardar(k, _lista(cv.get(k), v)))
    enlaces = [dict(e) for e in cv.get("aEnlaces") or []]
    for e in enlaces:
        def poner(v, e=e):
            e["valor"] = "" if _vaciar(v) else v.strip()
            guardar("aEnlaces", enlaces)
        c[f"Enlace · {e.get('etiqueta') or '(sin nombre)'}"] = (lambda e=e: e.get("valor") or "", poner)

    def agregar_enlace(v):
        etiqueta, _, dato = v.partition("=")
        if not dato.strip():
            raise HTTPException(400, "Escríbelo como Nombre=dirección (por ejemplo Google Scholar=https://...).")
        guardar("aEnlaces", enlaces + [{"etiqueta": etiqueta.strip(), "valor": dato.strip()}])
    c["Agregar un enlace (Nombre=dirección)"] = (lambda: f"Hay {len(enlaces)} enlaces.", agregar_enlace)
    return c


# =============================================================== Formato 3 (Medición de Resultados)
_CABECERA = {R.INSTRUMENTOS: (6, 4), R.RANGO: (2, 1), R.NOTAS: (5, 3), R.ACCIONES: (3,)}  # filas con el título de la columna
_RENGLON = {R.INSTRUMENTOS: (4, 3), R.NOTAS: (3,), R.ACCIONES: (1, 2), R.RANGO: ()}       # columnas con el nombre de la fila


def _f3_celdas(campo: str):
    """'Nota de Estudiantes (celdas …)!E7:E30' -> (hoja, [(fila, col), ...])."""
    texto, _, rango = campo.rpartition("!")
    hoja = next((h for h in R.EDITABLES if texto.strip().startswith(h)), None) or _elegir(texto, list(R.EDITABLES), "hoja")
    rango = rango.strip().upper().replace("$", "")
    m = re.fullmatch(r"([A-Z]{1,3}\d+)(?::([A-Z]{1,3}\d+))?", rango)
    if not m:
        raise HTTPException(400, f"«{rango}» no es una celda (ejemplo: C7) ni un rango (ejemplo: E7:E30).")
    (f0, c0), (f1, c1) = R._pos(m.group(1)), R._pos(m.group(2) or m.group(1))
    if f0 != f1 and c0 != c1:
        raise HTTPException(400, "El rango debe ser una sola columna o una sola fila (ejemplo: E7:E30).")
    celdas = [(f, c) for f in range(min(f0, f1), max(f0, f1) + 1) for c in range(min(c0, c1), max(c0, c1) + 1)]
    if len(celdas) > 200:
        raise HTTPException(400, "Máximo 200 celdas a la vez.")
    return hoja, celdas


def _f3_texto(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:g}"
    return re.sub(r"\s+", " ", str(v)).strip()


def _f3_contexto(calc, hoja, f, c) -> str:
    col = next((t for t in (_f3_texto(calc.valor(hoja, r, c)) for r in _CABECERA[hoja]) if t), "")
    fila = next((t for t in (_f3_texto(calc.valor(hoja, f, k)) for k in _RENGLON[hoja]) if t), "")
    partes = [p for p in (f"fila: {fila[:60]}" if fila else "", f"columna: {col[:60]}" if col else "") if p]
    return f" ({' · '.join(partes)})" if partes else ""


def _f3_valor(sid: str, campo: str) -> str:
    hoja, celdas = _f3_celdas(campo)
    p = _plantilla()
    entradas, _, _ = _guardado(sid, p)
    calc, _ = R.calcular(p, entradas)
    lineas = []
    for f, c in celdas[:15]:
        k = R.coord(f, c)
        marca = "" if p.es_editable(hoja, f, c) else "  [no se llena a mano]"
        lineas.append(f"{k}{_f3_contexto(calc, hoja, f, c)} = {_f3_texto(calc.valor(hoja, f, c)) or '(vacía)'}{marca}")
    if len(celdas) > 15:
        lineas.append(f"… y {len(celdas) - 15} celdas más")
    return "\n".join(lineas)


def _f3_cambiar(sid: str, campo: str, valor: str) -> str:
    hoja, celdas = _f3_celdas(campo)
    if not valor.strip():
        return "Sin cambios: no escribiste nada."
    p = _plantilla()
    malas = [R.coord(f, c) for f, c in celdas if not p.es_editable(hoja, f, c)]
    if malas:
        raise HTTPException(400, f"Estas celdas no se llenan a mano (tienen fórmula o están fuera de lo que llena el "
                                 f"docente: {', '.join(R.EDITABLES[hoja])}): {', '.join(malas[:10])}")
    valores = [""] if _vaciar(valor) else [x.strip() for x in valor.split("|")]
    if len(valores) == 1:
        valores = valores * len(celdas)
    if len(valores) != len(celdas):
        raise HTTPException(400, f"Escribiste {len(valores)} valores para {len(celdas)} celdas (sepáralos con |).")
    entradas, word, _ = _guardado(sid, p)
    propias = entradas.setdefault(hoja, {})
    for (f, c), v in zip(celdas, valores):
        propias[R.coord(f, c)] = v
    modelo.guardar_resultados(sid, R.limpiar_entradas(p, entradas), word)
    return f"Listo: {len(celdas)} celda(s) guardada(s) en «{hoja}».\n\nAhora:\n{_f3_valor(sid, campo)}"


# =============================================================== reportes («decir todo»)
def _llenos_silabo(sil: dict) -> int:
    campos = ("cResolucion", "cCompetencias", "cUnidades", "cLaboratorios", "cBibliografia", "cAporteResultados",
              "cMetodologia", "cFormulaEval", "cDetalleEval", "cSumilla")
    return sum(1 for k in campos if sil.get(k))


def _llenas_cv(cv: dict) -> int:
    return sum(1 for k, _ in FILAS_CV[1:] if any((e.get("valor") if isinstance(e, dict) else e) for e in cv.get(k) or []))


def _resumen_f3(sid: str, p) -> str:
    datos = modelo.leer_resultados(sid)
    if not datos:
        return "sin guardar todavía"
    entradas = R.limpiar_entradas(p, datos.get("celdas") or {})
    n = R.n_estudiantes(p, R._valores(p, entradas))
    instrumentos = sum(1 for f in range(8, 97) if (entradas.get(R.INSTRUMENTOS, {}).get(f"D{f}")
                                                   or p.libro.constantes[R.INSTRUMENTOS].get((f, 4))))
    return f"guardado el {datos.get('dGuardado') or '?'} · {instrumentos} partes de instrumentos · {n} estudiantes"


def _resumen() -> str:
    tablas = base.leer()
    secciones = modelo.listar_secciones()
    p = _plantilla()
    lineas = ["ACRE PROJECT · ABET EPIS UCSM — RESUMEN DE TODO EL PROYECTO",
              f"Fecha: {datetime.now():%Y-%m-%d %H:%M}", "",
              f"Cursos (secciones): {len(secciones)} · Cursos en catálogo: {len(tablas.get('CURSOS', []))} · "
              f"Docentes: {len(tablas.get('DOCENTES', []))} · Formatos oficiales: {len(modelo.listar_plantillas())}", ""]
    for i, s in enumerate(secciones, 1):
        sid = s["nCodSec"]
        sil = modelo.leer_silabo(s)
        try:
            cv = modelo.leer_cv(s)
            txt_cv = f"{_llenas_cv(cv)} de {len(FILAS_CV) - 1} filas con datos" + ("" if cv.get("bGuardado") else " (sin guardar)")
        except HTTPException as e:
            txt_cv = str(e.detail)
        ucsm = (f"subido ({sil.get('cNombrePdfUcsm') or 'PDF'}, {(sil.get('dExtraidoUcsm') or '')[:10]})"
                if sil.get("cArchivoPdfUcsm") else "no subido")
        aporte = ", ".join(f"{k}={v}" for k, v in (sil.get("cAporteResultados") or {}).items()) or "sin marcar"
        lineas += [f"{i}. {s['cNomCur']} ({s['cPeriodo']} · {(s.get('cTipoSeccion') or '').title()} · grupo {s.get('cGrupo') or '-'})",
                   f"   Docente: {nombre_docente(s)}",
                   f"   Sílabo UCSM: {ucsm}",
                   f"   Sílabo ABET: {_llenos_silabo(sil)} de 10 partes con datos · {len(sil.get('cUnidades') or [])} unidades · "
                   f"{len(sil.get('cBibliografia') or [])} referencias · aporte {aporte}",
                   f"   CV del docente: {txt_cv}",
                   f"   Formato 3: {_resumen_f3(sid, p)}",
                   f"   Mejoras: {len(modelo.listar_mejoras(sid, s))} acciones", ""]
    return "\n".join(lineas)


def _bloque(titulo: str, texto) -> list[str]:
    cuerpo = texto if isinstance(texto, str) else _ver_lista(texto)
    return [f"{titulo}:", *("   " + x for x in (cuerpo or "(vacío)").splitlines()), ""]


def _reporte(sid: str) -> str:
    ctx = modelo.seccion(sid)
    sil = modelo.leer_silabo(ctx)
    L = [f"{ctx['cNomCur'].upper()} — {ctx['cPeriodo']}", f"Sección: {sid}", f"Docente: {nombre_docente(ctx)}",
         f"Fecha del reporte: {datetime.now():%Y-%m-%d %H:%M}", "", "=" * 70, "SÍLABO ABET", "=" * 70]
    L += [f"Semestre: {ctx.get('nSemestre') or '-'} · Créditos: {ctx.get('nCreditos') or '-'} · Horas: "
          f"{ctx.get('nHorasTeo') or 0} teoría, {ctx.get('nHorasPra') or 0} práctica, {ctx.get('nHorasLab') or 0} laboratorio",
          f"Condición: {ctx.get('cCondicion') or '-'} · Prerrequisitos: {ctx.get('cPrerrequisitos') or '-'}",
          f"Formato: {sil.get('cFormato')} · Resolución: {sil.get('cResolucion') or '-'}", ""]
    L += _bloque("Sumilla (viene del sílabo UCSM)", sil.get("cSumilla") or "")
    L += _bloque("Competencias", sil.get("cCompetencias"))
    for u in sil.get("cUnidades") or []:
        L += _bloque(f"Unidad {u.get('numero')}: {u.get('titulo')} ({u.get('horas') or '?'} horas)", u.get("temas"))
    L += _bloque("Laboratorios", [lab.get("titulo") for lab in sil.get("cLaboratorios") or []])
    L += _bloque("Bibliografía", [b.get("referencia") for b in sil.get("cBibliografia") or []])
    L += _bloque("Aporte a Resultados del Estudiante", ", ".join(
        f"{k}={v}" for k, v in (sil.get("cAporteResultados") or {}).items()))
    L += _bloque("Metodología", sil.get("cMetodologia") or "")
    L += _bloque("Fórmula de evaluación", sil.get("cFormulaEval") or "")
    L += _bloque("Detalle de evaluación", sil.get("cDetalleEval") or "")

    L += ["=" * 70, "CV DEL DOCENTE", "=" * 70]
    try:
        cv = modelo.leer_cv(ctx)
        L += [f"Nombre: {cv.get('cNombre')} · Año: {cv.get('nAnio')}" + ("" if cv.get("bGuardado") else " (sin guardar)"), ""]
        for clave, rubro in FILAS_CV[1:]:
            items = cv.get(clave) or []
            if clave == "aEnlaces":
                items = [f"{e.get('etiqueta')}: {e.get('valor') or '-'}" for e in items]
            L += _bloque(rubro, items)
    except HTTPException as e:
        L += [str(e.detail), ""]

    L += ["=" * 70, "FORMATO 3 · MEDICIÓN DE RESULTADOS DEL ESTUDIANTE", "=" * 70]
    p = _plantilla()
    entradas, _, guardado = _guardado(sid, p)
    calc, n = R.calcular(p, entradas)
    v = lambda h, f, c: _f3_texto(calc.valor(h, f, c))
    L.append("Guardado: " + ((modelo.leer_resultados(sid) or {}).get("dGuardado") or "sí") if guardado else "Guardado: todavía no")
    L.append("")
    partes = [f"{v(R.INSTRUMENTOS, f, 3) or '·'} | {v(R.INSTRUMENTOS, f, 4)} | código {v(R.INSTRUMENTOS, f, 46) or '-'} | "
              f"máx. {v(R.INSTRUMENTOS, f, 47) or '-'}" for f in range(8, 97) if v(R.INSTRUMENTOS, f, 4)]
    L += _bloque(f"Instrumentos de evaluación ({len(partes)} partes)", partes)
    L += _bloque("Rango de calificación", [f"{v(R.RANGO, f, 1)} a {v(R.RANGO, f, 2)} → {v(R.RANGO, f, 3)} {v(R.RANGO, f, 4)}"
                                            for f in range(3, 8)])
    L += _bloque(f"Estudiantes ({n})", [v(R.NOTAS, f, 3) for f in range(R.FILAS_ESTUDIANTES[0], R.FILAS_ESTUDIANTES[0] + n)])
    datos = R.datos_excel(p, calc)
    res = []
    for r in datos["resultados"]:
        pct = " · ".join(f"nivel {k}: {R._porcentaje(x) or '-'}" for k, x in zip((5, 4, 3, 2, 1), r["pct"][:5]))
        res.append(f"{r['nombre']} → 4+5: {R._porcentaje(r['pct'][5]) or '-'} ({pct})")
    L += _bloque("Resultados (porcentaje de estudiantes por nivel)", "\n".join(res))
    acciones = [f"{a['resultado']} {a['codigo']}: " + ("; ".join(a["acciones"]) or "(sin acción)")
                for a in datos["acciones"] if a["resultado"] or a["acciones"]]
    L += _bloque("Acciones de mejora (Formato 3)", acciones)

    L += ["=" * 70, "MEJORAS (DOC 04)", "=" * 70]
    L += _bloque("Acciones", [f"{m['nNumero']}. [{m['cTipo']}] {m['cDescripcion']}" for m in modelo.listar_mejoras(sid, ctx)])
    return "\n".join(L)

