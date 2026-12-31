# Sílabo institucional UCSM (PDF) -> datos -> campos del Sílabo ABET.
#
#   1. Lectura del PDF  : texto y celdas con los espacios reconstruidos.
#   2. Secciones        : un parser por sección (contenidos, tablas 5/7/8, bibliografía...).
#   3. extraer_datos_ucsm(): todo el PDF -> dict fiel al documento (se guarda en cDatosUcsm).
#   4. ucsm_a_abet()    : dict UCSM -> campos del Sílabo ABET (reglas de mapeo) + avisos.
#
# No sabe nada de FastAPI ni de la base de datos.
import io
import re
import unicodedata

import pdfplumber

# =============================================================== 1. lectura del PDF
# El texto justificado del PDF UCSM no trae el carácter espacio (el hueco es solo
# posición): pdfplumber pegaría las palabras. Se reconstruye a nivel de carácter:
# hueco > 1.5pt entre caracteres de una misma línea = espacio (los reales miden ~2.75pt).
UMBRAL_ESPACIO_PT = 1.5


# Líneas de texto como (texto, borde derecho en pt), de arriba abajo.
def _lineas(chars) -> list[tuple[str, float]]:
    lineas = {}
    for c in chars:
        lineas.setdefault(round(c["top"], 0), []).append(c)
    salida = []
    for y in sorted(lineas):
        fila = sorted(lineas[y], key=lambda c: c["x0"])
        texto = fila[0]["text"]
        for anterior, actual in zip(fila, fila[1:]):
            texto += (" " if actual["x0"] - anterior["x1"] > UMBRAL_ESPACIO_PT else "") + actual["text"]
        salida.append((texto, max(c["x1"] for c in fila)))
    return salida


def _texto_por_caracteres(chars) -> str:
    return "\n".join(t for t, _ in _lineas(chars))


# Texto de una celda (bbox = x0, top, x1, bottom) con espacios reconstruidos.
def _texto_celda(pagina, bbox) -> str:
    if bbox is None:
        return ""
    x0, top, x1, bottom = bbox
    return _texto_por_caracteres([c for c in pagina.chars
                                  if c["x0"] >= x0 - 0.5 and c["x1"] <= x1 + 0.5
                                  and c["top"] >= top - 0.5 and c["bottom"] <= bottom + 0.5]).strip()


def _una_linea(texto: str) -> str:
    return re.sub(r"\s+", " ", texto or "").strip()


# Todas las filas de todas las tablas, en orden (celda vacía/fusionada = None).
# Las tablas que siguen en la página siguiente quedan seguidas.
def _filas_de_tablas(pdf):
    return [[[_texto_celda(pagina, celda) if celda else None for celda in fila.cells] for fila in tabla.rows]
            for pagina in pdf.pages for tabla in pagina.find_tables()]


# Texto entre el encabezado `inicio` y `fin` (o hasta el final). Búsqueda literal.
def _extraer_seccion(texto: str, inicio: str, fin: str | None) -> str:
    pos_inicio = texto.find(inicio)
    if pos_inicio == -1:
        return ""
    pos_inicio += len(inicio)
    pos_fin = texto.find(fin, pos_inicio) if fin else -1
    return texto[pos_inicio:pos_fin if pos_fin != -1 else None].strip()


# =============================================================== 2. secciones
_FASES = {"PRIMERA": 1, "SEGUNDA": 2, "TERCERA": 3, "CUARTA": 4}
_NUMEROS = {"dieciséis": 16, "dieciseis": 16, "diecisiete": 17, "dieciocho": 18, "diecinueve": 19, "veinte": 20}


def _num_o_none(texto: str) -> int | None:
    return int(texto) if re.fullmatch(r"\d+", texto or "") else None
_RE_FASE = re.compile(r"^(PRIMERA|SEGUNDA|TERCERA|CUARTA)\s+FASE$", re.IGNORECASE)
_RE_TITULO_UNIDAD = re.compile(r"^TITULO:\s*(.+)$", re.IGNORECASE)
_RE_TEMA_UNIDAD = re.compile(r"^(?:\d+\.\d+\.?|Tema\s*\d+\s*[:.\-])\s*(.+)$", re.IGNORECASE)


# Cada competencia viene envuelta en 1-3 líneas. Una línea sigue en la siguiente si esta empieza
# en minúscula, o si llega casi al margen derecho y no termina en punto; si no, empieza otra.
# (2025: terminan en punto · 2026: sin punto, una por renglón.)
def _items_por_lineas(lineas: list[tuple[str, float]], margen: float) -> list:
    items = []
    for i, (texto, borde) in enumerate(lineas):
        texto = texto.strip()
        if not texto:
            continue
        anterior = lineas[i - 1] if i and items else None
        sigue = anterior is not None and (texto[:1].islower() or (
            not anterior[0].rstrip().endswith(".") and anterior[1] >= margen - 40))
        if sigue:
            items[-1] += " " + texto
        else:
            items.append(texto)
    return [_una_linea(x) for x in items]


# Líneas (con borde) entre dos encabezados del documento.
def _lineas_entre(lineas: list[tuple[str, float]], inicio: str, fin: str) -> list[tuple[str, float]]:
    dentro, salida = False, []
    for texto, borde in lineas:
        if not dentro:
            if inicio in texto:
                dentro = True
            continue
        if fin in texto:
            break
        salida.append((texto, borde))
    return salida


# PRIMERA/SEGUNDA/TERCERA FASE + 'TITULO: x' + temas numerados 'N.N. texto'.
def _contenidos(bloque: str) -> list:
    unidades, actual, fase = [], None, None
    for linea in bloque.splitlines():
        if not (linea := linea.strip()):
            continue
        if m := _RE_FASE.match(linea):
            fase = _FASES[m.group(1).upper()]
        elif m := _RE_TITULO_UNIDAD.match(linea):
            actual = {"numero": len(unidades) + 1, "fase": fase or len(unidades) + 1,
                      "titulo": m.group(1).strip(), "temas": []}
            unidades.append(actual)
        elif (m := _RE_TEMA_UNIDAD.match(linea)) and actual is not None:
            actual["temas"].append(m.group(1).strip())
        elif actual is not None and actual["temas"]:
            actual["temas"][-1] += " " + linea  # tema largo envuelto en dos líneas
    return unidades


# Línea que solo trae un autor ('PÉREZ VERA, YASIEL'): sin año, sin cifras ni paréntesis.
_RE_SOLO_AUTOR = re.compile(r"^[A-ZÁÉÍÓÚÑÜ][A-ZÁÉÍÓÚÑÜ .'\-]*,\s*[A-ZÁÉÍÓÚÑÜ][A-ZÁÉÍÓÚÑÜ .'\-/]*$")


# Una referencia -> {referencia, autores, anio, codigo} ('AUTOR (2024) TÍTULO EDITORIAL>código').
def _referencia(lineas: list) -> dict:
    partes = []
    for i, linea in enumerate(lineas):  # autores en renglones propios (antes del año) se unen con '/'
        sep = "/" if i and _RE_SOLO_AUTOR.match(lineas[i - 1]) and not re.search(r"\(\d{4}\)", lineas[i - 1]) else " "
        partes.append((sep if i else "") + linea)
    texto = re.sub(r"\s{2,}", " ", "".join(partes)).strip()
    ref = {"referencia": texto}
    if m := re.match(r"^(.*?)\s*\((\d{4})\)", texto):
        ref["autores"] = [a.strip(" .") for a in m.group(1).split("/") if a.strip(" .")]
        ref["anio"] = int(m.group(2))
    if m := re.search(r">\s*(\S+)\s*$", texto):
        ref["codigo"] = m.group(1)
    return ref


# Cada referencia ocupa 2-3 líneas y termina con 'EDITORIAL>código'.
def _bibliografia(bloque: str) -> list:
    referencias, buffer = [], []
    for linea in bloque.splitlines():
        if not (linea := linea.strip()):
            continue
        buffer.append(linea)
        if re.search(r">\S+\s*$", linea):
            referencias.append(_referencia(buffer))
            buffer = []
    if buffer:  # texto colgante sin '>código' al final: se guarda igual
        referencias.append(_referencia(buffer))
    return referencias


# Sección 9: 'Denominación: ...' + viñetas 'Propósito: ...', 'Indicadores: ...'.
def _bloque_actividad(bloque: str) -> dict:
    datos, clave = {}, None
    for linea in bloque.splitlines():
        if not (linea := linea.strip().lstrip("•·-").strip()):
            continue
        m = re.match(r"^(Denominaci[oó]n|Prop[oó]sito|Indicadores|Beneficiarios|Responsables|Cronograma)\s*:\s*(.*)$",
                     linea, re.IGNORECASE)
        if m:
            clave = m.group(1).lower().replace("ó", "o")
            datos[clave] = m.group(2).strip()
        elif clave:
            datos[clave] = (datos[clave] + " " + linea).strip()
    return datos


def _num_fase(texto) -> int | None:
    m = re.search(r"(PRIMERA|SEGUNDA|TERCERA|CUARTA)", texto.upper()) if texto else None
    return _FASES[m.group(1)] if m else None


def _encabezado_tiene(fila, textos) -> bool:
    texto = " ".join(c for c in fila if c).upper()
    return all(e.upper() in texto for e in textos)


# Primera tabla cuyas 3 primeras filas contienen TODOS los textos dados (en una fila).
def _buscar_tabla(tablas, encabezado_contiene: list[str]):
    return next((filas for filas in tablas if any(_encabezado_tiene(f, encabezado_contiene) for f in filas[:3])), None)


# Tabla con ese encabezado + las siguientes con la misma cantidad de columnas
# (su continuación en la página siguiente).
def _tablas_continuas(tablas, encabezado_contiene: list[str], columnas: int):
    for i, filas in enumerate(tablas):
        if _encabezado_tiene(filas[0] if filas else [], encabezado_contiene):
            juntas = list(filas)
            for siguiente in tablas[i + 1:]:
                if not (siguiente and len(siguiente[0]) == columnas and not any(
                        c and c.upper() in ("NRO", "TIPO", "FASE") for c in siguiente[0])):
                    break
                juntas.extend(siguiente)
            return juntas
    return None


# Fila numérica de la tabla de horas. Dos formatos conocidos:
#   11 valores (LP1 2025): Créd | HTP HTV PDA HJP HPV HJPV | T.pres T.virt P.pres P.virt
#    8 valores (IN 2026) : Créd | Teóricas Práct.Aula Jefe Prácticas Virtuales | T P Virtuales
# En el de 8, las "Horas Virtuales" se cuentan como teoría virtual (HTV).
def _horas(tablas) -> dict:
    for filas in tablas:
        for fila in filas:
            valores = [c for c in fila if c not in (None, "")]
            if not valores or not all(re.fullmatch(r"\d+", v) for v in valores):
                continue
            n = [int(v) for v in valores]
            if len(n) == 11:
                return {"creditos": n[0],
                        "semanales": {"HTP": n[1], "HTV": n[2], "PDA": n[3], "HJP": n[4], "HPV": n[5], "HJPV": n[6]},
                        "semestrales": {"teoriaPresencial": n[7], "teoriaVirtual": n[8],
                                        "practicaPresencial": n[9], "practicaVirtual": n[10]}}
            if len(n) == 8:
                return {"creditos": n[0],
                        "semanales": {"HTP": n[1], "HTV": n[4], "PDA": n[2], "HJP": n[3], "HPV": 0, "HJPV": 0},
                        "semestrales": {"teoriaPresencial": n[5], "teoriaVirtual": n[7],
                                        "practicaPresencial": n[6], "practicaVirtual": 0},
                        "formatoHoras": "8 columnas (horas virtuales contadas como teoría virtual)"}
    return {}


# Filas 'código | nombre' (equivalencias).
def _codigo_nombre(filas) -> list:
    return [{"codigo": celdas[0], "nombre": _una_linea(celdas[1])}
            for celdas in ([c for c in fila if c] for fila in filas or [])
            if len(celdas) >= 2 and re.fullmatch(r"\d{5,}", celdas[0])]


def _resultados_aprendizaje(filas) -> list:
    salida, fase = [], None
    for fila in filas or []:
        if len(fila) < 3:
            continue
        fase = _num_fase(fila[0]) or fase
        tipo, texto = fila[1], fila[2]
        if tipo and tipo.upper() != "TIPO" and texto:
            salida.append({"fase": fase, "tipo": _una_linea(tipo), "aprendizaje": _una_linea(texto)})
    return salida


def _estrategias(filas) -> list:
    salida, fase = [], None
    for fila in filas or []:
        if len(fila) < 3:
            continue
        fase = _num_fase(fila[0]) or fase
        if fila[1] and re.fullmatch(r"\d+", fila[1].strip()):
            salida.append({"fase": fase, "numero": int(fila[1]), "estrategia": _una_linea(fila[2])})
    return salida


# Tabla 8: Fase | Tipo (T / J.P.) | Evaluación | Evidencia | Se califica con.
# Las celdas fusionadas llegan en None: se arrastra el último valor visto.
def _evaluacion(filas) -> list:
    salida = []
    fase = tipo = evaluacion = None
    for fila in filas or []:
        if len(fila) < 5:
            continue
        celdas = fila[-5:]
        if celdas[0] and celdas[0].strip().upper() == "FASE":
            continue
        if celdas[0] is not None and _num_fase(celdas[0]):
            fase = _num_fase(celdas[0])
            tipo = evaluacion = None
        if celdas[1]:
            tipo = _una_linea(celdas[1])
        if celdas[2]:
            evaluacion = _una_linea(celdas[2])
        evidencia = _una_linea(celdas[3] or "")
        if evidencia and fase is not None:
            salida.append({"fase": fase, "tipo": tipo, "evaluacion": evaluacion,
                           "evidencia": evidencia, "instrumento": _una_linea(celdas[4] or "") or None})
    return salida


# La tabla de docentes es la que tiene correos en la 3ra columna (buscarla por el título
# falla: la sección 9 también dice "Docentes y jefes de prácticas...").
def _docentes(tablas) -> list:
    filas = next((t for t in tablas if any(len(f) >= 4 and f[2] and re.search(r"\S+@\S+", f[2]) for f in t)), None)
    return [{"nombre": _una_linea(f[0]), "categoria": _una_linea(f[1]),
             "rol": "Jefe de prácticas" if re.search(r"jefe", f[1] or "", re.I) else "Docente",
             "email": re.sub(r"\s+", "", f[2]).lower(),  # 'jperez@ucsm.edu.p\ne' -> '...edu.pe'
             "ambiente": _una_linea(f[3]).replace("- ", "-")}
            for f in filas or [] if len(f) >= 4 and f[2] and "@" in f[2]]


# =============================================================== 3. PDF -> dict
# Filas de todas las tablas con al menos una fila de esa sección (une tablas partidas).
def _filas_de_tablas_con(tablas, es_fila_de_la_seccion) -> list:
    return [f for t in tablas if any(es_fila_de_la_seccion(x) for x in t) for f in t]


# Lee TODO el sílabo UCSM (10 secciones + docentes) a un diccionario fiel al documento.
def extraer_datos_ucsm(contenido: bytes) -> dict:
    with pdfplumber.open(io.BytesIO(contenido)) as pdf:
        lineas = [linea for p in pdf.pages for linea in _lineas(p.chars)]
        tablas = _filas_de_tablas(pdf)
    texto = "\n".join(t for t, _ in lineas)
    margen = max((b for _, b in lineas), default=0)  # borde derecho del texto (margen de la página)

    ident = {}
    for clave, etiqueta in (("facultad", "FACULTAD"), ("departamento", "DEPARTAMENTO ACADÉMICO"),
                            ("escuela", "ESCUELA PROFESIONAL")):
        if m := re.search(rf"^{etiqueta}\s*:\s*(.+)$", texto, re.MULTILINE):
            ident[clave] = m.group(1).strip()
    if m := re.search(r"Nombre de la asignatura:\s*\n?\s*(.+)", texto):
        ident["nombre"] = m.group(1).strip()
    if m := re.search(r"Plan de estudio:.*?Código de la asignatura:\s*\n\s*(\S+)\s+(\S+)", texto, re.DOTALL):
        ident["planEstudio"], ident["codigo"] = m.group(1), m.group(2)
    if m := re.search(r"Semestre académico en que se desarrolla:\s*\n\s*(\d+)", texto):
        ident["semestre"] = int(m.group(1))
    if m := re.search(r"distribuye en (\w+)\s+fases", texto):
        ident["fases"] = {"dos": 2, "tres": 3, "cuatro": 4}.get(m.group(1).lower())
    celdas = "\n".join(c for t in tablas for f in t for c in f if c)  # el recuadro de la derecha va en una celda
    if m := re.search(r"comprende\s+(\w+)\s+semanas", celdas) or re.search(r"comprende\s+(\w+)\s+semanas", texto):
        ident["semanas"] = _NUMEROS.get(m.group(1).lower()) or _num_o_none(m.group(1))
    if m := re.search(r"(\d+-CU-\d{4})", texto):
        ident["resolucion"] = m.group(1)
    ident.update(_horas(tablas))
    ident["equivalencias"] = _codigo_nombre(_buscar_tabla([t for t in tablas if len(t[0]) == 2], ["Código", "Nombre"]))
    ident["prerrequisitos"] = [{"codigo": m.group(1), "nombre": m.group(2).strip()} for m in re.finditer(
        r"^(\d{5,})\s+(.+)$", _extraer_seccion(texto, "Pre-Requisitos", "2. SUMILLA"), re.MULTILINE)]

    bloque_9 = _extraer_seccion(texto, "9. ACTIVIDADES DE INVESTIGACIÓN FORMATIVA", "10. BIBLIOGRAFÍA")
    return {
        "identificacion": ident,
        "sumilla": _una_linea(_extraer_seccion(texto, "2. SUMILLA", "3. COMPETENCIAS DEL PERFIL DE EGRESO")) or None,
        "competenciasPerfilEgreso": [l.strip() for l in _extraer_seccion(
            texto, "3. COMPETENCIAS DEL PERFIL DE EGRESO", "4. COMPETENCIAS ESPECÍFICAS").splitlines() if l.strip()],
        "competenciasEspecificas": _items_por_lineas(_lineas_entre(
            lineas, "4. COMPETENCIAS ESPECÍFICAS", "5. RESULTADOS DE APRENDIZAJE"), margen),
        # Tablas 5 y 8 pueden partirse en dos páginas: se juntan TODAS las partes, en orden.
        "resultadosAprendizaje": _resultados_aprendizaje(_filas_de_tablas_con(
            tablas, lambda f: len(f) >= 3 and (f[1] or "").strip() in ("Conocimiento", "Desempeño", "Producto"))),
        "contenidos": _contenidos(_extraer_seccion(texto, "6. CONTENIDOS", "7. ESTRATEGIAS DIDÁCTICAS")),
        "estrategias": _estrategias(_tablas_continuas(tablas, ["Nro", "Estrategia"], 3)),
        "evaluacion": _evaluacion(_filas_de_tablas_con(
            tablas, lambda f: len(f) >= 5 and any((c or "").startswith("Evidencia del") for c in f))),
        "investigacionFormativa": _bloque_actividad(
            _extraer_seccion(bloque_9, "INVESTIGACIÓN FORMATIVA", "RESPONSABILIDAD UNIVERSITARIA")),
        "responsabilidadSocial": _bloque_actividad(_extraer_seccion(bloque_9, "RESPONSABILIDAD UNIVERSITARIA", None)),
        "bibliografia": _bibliografia(_extraer_seccion(texto, "10. BIBLIOGRAFÍA", "DOCENTES Y JEFES DE PRÁCTICA")),
        "docentes": _docentes(tablas),
    }


# =============================================================== 4. UCSM -> Sílabo ABET
# Decisiones: el perfil de egreso NO se mapea a Student Outcomes (A/R lo marca el
# docente); fórmula de evaluación y laboratorios no vienen en el UCSM.
_NOMBRE_TIPO_EVAL = {"T": "Teoría", "J.P.": "Jefe de Prácticas"}
_ORDINAL = {1: "Primera", 2: "Segunda", 3: "Tercera", 4: "Cuarta"}


def _metodologia(estrategias: list) -> str | None:
    if not estrategias:
        return None
    unicas = list(dict.fromkeys(e["estrategia"] for e in estrategias))
    alcance = "en cada una de sus fases" if len({e["fase"] for e in estrategias if e["fase"]}) > 1 else "durante el curso"
    return f"El curso se desarrolla aplicando las siguientes estrategias didácticas {alcance}: " + ", ".join(unicas) + "."


# Leyenda de la fórmula, como en el sílabo ABET aprobado: ET1/EP1... por fase según la tabla 8
# (T = teoría, J.P. = prácticas) y "PF :  Promedio Final".
def leyenda_evaluacion(evaluacion: list) -> str | None:
    lineas = []
    for fase in sorted({e["fase"] for e in evaluacion or [] if e.get("fase")}):
        tipos = {(e.get("tipo") or "").upper() for e in evaluacion if e.get("fase") == fase}
        ordinal = _ORDINAL.get(fase, str(fase))
        if "T" in tipos:
            lineas.append(f"ET{fase}: Evaluación Teoría {ordinal} fase.")
        if any(t.startswith("J") for t in tipos):
            lineas.append(f"EP{fase}: Evaluación Prácticas {ordinal} fase.")
    return "\n".join(lineas + ["PF :  Promedio Final"]) if lineas else None


# Detalle de evaluación que se generaba antes (tabla 8 en texto): sirve para reconocerlo y
# cambiarlo por la leyenda si el docente no lo editó.
def detalle_evaluacion_anterior(evaluacion: list) -> str | None:
    return _detalle_evaluacion(evaluacion)


# Tabla 8 en texto: una línea por fase y tipo de evaluación.
def _detalle_evaluacion(evaluacion: list) -> str | None:
    if not evaluacion:
        return None
    grupos = {}
    for e in evaluacion:
        grupos.setdefault((e["fase"], e["tipo"], e["evaluacion"]), []).append(e)
    lineas, fase_actual = [], None
    for (fase, tipo, evaluacion_), items in grupos.items():
        if fase != fase_actual:
            lineas.append(f"{_ORDINAL.get(fase, fase)} Fase:")
            fase_actual = fase
        evidencias = ", ".join(i["evidencia"] + (f" ({i['instrumento']})" if i["instrumento"] else "") for i in items)
        lineas.append(f"- {evaluacion_} [{_NOMBRE_TIPO_EVAL.get(tipo, tipo) or ''}]: {evidencias}")
    return "\n".join(lineas)


def _clave_curso(texto: str | None) -> str:
    sin_tildes = "".join(c for c in unicodedata.normalize("NFD", texto or "") if unicodedata.category(c) != "Mn")
    return re.sub(r"[^A-Z0-9]+", " ", sin_tildes.upper()).strip()


# Prerrequisitos que tienen sentido: un curso no es prerrequisito de sí mismo (mismo código, uno de
# sus códigos equivalentes o el mismo nombre).
def prerrequisitos_validos(ident: dict) -> list:
    propios = {ident.get("codigo")} | {e.get("codigo") for e in ident.get("equivalencias") or []}
    nombre = _clave_curso(ident.get("nombre"))
    return [p for p in ident.get("prerrequisitos") or []
            if p.get("codigo") not in propios and _clave_curso(p.get("nombre")) != nombre]


# Devuelve las claves de PUT /silabo + 'curso' + 'cAlias' + 'avisos' + 'resumen'.
def ucsm_a_abet(datos: dict) -> dict:
    ident = datos.get("identificacion") or {}
    avisos = ["Extraído del sílabo UCSM: revisa cada campo antes de firmar, sobre todo "
              "Metodología y la leyenda de la fórmula (redactadas a partir de las tablas 7 y 8)."]

    curso = {}
    if ident.get("planEstudio"):
        curso["cPlanEstudio"] = ident["planEstudio"]
    if ident.get("semestre") is not None:
        curso["nSemestre"] = ident["semestre"]
    if ident.get("creditos") is not None:
        curso["nCreditos"] = ident["creditos"]
    if sem := ident.get("semanales"):
        # HTP=teoría presencial, PDA=práctica de aula, HJP=práctica con jefe de práctica (laboratorio)
        curso["nHorasTeo"] = sem["HTP"] + sem["HTV"]
        curso["nHorasPra"] = sem["PDA"] + sem["HPV"]
        curso["nHorasLab"] = sem["HJP"] + sem["HJPV"]
        if ident.get("formatoHoras"):
            avisos.append("Este sílabo trae la tabla de horas de " + ident["formatoHoras"] + "; revisa las horas.")
    else:
        avisos.append("No se encontró la tabla de horas semanales; revísalas a mano.")
    if "prerrequisitos" in ident:  # opcional: si el sílabo no trae ninguno (o solo el mismo curso) queda vacío
        pre = prerrequisitos_validos(ident)
        curso["cPrerrequisitos"] = ", ".join(f"{p['codigo']} {p['nombre']}" for p in pre)

    contenidos = datos.get("contenidos") or []
    total = sum((ident.get("semestrales") or {}).values())
    horas_u = round(total / len(contenidos)) if total and contenidos else None  # repartido en partes iguales
    unidades = [{"numero": u["numero"], "fase": u.get("fase"), "titulo": u["titulo"], "temas": u["temas"],
                 **({"horas": horas_u} if horas_u else {})} for u in contenidos]
    if horas_u:
        avisos.append(f"Horas por unidad = total de horas semestrales repartido en partes iguales "
                      f"({horas_u} h c/u); ajústalas si una unidad dura más.")
    if not unidades:
        avisos.append("No se pudieron leer los Contenidos (sección 6); revísalos a mano.")
    metodologia = _metodologia(datos.get("estrategias") or [])
    detalle = leyenda_evaluacion(datos.get("evaluacion") or [])
    avisos.append("El sílabo UCSM no trae Laboratorios ni las marcas D/I de los Resultados del Estudiante: "
                  "esos campos se llenan a mano. La fórmula de evaluación se pone sola.")

    resumen = []
    if datos.get("sumilla"):
        resumen.append("Sumilla")
    if datos.get("competenciasEspecificas"):
        resumen.append(f"{len(datos['competenciasEspecificas'])} competencia(s) específica(s)")
    if unidades:
        resumen.append(f"{len(unidades)} unidad(es) de aprendizaje ({sum(len(u['temas']) for u in unidades)} tema(s) en total)")
    if metodologia:
        resumen.append(f"Metodología ({len(set(e['estrategia'] for e in datos['estrategias']))} estrategias)")
    if detalle:
        resumen.append("Leyenda de la fórmula de evaluación (ET/EP por fase)")
    if datos.get("bibliografia"):
        resumen.append(f"{len(datos['bibliografia'])} referencia(s) bibliográfica(s)")
    for etiqueta, clave in (("Plan de estudio", "cPlanEstudio"), ("Semestre", "nSemestre"),
                            ("Créditos", "nCreditos"), ("Prerrequisitos", "cPrerrequisitos")):
        if curso.get(clave) not in (None, ""):
            resumen.append(f"{etiqueta}: {curso[clave]}")
    if "nHorasTeo" in curso:
        resumen.append(f"Horas: Teoría={curso['nHorasTeo']}, Práctica={curso['nHorasPra']}, Laboratorio={curso['nHorasLab']}")
    if ident.get("codigo"):
        resumen.append(f"Código UCSM {ident['codigo']} (se guarda como alias del curso)")
    if len(resumen) <= 1:
        avisos.append("No se pudo extraer casi nada de este PDF: ¿es realmente un sílabo UCSM?")

    return {
        "cSumilla": datos.get("sumilla"), "cMetodologia": metodologia,
        "cFormulaEval": None,                 # el sílabo UCSM no la trae
        "cDetalleEval": detalle,
        "cCompetencias": datos.get("competenciasEspecificas") or [],
        "cUnidades": unidades,
        "cLaboratorios": [],                  # el sílabo UCSM no lista laboratorios
        "cBibliografia": datos.get("bibliografia") or [],
        "cAporteResultados": {},              # decisión: NO se mapea el perfil de egreso a SO
        "cResolucion": ident.get("resolucion"),
        "curso": curso, "cAlias": ident.get("codigo"), "avisos": avisos, "resumen": resumen,
    }


# Extrae todo el sílabo UCSM y lo traduce al Sílabo ABET (+ 'datosUcsm' con la extracción).
def parsear_silabo_pdf_ucsm(contenido: bytes) -> dict:
    datos = extraer_datos_ucsm(contenido)
    return {**ucsm_a_abet(datos), "datosUcsm": datos}
