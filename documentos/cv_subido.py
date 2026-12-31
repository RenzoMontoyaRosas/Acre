# CV que sube el docente en la pestaña Currículum (PDF o Word) -> datos -> filas del CV ABET.
# Misma lógica que el sílabo UCSM (documentos/ucsm.py):
#
#   1. Lectura del archivo : PDF (texto por caracteres, como el sílabo) o Word -> líneas con su sangría.
#   2. Secciones           : títulos del CV (español o inglés) -> secciones -> entradas (periodo + texto).
#   3. extraer_datos_cv()  : todo el CV -> dict fiel al documento (se guarda en cDatosCv).
#   4. cv_a_abet()         : dict del CV -> filas del CV ABET (reglas de mapeo) + avisos + resumen.
#
# El texto se copia en el idioma del CV (no se traduce). Si el CV ya viene en el formato ABET
# (tabla rubro | viñetas, p.ej. el CV ABET del año pasado) se lee fila por fila.
# No sabe nada de FastAPI ni de la base de datos.
import io
import re
import unicodedata
from collections import Counter

import pdfplumber

from documentos.cv import FILAS, LISTAS
from documentos.ucsm import UMBRAL_ESPACIO_PT

RUBROS = dict(FILAS)  # campo -> rubro del formato ("aGrados" -> "Grados Académicos")


# =============================================================== utilidades de texto
def _sin_tildes(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto or "") if unicodedata.category(c) != "Mn")


# 'Formación académica:' -> 'FORMACION ACADEMICA' (para comparar títulos y rubros).
def _clave(texto: str) -> str:
    return re.sub(r"[^A-Z0-9]+", " ", _sin_tildes(texto).upper()).strip()


def _una_linea(texto: str) -> str:
    return re.sub(r"\s+", " ", texto or "").strip()


_VINETAS = "•·▪◦●○■□➢►▶✓✔-–*"
_RE_VINETA = re.compile(rf"^\s*(?:[{re.escape(_VINETAS)}]|o(?=\s))\s*")
_MESES = (r"ene(?:ro)?|feb(?:rero)?|mar(?:zo)?|abr(?:il)?|may(?:o)?|jun(?:io)?|jul(?:io)?|ago(?:sto)?|"
          r"set(?:iembre)?|sep(?:tiembre)?|oct(?:ubre)?|nov(?:iembre)?|dic(?:iembre)?|"
          r"jan(?:uary)?|february|march|april|june|july|aug(?:ust)?|sept?(?:ember)?|october|november|dec(?:ember)?")
_FIN_PERIODO = r"(?:19|20)\d{2}|present[e]?|actual(?:idad|mente)?|(?:a\s+)?la\s+fecha|hoy|now|current|today"
_PERIODO = (rf"(?:(?:{_MESES})\.?\s+(?:de\s+|del\s+)?)?(?:19|20)\d{{2}}"
            rf"(?:\s*(?:[-–—/]|a|al|to|hasta)\s*(?:(?:{_MESES})\.?\s+(?:de\s+|del\s+)?)?(?:{_FIN_PERIODO}))?")
# '2010 : Universidad…' · '1992 – Present: Faculty…' · '(2015-2018) Docente…' · '2010 – 2015' (sola)
_RE_PERIODO = re.compile(rf"^\(?(?P<p>{_PERIODO})\)?\s*(?:(?:[:|–—-]|\.(?=\s))\s*|\s+|$)(?P<r>.*)$", re.I)
_RE_FECHA_FIRMA = re.compile(rf"^[A-ZÁÉÍÓÚÑ][\wÁÉÍÓÚáéíóúñÑ .]+,\s*(?:\d{{1,2}}\s+(?:de\s+)?)?(?:{_MESES})\.?\s+"
                             rf"(?:de\s+|del\s+)?(?:19|20)\d{{2}}\.?$", re.I)
_RE_PAGINA = re.compile(r"^(?:p[áa]g(?:ina)?\.?|page)?\s*\d+\s*(?:(?:de|of|/)\s*\d+)?$|^-\s*\d+\s*-$", re.I)
_RE_TITULO_CV = re.compile(r"^(?:CURRICULUM|CURR[IÍ]CULUM)\s*(?:VITAE|VITAE\s+DEL?\s+DOCENTE)?$|^HOJA DE VIDA$|^RESUME$|^CV$", re.I)
_RE_URL = re.compile(r"(?:https?://|www\.)[^\s<>\"']+|\b(?:orcid\.org|linkedin\.com|scholar\.google\.[a-z.]+|"
                     r"researchgate\.net|ctivitae\.concytec\.gob\.pe|github\.com)/[^\s<>\"']+", re.I)
_RE_CORREO = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
_RE_ORCID = re.compile(r"\b\d{4}-\d{4}-\d{4}-\d{3}[\dX]\b")


def _quitar_vineta(texto: str) -> tuple[str, bool]:
    m = _RE_VINETA.match(texto)
    return (texto[m.end():].strip(), True) if m and texto[m.end():].strip() else (texto.strip(), False)


# =============================================================== 1. lectura del archivo
# Una línea = {t: texto, x0/x1: bordes (pt; None en Word), tam: letra, neg: negrita, vin: empieza
# con viñeta, pag: página}. En el PDF el texto se rearma por caracteres (hueco > 1.5 pt = espacio),
# igual que el sílabo UCSM.
def _lineas_chars(chars, pag=0) -> list[dict]:
    # Un renglón = caracteres cuya altura difiere en menos de 3 pt de la del primero (así la viñeta
    # o el "º" de "N°", que van 1 pt más abajo o arriba, quedan en su renglón y no en uno aparte).
    filas = {}
    y = None
    for c in sorted(chars, key=lambda c: c["top"]):
        if y is None or c["top"] - y > 3:
            y = c["top"]
        filas.setdefault(round(y, 1), []).append(c)
    salida = []
    for y in sorted(filas):
        fila = sorted(filas[y], key=lambda c: c["x0"])
        texto = fila[0]["text"]
        for anterior, actual in zip(fila, fila[1:]):
            texto += (" " if actual["x0"] - anterior["x1"] > UMBRAL_ESPACIO_PT else "") + actual["text"]
        texto = _una_linea(texto)
        if not texto:
            continue
        letras = [c for c in fila if c["text"].strip()]
        fuente = Counter(c.get("fontname", "") for c in letras).most_common(1)[0][0] if letras else ""
        salida.append({"t": texto, "x0": letras[0]["x0"] if letras else fila[0]["x0"], "x1": max(c["x1"] for c in fila),
                       "tam": round(Counter(round(c["size"], 1) for c in letras).most_common(1)[0][0], 1) if letras else 0,
                       "neg": bool(re.search(r"bold|black|heavy|,b\b", fuente, re.I)), "top": y, "pag": pag})
    return salida


# Celdas de 2 columnas (rubro | contenido) de las tablas del PDF, con las líneas del contenido.
def _filas_tablas_pdf(pagina) -> list[tuple[str, list[dict]]]:
    filas = []
    for tabla in pagina.find_tables():
        for fila in tabla.rows:
            celdas = [c for c in fila.cells if c]
            if len(celdas) != 2:
                continue
            (a0, at, a1, ab), (b0, bt, b1, bb) = celdas
            dentro = lambda c, x0, t, x1, b: c["x0"] >= x0 - .5 and c["x1"] <= x1 + .5 and c["top"] >= t - .5 and c["bottom"] <= b + .5
            rubro = " ".join(l["t"] for l in _lineas_chars([c for c in pagina.chars if dentro(c, a0, at, a1, ab)]))
            lineas = _lineas_chars([c for c in pagina.chars if dentro(c, b0, bt, b1, bb)])
            filas.append((rubro, lineas))
    return filas


# Encabezados y pies que se repiten en cada página (nombre, "Currículum Vitae", número de página).
def _quitar_repetidos(paginas: list[list[dict]], altos: list[float]) -> tuple[list[dict], list[str]]:
    if len(paginas) < 2:
        return [l for p in paginas for l in p if not _RE_PAGINA.match(l["t"])], []
    en_borde = lambda l, alto: l["top"] < alto * .12 or l["top"] > alto * .88
    cuenta = Counter()
    for p, alto in zip(paginas, altos):
        cuenta.update({_clave(l["t"]) for l in p if en_borde(l, alto)})
    repetidos = {k for k, n in cuenta.items() if k and n >= 2}
    quitados = list(dict.fromkeys(l["t"] for p in paginas for l in p if _clave(l["t"]) in repetidos))
    return [l for p in paginas for l in p if _clave(l["t"]) not in repetidos and not _RE_PAGINA.match(l["t"])], quitados


def _leer_pdf(contenido: bytes) -> dict:
    with pdfplumber.open(io.BytesIO(contenido)) as pdf:
        paginas = [_lineas_chars(p.chars, i) for i, p in enumerate(pdf.pages)]
        altos = [p.height for p in pdf.pages]
        tablas = [f for p in pdf.pages for f in _filas_tablas_pdf(p)]
    lineas, encabezados = _quitar_repetidos(paginas, altos)
    margen = max((l["x1"] for l in lineas), default=0)
    return {"lineas": lineas, "margen": margen, "tablas": tablas, "encabezados": encabezados}


# --- Word (.docx): cada párrafo es una línea (no hay renglones partidos); la sangría sale del
# formato del párrafo o de los tabuladores del comienzo. Las tablas de maquetación (periodo | texto)
# se leen fila por fila como "periodo : texto".
def _sangria_docx(p) -> float:
    pt = lambda v: v.pt if v is not None else 0
    fmt, estilo = p.paragraph_format, p.style.paragraph_format if p.style is not None else None
    izq = pt(fmt.left_indent) or (pt(estilo.left_indent) if estilo is not None else 0)
    return izq + 36 * (len(p.text) - len(p.text.lstrip("\t")))


def _vineta_docx(p) -> bool:
    ppr = p._p.pPr
    return (ppr is not None and ppr.numPr is not None) or bool(_RE_VINETA.match(p.text))


def _tam_docx(p) -> float:
    tams = [r.font.size.pt for r in p.runs if r.font.size is not None and r.text.strip()]
    if not tams and p.style is not None and p.style.font is not None and p.style.font.size is not None:
        tams = [p.style.font.size.pt]
    return max(tams, default=0)


def _lineas_parrafo(p, extra_ind=0.0, prefijo="") -> list[dict]:
    texto = p.text
    if not texto.strip():
        return []
    estilo = (p.style.name if p.style is not None else "") or ""
    runs = [r for r in p.runs if r.text.strip()]
    neg = bool(runs) and all(r.bold or (r.bold is None and p.style is not None and p.style.font.bold) for r in runs)
    titulo = bool(re.match(r"(heading|t[ií]tulo)\s*\d", estilo, re.I))
    ind, vin = _sangria_docx(p) + extra_ind, _vineta_docx(p)
    salida = []
    for i, parte in enumerate(texto.split("\n")):  # saltos de línea (Shift+Enter) dentro del párrafo
        parte = _una_linea(parte.replace("\t", " "))
        if parte:
            salida.append({"t": (prefijo + " : " + parte) if prefijo and i == 0 else parte,
                           "x0": ind + (12 if i else 0), "x1": None, "tam": _tam_docx(p), "neg": neg or titulo,
                           "vin": vin and i == 0, "titulo": titulo, "pag": 0})
    return salida


def _leer_docx(contenido: bytes) -> dict:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    doc = Document(io.BytesIO(contenido))
    lineas, tablas = [], []
    for el in doc.element.body.iterchildren():
        if el.tag.endswith("}p"):
            lineas += _lineas_parrafo(Paragraph(el, doc))
        elif el.tag.endswith("}tbl"):
            for fila in Table(el, doc).rows:
                celdas = list(dict.fromkeys(fila.cells))  # sin las celdas combinadas repetidas
                if len(celdas) == 2:  # posible fila del formato ABET (rubro | viñetas)
                    tablas.append((_una_linea(celdas[0].text), [l for p in celdas[1].paragraphs for l in _lineas_parrafo(p)]))
                textos = [c for c in celdas if c.text.strip()]
                if len(textos) >= 2 and len(_una_linea(textos[0].text)) <= 25:  # 'periodo | texto'
                    primero, resto = _una_linea(textos[0].text), [p for c in textos[1:] for p in c.paragraphs if p.text.strip()]
                    for i, p in enumerate(resto):
                        lineas += _lineas_parrafo(p, extra_ind=0 if i == 0 else 36, prefijo=primero if i == 0 else "")
                else:
                    for c in textos:
                        for p in c.paragraphs:
                            lineas += _lineas_parrafo(p)
    return {"lineas": lineas, "margen": None, "tablas": tablas, "encabezados": []}


def leer_archivo_cv(contenido: bytes) -> dict:
    if contenido.startswith(b"%PDF"):
        return _leer_pdf(contenido)
    if contenido.startswith(b"PK"):
        return _leer_docx(contenido)
    raise ValueError("el CV debe ser PDF o Word (.docx); si es un .doc antiguo, guárdalo como .docx")


# =============================================================== 2. secciones
# Título de sección del CV (español o inglés) -> qué es. Se revisan en orden: lo más específico primero.
_SECCIONES = [
    ("personal", ["DATOS PERSONALES", "INFORMACION PERSONAL", "PERSONAL INFORMATION", "PERSONAL DATA",
                  "PERSONAL DETAILS", "DATOS GENERALES", "CONTACTO", "CONTACT"]),
    ("colegiatura", ["COLEGIATURA", "COLEGIO PROFESIONAL", "PROFESSIONAL LICENSE", "PROFESSIONAL REGISTRATION",
                     "LICENCIA PROFESIONAL"]),
    ("organizaciones", ["MIEMBRO DE", "MEMBRESIA", "MEMBERSHIP", "AFFILIATION", "AFILIACION", "ORGANIZACIONES",
                        "ORGANIZATIONS", "ASOCIACIONES", "SOCIEDADES CIENTIFICAS", "PROFESSIONAL SOCIETIES"]),
    ("otrasAcademicas", ["OTRAS ACTIVIDADES ACADEMICAS", "ACTIVIDADES ACADEMICAS", "COMISIONES", "COMMITTEE",
                         "ACADEMIC SERVICE", "UNIVERSITY SERVICE", "ASESORIA DE TESIS", "ASESOR DE TESIS",
                         "THESIS", "TESIS", "JURADO"]),
    ("expAcademica", ["EXPERIENCIA ACADEMICA", "EXPERIENCIA DOCENTE", "EXPERIENCIA EN DOCENCIA", "DOCENCIA",
                      "ACADEMIC EXPERIENCE", "TEACHING EXPERIENCE", "TEACHING", "ACADEMIC APPOINTMENTS",
                      "ACADEMIC POSITIONS", "CARGOS ACADEMICOS"]),
    ("experiencia", ["EXPERIENCIA", "EXPERIENCE", "TRAYECTORIA", "EMPLOYMENT", "WORK HISTORY", "CAREER",
                     "CARGOS", "POSITIONS"]),
    ("formacion", ["FORMACION", "EDUCACION", "EDUCATION", "ESTUDIOS", "GRADOS", "TITULOS", "ACADEMIC BACKGROUND",
                   "DEGREES", "QUALIFICATIONS"]),
    ("idiomas", ["IDIOMA", "LANGUAGE", "LENGUAS"]),
    ("publicaciones", ["PUBLICACION", "PUBLICATION", "PRODUCCION CIENTIFICA", "PRODUCCION INTELECTUAL",
                       "ARTICULOS", "ARTICLES", "PAPERS", "INVESTIGACION", "RESEARCH", "LIBROS", "BOOKS"]),
    ("premios", ["PREMIO", "RECONOCIMIENTO", "DISTINCION", "AWARD", "HONOR"]),
    ("congresos", ["CONGRESO", "CONFERENC", "CURSO", "COURSE", "CAPACITACION", "TRAINING", "SEMINARIO",
                   "SEMINAR", "TALLER", "WORKSHOP", "DIPLOMADO", "CERTIFICA", "PROFESSIONAL DEVELOPMENT",
                   "ACTUALIZACION", "EVENTOS", "PONENCIA"]),
    ("otras", ["OTRAS ACTIVIDADES", "OTHER ACTIVITIES", "ACTIVIDADES", "ACTIVITIES", "VOLUNTARIADO", "VOLUNTEER",
               "SERVICE", "PROYECCION SOCIAL"]),
    ("enlaces", ["ENLACES", "LINKS", "PERFILES", "PROFILES", "REDES"]),
    # títulos conocidos que no tienen fila en el CV ABET (se listan en lo extraído y en los avisos)
    ("otro", ["HABILIDADES", "SKILLS", "CONOCIMIENTOS", "COMPETENCIAS", "REFERENCIAS", "REFERENCES", "PERFIL",
              "PROFILE", "RESUMEN", "SUMMARY", "OBJETIVO", "OBJECTIVE", "INTERESES", "INTERESTS", "HOBBIES",
              "HERRAMIENTAS", "TOOLS", "DECLARACION"]),
]
# Qué fila del CV ABET llena cada tipo de sección (experiencia y formación se reparten en dos filas).
_A_FILA = {"colegiatura": "aColegiatura", "organizaciones": "aOrganizaciones", "otrasAcademicas": "aOtrasAcademicas",
           "expAcademica": "aExpAcademica", "experiencia": "aExpProfesional", "formacion": "aGrados",
           "idiomas": "aIdiomas", "publicaciones": "aPublicaciones", "premios": "aPremios",
           "congresos": "aCongresos", "otras": "aOtras", "enlaces": "aEnlaces"}


def _tipo_seccion(titulo: str) -> str | None:
    clave = " " + _clave(titulo) + " "
    for tipo, claves in _SECCIONES:
        if any(" " + k in clave for k in claves):
            return tipo
    return None


# ¿Es un título de sección? Devuelve el tipo ('formacion'…, 'otro' si no se reconoce) o None.
# Si el CV resalta sus títulos (negrita, letra más grande o MAYÚSCULAS), una línea común no es título
# aunque diga "Docencia" o "Cursos"; en un CV sin formato basta con que sea corta y conocida.
def _es_titulo(l: dict, tam_cuerpo: float, con_formato: bool = True) -> str | None:
    texto = re.sub(r"^(?:[IVX]+|\d+|[A-Z])[.)]\s+", "", l["t"]).strip()  # 'I. FORMACIÓN', '2) Idiomas'
    sin_dos_puntos = texto.rstrip(":").strip()
    palabras = sin_dos_puntos.split()
    if not palabras or len(palabras) > 8 or len(texto) > 70 or ":" in sin_dos_puntos or re.search(r"\d", texto) \
            or "@" in texto or _RE_PERIODO.match(texto):
        return None
    letras = [c for c in sin_dos_puntos if c.isalpha()]
    mayusculas = len(letras) >= 4 and all(c.isupper() for c in letras)
    resaltado = l.get("neg") or l.get("titulo") or (tam_cuerpo and l.get("tam", 0) > tam_cuerpo + .5)
    tipo = _tipo_seccion(sin_dos_puntos)
    if tipo and (mayusculas or resaltado or texto.endswith(":") or not con_formato and len(palabras) <= 4 and not l.get("vin")):
        return tipo
    if mayusculas and resaltado and len(palabras) <= 6 and not l.get("vin"):
        return "otro"
    return None


# Una entrada = {periodo, texto}. Empieza en la línea pegada al margen de la sección (o con su
# periodo, si la sección los usa); las líneas con sangría siguen la misma entrada. Un renglón
# partido (llega al margen derecho) se une con espacio; un renglón nuevo, con salto de línea.
def _entradas(lineas: list[dict], margen: float | None) -> list[dict]:
    if not lineas:
        return []
    base = min(l["x0"] for l in lineas)
    al_margen = lambda l: l["x0"] - base <= 4
    usa_periodos = sum(1 for l in lineas if al_margen(l) and _RE_PERIODO.match(_quitar_vineta(l["t"])[0])) >= 2
    entradas, anterior = [], None
    for l in lineas:
        texto, vin = _quitar_vineta(l["t"])
        m = _RE_PERIODO.match(texto)
        nueva = not entradas or (al_margen(l) and (bool(m) if usa_periodos else True)) or (vin and al_margen(l))
        if nueva:
            resto = m.group("r").strip() if m else texto
            entradas.append({"periodo": _una_linea(m.group("p")) if m else None, "lineas": [resto] if resto else []})
        elif not entradas[-1]["lineas"]:  # el periodo iba solo en su línea
            entradas[-1]["lineas"].append(texto)
        else:
            partido = not vin and anterior and anterior.get("x1") and margen and (
                texto[:1].islower() or anterior["x1"] >= margen - 35 and not anterior["t"].rstrip().endswith("."))
            if partido:
                entradas[-1]["lineas"][-1] += " " + texto
            else:
                entradas[-1]["lineas"].append(texto)
        anterior = l
    return [{"periodo": e["periodo"], "texto": "\n".join(e["lineas"]).strip()} for e in entradas if e["lineas"] or e["periodo"]]


# Filas del formato ABET (rubro | viñetas): cada viñeta es un ítem; las líneas sin viñeta siguen el ítem.
_RUBROS_ABET = [("cNombre", "NOMBRE"), ("aGrados", "GRADOS ACADEMICOS"), ("aTitulos", "TITULO"),
                ("aColegiatura", "COLEGIATURA"), ("aExpAcademica", "EXPERIENCIA ACADEMICA"),
                ("aExpProfesional", "EXPERIENCIA PROFESIONAL"), ("aOrganizaciones", "MIEMBRO DE ORGANIZACIONES"),
                ("aPremios", "PREMIOS"), ("aOtrasAcademicas", "OTRAS ACTIVIDADES ACADEMICAS"),
                ("aPublicaciones", "PUBLICACIONES"), ("aCongresos", "PARTICIPACION COMO ASISTENTE"),
                ("aOtras", "OTRAS ACTIVIDADES"), ("aIdiomas", "IDIOMAS"), ("aEnlaces", "ENLACES")]


def _campo_rubro(rubro: str) -> str | None:
    clave = _clave(rubro)
    return next((c for c, k in _RUBROS_ABET if clave.startswith(k) or (len(clave) > 6 and k.startswith(clave))), None)


def _items_celda(lineas: list[dict], enlaces: bool = False) -> list[str]:
    lineas = [l for l in lineas if not re.fullmatch(r"[o°º]", l["t"])]  # 'º' de 'N°' suelto (va en otra altura)
    for i, l in enumerate(lineas):  # una viñeta sola en su renglón es de la línea de arriba
        if re.fullmatch(rf"[{re.escape(_VINETAS)}]", l["t"]) and i:
            lineas[i - 1] = {**lineas[i - 1], "vin": True}
    lineas = [l for l in lineas if not re.fullmatch(rf"[{re.escape(_VINETAS)}]", l["t"])]
    hay_vinetas = any(l.get("vin") or _quitar_vineta(l["t"])[1] for l in lineas)
    borde = max((l["x1"] for l in lineas if l.get("x1")), default=None)  # borde derecho del texto de la celda
    items, anterior = [], None
    for l in lineas:
        texto, vin = _quitar_vineta(l["t"])
        vin = vin or l.get("vin")
        if not items or vin or not hay_vinetas:
            items.append(texto)
        elif enlaces and _RE_URL.search(items[-1]) and " " not in texto:  # dirección partida en dos renglones
            items[-1] += texto
        elif borde and anterior and anterior.get("x1") and (
                texto[:1].islower() or anterior["x1"] >= borde - 35 and not anterior["t"].rstrip().endswith(".")):
            items[-1] += " " + texto
        else:
            items[-1] += "\n" + texto
        anterior = l
    return [i.strip() for i in items if i.strip()]


def _enlace(texto: str) -> dict:
    # 'ORCID: https://orcid.org/…' -> {etiqueta: 'ORCID', valor: 'https://orcid.org/…'}
    m = re.match(r"^([^:/]{1,40}?)\s*:\s*(.+)$", texto.replace("\n", " "))
    if m and not re.match(r"https?$", m.group(1), re.I):
        return {"etiqueta": m.group(1).strip(), "valor": m.group(2).strip()}
    return {"etiqueta": _etiqueta_enlace(texto), "valor": texto.strip()}


def _etiqueta_enlace(valor: str) -> str:
    v = valor.lower()
    for clave, etiqueta in (("orcid", "ORCID"), ("linkedin", "LinkedIn"), ("renacyt", "RENACYT"),
                            ("ctivitae", "CTI VITAE CONCYTEC"), ("concytec", "CTI VITAE CONCYTEC"),
                            ("scholar.google", "Google Scholar"), ("researchgate", "ResearchGate"),
                            ("scopus", "Scopus"), ("github", "GitHub")):
        if clave in v:
            return etiqueta
    return "Correo" if _RE_CORREO.fullmatch(valor.strip()) else "Web"


# =============================================================== 3. archivo -> dict
def _nombre_persona(texto: str) -> str:
    # 'PÉREZ GÓMEZ, Juan Carlos' -> 'Juan Carlos Pérez Gómez' (como en los CV aprobados)
    texto = re.sub(r"^(?:dr|dra|ing|mg|mag|msc|lic|phd|prof)\.?\s+", "", _una_linea(texto), flags=re.I)
    texto = re.sub(r",\s*(?:engineer|ingenier[oa]|ing\.?|ph\.?d\.?|doctor|dr\.?|m\.?sc\.?|mg\.?|mba)\s*$", "", texto, flags=re.I)
    if texto.count(",") == 1:
        apellidos, nombres = (p.strip() for p in texto.split(","))
        if apellidos and nombres:
            texto = f"{nombres} {apellidos}"
    menores = {"de", "del", "la", "las", "los", "y", "da", "van", "von"}
    return " ".join(p if not p.isupper() else (p.lower() if p.lower() in menores and i else p.capitalize())
                    for i, p in enumerate(texto.split()))


def _parece_nombre(texto: str) -> bool:
    limpio = re.sub(r",\s*\w+\.?$", "", texto)
    palabras = limpio.split()
    return 2 <= len(palabras) <= 6 and not re.search(r"[\d@:/]", texto) and all(p[:1].isalpha() for p in palabras) \
        and not _RE_TITULO_CV.match(limpio)


_CAMPOS_PERSONALES = [("nombre", r"^(?:full\s+)?name|^nombres?(?:\s+y\s+apellidos)?$|^apellidos?\s+y\s+nombres?$|^nombre completo"),
                      ("correo", r"e-?mail|correo"), ("telefono", r"phone|mobile|tel[eé]fono|celular|m[oó]vil|whatsapp"),
                      ("nacimiento", r"birth|nacimiento"), ("nacionalidad", r"nationality|nacionalidad"),
                      ("direccion", r"address|direcci[oó]n|domicilio"),
                      ("enlace", r"orcid|linkedin|web|scholar|researchgate|cti|renacyt|dina|scopus|github")]


def _datos_personales(entradas: list[dict]) -> list[dict]:
    salida = []
    # 'Correo: x@ucsm.edu.pe | Celular: 959…' en una sola línea = dos datos
    partes = [{"texto": p.strip()} for e in entradas for p in re.split(r"\s+[|·•]\s+", e["texto"])]
    for e in partes:
        primera, *resto = e["texto"].split("\n")
        m = re.match(r"^([^:]{1,40}?)\s*:\s*(.*)$", primera)
        etiqueta, valor = (m.group(1).strip(), m.group(2).strip()) if m else ("", primera.strip())
        valor = " / ".join([valor] + resto) if valor else " / ".join(resto)
        clave = next((c for c, rx in _CAMPOS_PERSONALES if re.search(rx, etiqueta, re.I)), None)
        salida.append({"campo": etiqueta, "valor": valor, "clave": clave})
    return salida


# Lee TODO el CV a un diccionario fiel al documento (secciones con sus entradas, tal cual).
def extraer_datos_cv(contenido: bytes) -> dict:
    leido = leer_archivo_cv(contenido)
    lineas, tablas = leido["lineas"], leido["tablas"]
    texto_total = "\n".join(l["t"] for l in lineas)
    datos = {"formato": "libre", "idioma": _idioma(texto_total), "nombre": None, "fecha": None,
             "datosPersonales": [], "secciones": [], "enlaces": []}

    # Ya viene en el formato ABET (tabla rubro | viñetas): fila por fila.
    filas_abet = [(c, l) for r, l in tablas if (c := _campo_rubro(r))]
    if len({c for c, _ in filas_abet}) >= 4:
        datos["formato"] = "abet"
        datos["filas"] = {}
        for campo, celda in filas_abet:
            items = _items_celda(celda, enlaces=campo == "aEnlaces")
            if campo == "cNombre":
                datos["nombre"] = _una_linea(" ".join(items)) or None
            elif campo == "aEnlaces":
                datos["filas"].setdefault(campo, []).extend(_enlace(i) for i in items)
            else:
                datos["filas"].setdefault(campo, []).extend(items)
        return datos

    # Firma al final ('Arequipa, marzo 2026' + nombre): se guarda la fecha y no se lee como sección.
    for i in range(len(lineas) - 1, max(-1, len(lineas) - 6), -1):
        if _RE_FECHA_FIRMA.match(lineas[i]["t"]):
            datos["fecha"] = lineas[i]["t"]
            lineas = lineas[:i]
            break
    tam_cuerpo = Counter(l.get("tam") for l in lineas if l.get("tam")).most_common(1)[0][0] if any(l.get("tam") for l in lineas) else 0
    con_formato = any(l.get("neg") or l.get("titulo") or (tam_cuerpo and (l.get("tam") or 0) > tam_cuerpo + .5) for l in lineas)
    inicio, actual = [], None
    for l in lineas:
        if _RE_TITULO_CV.match(_una_linea(l["t"])):
            continue
        tipo = _es_titulo(l, tam_cuerpo, con_formato)
        if tipo:
            actual = {"titulo": l["t"].rstrip(":").strip(), "tipo": tipo if tipo != "otro" else None, "lineas": []}
            datos["secciones"].append(actual)
        elif actual is None:
            inicio.append(l)  # antes de la primera sección: nombre, contacto…
        else:
            actual["lineas"].append(l)
    for s in datos["secciones"]:
        s["entradas"] = _entradas(s.pop("lineas"), leido["margen"])
    datos["secciones"] = [s for s in datos["secciones"] if s["entradas"]]

    personales = [s for s in datos["secciones"] if s["tipo"] == "personal"]
    entradas_inicio = _entradas(inicio, leido["margen"])
    datos["datosPersonales"] = _datos_personales(entradas_inicio + [e for s in personales for e in s["entradas"]])
    nombre = next((d["valor"] for d in datos["datosPersonales"] if d["clave"] == "nombre" and d["valor"]), None)
    if not nombre:  # el nombre suelto arriba (o en el encabezado de cada página)
        candidatos = [d["valor"] for d in datos["datosPersonales"] if not d["campo"]] + leido["encabezados"]
        nombre = next((c for c in candidatos if _parece_nombre(c)), None)
    datos["nombre"] = _nombre_persona(nombre) if nombre else None
    datos["datosPersonales"] = [d for d in datos["datosPersonales"]
                                if d["campo"] or not (nombre and _clave(d["valor"]) == _clave(nombre))]

    # Enlaces y correos de todo el CV (perfiles ORCID, LinkedIn, CTI Vitae…).
    vistos = set()
    for valor in _RE_URL.findall(texto_total) + [f"https://orcid.org/{o}" for o in _RE_ORCID.findall(texto_total)] \
            + _RE_CORREO.findall(texto_total):
        valor = valor.rstrip(".,;)")
        clave = re.sub(r"^https?://(?:www\.)?", "", valor.lower()).rstrip("/")
        if clave not in vistos and not any(clave in v or v in clave for v in vistos if "orcid" in v):
            vistos.add(clave)
            datos["enlaces"].append({"etiqueta": _etiqueta_enlace(valor), "valor": valor})
    return datos


def _idioma(texto: str) -> str:
    palabras = re.findall(r"[a-záéíóúñ]+", texto.lower())
    en = sum(p in {"the", "and", "of", "in", "for", "university", "present", "engineer", "degree"} for p in palabras)
    es = sum(p in {"de", "la", "y", "en", "del", "universidad", "los", "las", "ingeniero"} for p in palabras)
    return "en" if en > es else "es"


# =============================================================== 4. CV -> CV ABET
_RE_GRADO = re.compile(r"\b(?:doctor|doctora|doctorado|ph\.?\s?d|master|m[aá]ster|maestr[oíia]+|mag[ií]ster|mba|m\.?sc|"
                       r"bachiller|bachelor|licenciad[oa]|licenciatura|ingenier[oa]|engineer|t[ií]tulo|degree|"
                       r"segunda especialidad|second specialization|especializaci[oó]n|specialization|diplomado|"
                       r"t[eé]cnico|technician)", re.I)
_RE_POSGRADO = re.compile(r"\b(?:doctor|doctora|doctorado|ph\.?\s?d|master|m[aá]ster|maestr|mag[ií]ster|mba|m\.?sc|"
                          r"bachiller|bachelor)", re.I)
_RE_TITULO_PROF = re.compile(r"\b(?:ingenier[oa]|engineer|licenciad[oa]|abogad[oa]|contador|economista|m[eé]dico|"
                             r"arquitect[oa]|t[ií]tulo profesional|professional title|segunda especialidad|"
                             r"second specialization)", re.I)
_RE_INSTITUCION = re.compile(r"\b(?:universi|institut|college|school|escuela|facultad|faculty|academ)", re.I)
_RE_DOCENCIA = re.compile(r"\b(?:profesor|profesora|professor|docente|docencia|lecturer|teacher|teaching|catedr[aá]tic|"
                          r"instructor|jefe de pr[aá]cticas?|tutor)", re.I)
_RE_CARGO = re.compile(r"\b(?:director|directora|decano|decana|dean|head|jefe|jefa|coordinador|coordinadora|"
                       r"coordinator|chair|rector|vicerrector|vice-?rector|secretario acad)", re.I)
_RE_UNIDAD = re.compile(r"\b(?:facultad|faculty|escuela|school|departamento|department|instituto|institute|"
                        r"programa|program|carrera)", re.I)
_RE_UNIVERSIDAD = re.compile(r"\b(?:universi|ucsm|unsa|pucp|uni\b)", re.I)


def _con_periodo(texto: str, periodo: str | None) -> str:
    # El periodo va al final de la primera línea, como en los CV aprobados ('…, Lima, Perú, 2021.').
    if not periodo:
        return texto
    primera, _, resto = texto.partition("\n")
    punto = primera.endswith(".")
    primera = primera.rstrip(". ") + ", " + periodo + ("." if punto else "")
    return primera + ("\n" + resto if resto else "")


# Publicación: el año entre paréntesis después del título, como en los CV aprobados
# ('Bibliometric study… (2023). DOI: 10.4081/…'); sin DOI, al final.
def _publicacion(e: dict) -> str:
    texto, periodo = e["texto"], e["periodo"]
    if periodo and (m := re.search(r"\.?\s*\bDOI\b", texto, re.I)) and m.start() > 0:
        return texto[:m.start()].rstrip(". ") + f" ({periodo})." + " " + texto[m.start():].lstrip(". ")
    return _con_periodo(texto, periodo)


# 'National University…\nPhD in Science…' -> 'PhD in Science…, 2010\nNational University…'
def _grado(e: dict) -> str:
    lineas = e["texto"].split("\n")
    i = next((k for k, l in enumerate(lineas) if _RE_GRADO.search(l) and not _RE_INSTITUCION.search(l)), None)
    if i:
        lineas = [lineas[i]] + lineas[:i] + lineas[i + 1:]
    return _con_periodo("\n".join(lineas), e["periodo"])


def _titulo_profesional(e: dict) -> str | None:
    lineas = e["texto"].split("\n")
    linea = next((l for l in lineas if _RE_GRADO.search(l) and not _RE_INSTITUCION.search(l)), lineas[0])
    if _RE_TITULO_PROF.search(linea) and not _RE_POSGRADO.search(linea):
        return _con_periodo(linea.rstrip(". "), e["periodo"])
    return None


# 'Edpyme Raiz S.A.C., Lima – Peru\nExternal IT Consultant' -> 'External IT Consultant, Edpyme Raiz S.A.C.,
# Lima – Peru, 2003' (Cargo, empresa, ciudad, país, años). Si la segunda línea es larga, va tal cual.
def _cargo(e: dict) -> str:
    lineas = e["texto"].split("\n")
    empresa = re.compile(r"\b(?:S\.?A\.?C?\.?|E\.?I\.?R\.?L\.?|Ltda|Inc|GmbH|Corp|Banco|Bank|Caja|Edpyme)\b", re.I)
    if len(lineas) == 2 and len(lineas[1].split()) <= 8 and "," not in lineas[1] \
            and not _RE_INSTITUCION.search(lineas[1]) and not empresa.search(lineas[1]):
        return _con_periodo(lineas[1].rstrip(". ") + ", " + lineas[0], e["periodo"])
    return _con_periodo(e["texto"], e["periodo"])


def es_academica(texto: str) -> bool:
    return bool(_RE_DOCENCIA.search(texto) or (_RE_CARGO.search(texto) and _RE_UNIDAD.search(texto)
                                               and _RE_UNIVERSIDAD.search(texto)))


def _colegiatura_suelta(datos: dict) -> list[str]:
    # 'CIP N° 41983' o 'Colegio de Ingenieros del Perú…' en cualquier parte del CV (si no tiene sección propia).
    salida = []
    textos = [d["valor"] for d in datos["datosPersonales"]] + [e["texto"] for s in datos["secciones"] for e in s["entradas"]]
    for t in textos:
        for linea in t.split("\n"):
            if re.search(r"\bC\.?I\.?P\.?\b\s*(?:N[°º.o]*\s*)?:?\s*\d{3,}|colegio de ingenieros.{0,60}\d{3,}", linea, re.I):
                salida.append(re.sub(r"^(?:colegiatura|registro|cip)\s*:\s*", "", linea, flags=re.I).strip())
    return list(dict.fromkeys(salida))


# Devuelve las filas del CV ABET (claves de PUT /cv) + 'avisos' + 'resumen' + 'filas' (cuáles trajo).
def cv_a_abet(datos: dict) -> dict:
    filas = {campo: [] for campo in LISTAS if campo != "aEnlaces"}
    enlaces = []
    avisos = ["Extraído del CV subido: revisa cada fila antes de firmar. El texto se copió tal cual, "
              "en el idioma del CV."]
    if datos.get("idioma") == "en":
        avisos.append("El CV está en inglés: tradúcelo al español en el Word (el formato ABET de la Escuela va en español).")
    sin_fila, repartida = [], False

    if datos.get("formato") == "abet":
        for campo, items in (datos.get("filas") or {}).items():
            if campo == "aEnlaces":
                enlaces = list(items)
            elif campo in filas:
                filas[campo] = list(items)
        avisos.append("El archivo ya tenía el formato del CV ABET: se copió fila por fila.")
    else:
        for s in datos.get("secciones") or []:
            tipo, entradas = s.get("tipo"), s.get("entradas") or []
            if tipo == "personal":
                continue
            if tipo is None or tipo not in _A_FILA:
                sin_fila.append(s["titulo"])
                continue
            if tipo == "formacion":
                filas["aGrados"] += [_grado(e) for e in entradas]
                filas["aTitulos"] += [t for e in entradas if (t := _titulo_profesional(e))]
            elif tipo == "experiencia":
                for e in entradas:
                    destino = "aExpAcademica" if es_academica(e["texto"]) else "aExpProfesional"
                    filas[destino].append(_cargo(e))
                repartida = True
            elif tipo == "expAcademica":
                filas["aExpAcademica"] += [_cargo(e) for e in entradas]
            elif tipo == "idiomas":
                filas["aIdiomas"] += [re.sub(r"\s*:\s*", ": ", _con_periodo(e["texto"], e["periodo"]), count=1)
                                      .replace("\n", " ") for e in entradas]
            elif tipo == "publicaciones":
                filas["aPublicaciones"] += [_publicacion(e) for e in entradas]
            elif tipo == "enlaces":
                enlaces += [_enlace(_con_periodo(e["texto"], e["periodo"])) for e in entradas]
            else:
                filas[_A_FILA[tipo]] += [_con_periodo(e["texto"], e["periodo"]) for e in entradas]
        if not filas["aColegiatura"]:
            filas["aColegiatura"] = _colegiatura_suelta(datos)
        # enlaces y correo encontrados en cualquier parte del CV (sin repetir los de la sección Enlaces)
        ya = {_clave(e["valor"]) for e in enlaces}
        enlaces += [e for e in datos.get("enlaces") or [] if _clave(e["valor"]) not in ya]
        if repartida:
            avisos.append("El CV trae una sola sección de experiencia: se repartió entre Experiencia Académica "
                          "(profesor, docente, director de facultad/escuela/instituto universitario…) y Experiencia "
                          "Profesional (lo demás). Revisa que cada una esté en su fila.")
        if filas["aGrados"]:
            avisos.append("Grados: cada uno quedó como «grado, año» y debajo la universidad. Los títulos "
                          "profesionales (ingeniero, licenciado, segunda especialidad…) se copiaron también a "
                          "«Título Profesional».")
    if sin_fila:
        avisos.append("Secciones del CV que no tienen fila en el CV ABET (no se pasaron): " + ", ".join(sin_fila) + ".")
    faltan = [RUBROS[c] for c in filas if not filas[c]]
    if faltan:
        avisos.append("El CV no trae: " + ", ".join(faltan) + ". Esas filas quedan como estaban.")
    no_van = [d["campo"] for d in datos.get("datosPersonales") or []
              if d["campo"] and d["clave"] not in ("nombre", "correo", "enlace")]
    if no_van:
        avisos.append("No van en el CV ABET (quedan solo en lo extraído): " + ", ".join(no_van) + ".")

    resumen = []
    if datos.get("nombre"):
        resumen.append(f"Nombre: {datos['nombre']}")
    for campo in filas:
        if filas[campo]:
            resumen.append(f"{RUBROS[campo]}: {len(filas[campo])}")
    if enlaces:
        resumen.append("Enlaces: " + ", ".join(dict.fromkeys(e["etiqueta"] or "—" for e in enlaces)))
    if len(resumen) <= 1:
        avisos.append("No se pudo extraer casi nada de este archivo: ¿es un CV? Si es un PDF escaneado "
                      "(imagen), no tiene texto que leer.")
    return {"cNombre": datos.get("nombre"), **filas, "aEnlaces": enlaces, "avisos": avisos, "resumen": resumen,
            "filas": [c for c in filas if filas[c]] + (["aEnlaces"] if enlaces else []) + (["cNombre"] if datos.get("nombre") else [])}


# Une los enlaces del CV con los que ya tenía el CV ABET: el mismo rubro se llena (pisar=True: se
# reemplaza aunque ya tenga dirección); los nuevos van al final. Nunca se quita ninguno.
def unir_enlaces(actuales: list[dict], nuevos: list[dict], pisar: bool = True) -> list[dict]:
    salida = [dict(e) for e in actuales or []]
    for n in nuevos or []:
        igual = next((e for e in salida if _clave(e.get("etiqueta")) == _clave(n.get("etiqueta")) and n.get("etiqueta")), None)
        if igual is not None:
            if pisar or not igual.get("valor"):
                igual["valor"] = n.get("valor") or igual.get("valor")
        elif not any(_clave(e.get("valor")) == _clave(n.get("valor")) for e in salida):
            salida.append(dict(n))
    return salida


# Extrae todo el CV y lo traduce a las filas del CV ABET (+ 'datosCv' con la extracción).
def parsear_cv(contenido: bytes) -> dict:
    datos = extraer_datos_cv(contenido)
    return {**cv_a_abet(datos), "datosCv": datos}
