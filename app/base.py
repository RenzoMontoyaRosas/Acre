# La "base de datos" del sistema, sin servidor: un Excel para los datos pequeños y
# archivos .txt para los textos grandes. Todo vive en la carpeta base/ del proyecto, así
# que copiar la carpeta = copiar el sistema completo (nada que instalar).
#
#   base/Acreditacion.xlsx   hojas:
#       CURSOS      COD_CUR | DESCRIPCIÓN | CT | CP | SUMILLA (txt) | CL | SEMESTRE | CREDITOS | ...
#       DOCENTES    COD_DOC | NOMBRE | APELLIDOS | NOMBRES | EMAIL | CATEGORIA | TELEFONO
#       2025, 2026… (una hoja por año) FORMATO | SEM. | COD_CUR | COD_DOC | NOMBRE | T/P | PROMPT | DATOS
#   base/txt/        textos grandes, una carpeta por tipo:
#       sumillas/   7107125.txt (columna SUMILLA de CURSOS; viene del sílabo, solo lectura)
#       prompts/    P0001.txt   (columna PROMPT; se edita y guarda desde la pestaña Mejoras)
#       mejoras/    D00001.txt  (DATOS de las filas F4: mejora, causa, resultado, aporte… en JSON)
#       silabos/    D00006.txt  (DATOS de las filas F1: campos del Sílabo ABET + extracción UCSM, JSON)
#       cv/         JPEREZ_2026.txt (CV ABET del docente, uno por año, JSON; ver app/modelo.py)
#       resultados/ D00009.txt  (DATOS de las filas F3: celdas que llenó el docente en el Excel de
#                   Medición de Resultados del Estudiante + correcciones del Word 3.1, JSON)
#       otros/      DATOS de los demás formatos (F5, F6) cuando existan
#   base/archivos/   los formatos y ejemplos oficiales con su nombre original (solo lectura, intactos)
#   base/silabos_ucsm/  los PDF de sílabos UCSM que se suben
#   base/cv_subidos/    los CV que suben los docentes (PDF o Word), uno por docente y año
#
# Un solo proceso escribe (el servidor local): un candado evita que dos pedidos pisen el Excel.
import json
import re
import threading
from contextlib import contextmanager
from pathlib import Path

from fastapi import HTTPException
from openpyxl import Workbook, load_workbook

RAIZ = Path(__file__).resolve().parent.parent
DIR_BASE = RAIZ / "base"
EXCEL = DIR_BASE / "Acreditacion.xlsx"
DIR_TXT = DIR_BASE / "txt"
DIR_ARCHIVOS = DIR_BASE / "archivos"          # formatos oficiales: solo lectura
DIR_UCSM = DIR_BASE / "silabos_ucsm"          # PDF de sílabos UCSM subidos
DIR_CV_SUBIDOS = DIR_BASE / "cv_subidos"      # CV de los docentes subidos (PDF o Word): <COD_DOC>_<AÑO>.pdf

COLUMNAS = {
    "CURSOS": ["COD_CUR", "DESCRIPCIÓN", "CT", "CP", "SUMILLA", "CL", "SEMESTRE", "CREDITOS",
               "CONDICION", "PRERREQUISITOS", "NOM_CORTO", "ALIAS", "PLAN"],
    "DOCENTES": ["COD_DOC", "NOMBRE", "APELLIDOS", "NOMBRES", "EMAIL", "CATEGORIA", "TELEFONO"],
}
COLUMNAS_ANIO = ["FORMATO", "SEM.", "COD_CUR", "COD_DOC", "NOMBRE", "T/P", "PROMPT", "DATOS"]
_TEXTO = {"COD_CUR", "COD_DOC", "SEM.", "SUMILLA", "PROMPT", "DATOS", "ALIAS"}  # códigos: siempre texto

_candado = threading.RLock()


def es_hoja_anio(nombre: str) -> bool:
    return bool(re.fullmatch(r"\d{4}", nombre or ""))


def _valor(col, v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if col in _TEXTO:
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip()
    return v.strip() if isinstance(v, str) else v


def _crear_excel():
    DIR_BASE.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for hoja, cols in COLUMNAS.items():
        wb.create_sheet(hoja).append(cols)
    wb.save(EXCEL)


def _leer_libro():
    if not EXCEL.exists():
        _crear_excel()
    try:
        return load_workbook(EXCEL)
    except PermissionError:
        raise HTTPException(423, f"No se puede abrir {EXCEL.name}: ciérralo en Excel y vuelve a intentar.")


def _filas(ws) -> list[dict]:
    filas = list(ws.iter_rows(values_only=True))
    if not filas:
        return []
    cab = [str(c).strip() if c is not None else "" for c in filas[0]]
    salida = []
    for f in filas[1:]:
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in f):
            continue
        salida.append({c: _valor(c, v) for c, v in zip(cab, f) if c})
    return salida


_leido = (None, {})  # (huella del Excel, hojas): un pedido lee el Excel varias veces y casi nunca cambia


def leer() -> dict[str, list[dict]]:
    """Todas las hojas como {hoja: [fila dict, ...]} (solo lectura). Se abre el Excel solo si cambió."""
    global _leido
    with _candado:
        if not EXCEL.exists():
            _crear_excel()
        st = EXCEL.stat()
        if _leido[0] != (st.st_mtime_ns, st.st_size):
            wb = _leer_libro()
            _leido = ((st.st_mtime_ns, st.st_size), {ws.title: _filas(ws) for ws in wb.worksheets})
        return {h: [dict(f) for f in filas] for h, filas in _leido[1].items()}  # copia: quien la cambie no toca la guardada


class _Tablas(dict):
    """Las hojas cargadas para editar. Solo se reescriben al guardar las que se pidieron con hoja()."""

    def __init__(self, *a):
        super().__init__(*a)
        self.tocadas = set()

    def hoja(self, nombre: str) -> list[dict]:
        self.tocadas.add(nombre)
        return self.setdefault(nombre, [])

    def anios(self) -> list[str]:
        return sorted((h for h in self if es_hoja_anio(h)), reverse=True)


@contextmanager
def editar():
    """with editar() as t: t.hoja('CURSOS').append({...})  -> al salir se guarda el Excel.
    Se conserva la fila de títulos (y su formato) y el ancho de columnas; se reescriben los datos."""
    with _candado:
        wb = _leer_libro()
        t = _Tablas({ws.title: _filas(ws) for ws in wb.worksheets})
        yield t
        for nombre in t.tocadas:
            filas = t[nombre]
            cols = COLUMNAS.get(nombre) or (COLUMNAS_ANIO if es_hoja_anio(nombre) else [])
            ws = wb[nombre] if nombre in wb.sheetnames else wb.create_sheet(nombre)
            cab = [str(c.value).strip() for c in ws[1] if c.value is not None] if ws.max_row >= 1 else []
            for c in cols + [k for f in filas for k in f]:
                if c not in cab:
                    cab.append(c)
                    ws.cell(row=1, column=len(cab), value=c)
            if ws.max_row > 1:
                ws.delete_rows(2, ws.max_row - 1)
            for f in filas:
                ws.append([f.get(c) for c in cab])
        global _leido
        _leido = (None, {})  # aunque la hora del archivo no cambie (disco FAT/USB), lo próximo se vuelve a leer
        try:
            wb.save(EXCEL)
        except PermissionError:
            raise HTTPException(423, f"No se pudo guardar: {EXCEL.name} está abierto en Excel. Ciérralo y vuelve a intentar.")


# ======================================================================= txt
SUMILLAS, PROMPTS, MEJORAS, SILABOS, OTROS = "sumillas", "prompts", "mejoras", "silabos", "otros"
CV = "cv"
RESULTADOS = "resultados"
_CARPETA_FORMATO = {"F1": SILABOS, "F3": RESULTADOS, "F4": MEJORAS}


def carpeta_de_formato(formato: str | None) -> str:
    return _CARPETA_FORMATO.get((formato or "").upper(), OTROS)


def _ruta_txt(nombre: str, carpeta: str) -> Path:
    if not nombre or "/" in nombre or "\\" in nombre or ".." in nombre:
        raise HTTPException(400, f"Nombre de archivo inválido: {nombre!r}")
    ruta = DIR_TXT / carpeta / nombre
    suelto = DIR_TXT / nombre  # versión anterior: todos los txt sueltos en base/txt -> se mueve a su carpeta
    if not ruta.exists() and suelto.exists():
        ruta.parent.mkdir(parents=True, exist_ok=True)
        suelto.replace(ruta)
    return ruta


def leer_txt(nombre: str | None, carpeta: str) -> str:
    if not nombre:
        return ""
    ruta = _ruta_txt(nombre, carpeta)
    if not ruta.exists():
        return ""
    for cod in ("utf-8-sig", "cp1252"):  # Bloc de notas de Windows a veces guarda en ANSI
        try:
            return ruta.read_text(encoding=cod).strip()
        except UnicodeDecodeError:
            continue
    return ruta.read_bytes().decode("utf-8", "replace").strip()


def escribir_txt(nombre: str, texto: str, carpeta: str):
    ruta = _ruta_txt(nombre, carpeta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text((texto or "").strip() + "\n", encoding="utf-8")


def quitar_hojas_obsoletas():
    """La hoja PLANTILLAS ya no se usa: los formatos son los archivos de base/archivos (catálogo fijo)."""
    with _candado:
        if not EXCEL.exists():
            return
        wb = _leer_libro()
        if "PLANTILLAS" in wb.sheetnames:
            del wb["PLANTILLAS"]
            global _leido
            _leido = (None, {})
            try:
                wb.save(EXCEL)
            except PermissionError:
                pass  # Excel abierto: se intentará la próxima vez


def ordenar_txt():
    """Mueve a su carpeta los txt que quedaron sueltos en base/txt (según el Excel y su nombre)."""
    if not DIR_TXT.exists() or not any(DIR_TXT.glob("*.txt")):
        return
    tablas = leer()
    destinos = {c.get("SUMILLA"): SUMILLAS for c in tablas.get("CURSOS", []) if c.get("SUMILLA")}
    for h, filas in tablas.items():
        if es_hoja_anio(h):
            for f in filas:
                if f.get("PROMPT"):
                    destinos[f["PROMPT"]] = PROMPTS
                if f.get("DATOS"):
                    destinos[f["DATOS"]] = carpeta_de_formato(f.get("FORMATO"))
    for suelto in DIR_TXT.glob("*.txt"):
        carpeta = destinos.get(suelto.name) or (PROMPTS if re.fullmatch(r"P\d+\.txt", suelto.name, re.I)
                                                 else SUMILLAS if re.fullmatch(r"\d+\.txt", suelto.name) else OTROS)
        _ruta_txt(suelto.name, carpeta)


def _arreglar_json(texto: str) -> str:
    """Tolera lo típico de un JSON escrito a mano: comas faltantes entre líneas y comas finales."""
    texto = re.sub(r'("|\d|true|false|null|\]|\})(\s*\n\s*)(")', r"\1,\2\3", texto)
    texto = re.sub(r"(\}|\])(\s*\n\s*)(\{)", r"\1,\2\3", texto)
    return re.sub(r",(\s*[\]\}])", r"\1", texto)


def leer_json(nombre: str | None, carpeta: str) -> dict:
    texto = leer_txt(nombre, carpeta)
    if not texto:
        return {}
    try:
        return json.loads(texto)
    except json.JSONDecodeError:
        try:
            return json.loads(_arreglar_json(texto))
        except json.JSONDecodeError as e:
            raise HTTPException(400, f"El archivo {nombre} no tiene un JSON válido ({e}). Corrígelo en base/txt/{carpeta}/.")


def escribir_json(nombre: str, datos: dict, carpeta: str):
    escribir_txt(nombre, json.dumps(datos, ensure_ascii=False, indent=2, default=str), carpeta)


def siguiente_nombre(prefijo: str, tablas: dict, columna: str, digitos: int = 5) -> str:
    """D00006.txt / P0002.txt: el número siguiente al mayor usado (en el Excel o en base/txt/)."""
    usados = [f.get(columna) or "" for h, filas in tablas.items() if es_hoja_anio(h) for f in filas]
    usados += [p.name for p in DIR_TXT.rglob(f"{prefijo}*.txt")] if DIR_TXT.exists() else []
    nums = [int(m.group(1)) for u in usados if (m := re.fullmatch(rf"{prefijo}(\d+)\.txt", u, re.I))]
    return f"{prefijo}{(max(nums) if nums else 0) + 1:0{digitos}d}.txt"


# ======================================================================= archivos binarios
def _nombre_seguro(nombre: str) -> str:
    if not nombre or "/" in nombre or "\\" in nombre or ".." in nombre:
        raise HTTPException(400, f"Nombre de archivo inválido: {nombre!r}")
    return nombre


def leer_archivo(nombre: str) -> bytes | None:
    """Un formato oficial de base/archivos/ (solo lectura: no hay función para escribir ahí)."""
    ruta = DIR_ARCHIVOS / _nombre_seguro(nombre)
    return ruta.read_bytes() if ruta.exists() else None


def leer_pdf_ucsm(nombre: str) -> bytes | None:
    ruta = DIR_UCSM / _nombre_seguro(nombre)
    if not ruta.exists() and (DIR_ARCHIVOS / nombre).exists():  # versión anterior: estaba en archivos/
        return (DIR_ARCHIVOS / nombre).read_bytes()
    return ruta.read_bytes() if ruta.exists() else None


def guardar_pdf_ucsm(nombre: str, contenido: bytes):
    DIR_UCSM.mkdir(parents=True, exist_ok=True)
    (DIR_UCSM / _nombre_seguro(nombre)).write_bytes(contenido)


def leer_cv_subido(nombre: str) -> bytes | None:
    ruta = DIR_CV_SUBIDOS / _nombre_seguro(nombre)
    return ruta.read_bytes() if ruta.exists() else None


# Guarda el CV subido; `reemplaza` = el archivo anterior del mismo docente y año (p.ej. .pdf -> .docx).
def guardar_cv_subido(nombre: str, contenido: bytes, reemplaza: str | None = None):
    DIR_CV_SUBIDOS.mkdir(parents=True, exist_ok=True)
    (DIR_CV_SUBIDOS / _nombre_seguro(nombre)).write_bytes(contenido)
    if reemplaza and reemplaza != nombre and (DIR_CV_SUBIDOS / _nombre_seguro(reemplaza)).exists():
        (DIR_CV_SUBIDOS / reemplaza).unlink()
