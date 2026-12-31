# Medición de Resultados del Estudiante (carpeta 03 · Contributions to Student Outcomes).
#
# El documento es la PLANTILLA OFICIAL en Excel (base/archivos/3. Plantilla Medicion de Resultados del
# Estudiante ABET.xlsx), tal cual: el docente llena sus 4 hojas de datos (Instrumentos de Evaluación,
# Rango de Calificación, Nota de Estudiantes y Acciones de Mejora) y las demás se calculan con las
# mismas fórmulas del Excel (documentos/formulas.py). Lo que escribe el docente se guarda como
# {hoja: {"C8": "texto"}} (solo las celdas que cambió) y se pone encima de la plantilla.
#
#   html_editable(plantilla, entradas)   página con las hojas visibles; las celdas a llenar llevan data-k
#   parche(plantilla, entradas)          lo que cambia al recalcular (texto + colores) para la web
#   generar_xlsx(plantilla, entradas)    la plantilla oficial llena: se escribe en su XML, así conserva
#                                        fórmulas, matrices, imágenes y formatos (y trae los resultados)
import copy
import hashlib
import html
import io
import json
import re
import warnings
import zipfile
from datetime import datetime

from lxml import etree
from openpyxl import load_workbook
from openpyxl.styles import Border, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from documentos import formulas as fx
from documentos import vista_xlsx as vx

INSTRUMENTOS, RANGO, NOTAS, ACCIONES = ("Instrumentos de Evaluación", "Rango de Calificación",
                                         "Nota de Estudiantes", "Acciones de Mejora")
DEPURADO, RESULTADOS, PORCENTUALES = "Depurado de Instrumentos", "Resultados", "Resultados Porcentuales"

# Lo que llena el docente (dentro de estos rangos, solo las celdas SIN fórmula).
EDITABLES = {
    INSTRUMENTOS: ["B8:D96", "AT8:CJ96"],
    RANGO: ["A3:B7"],
    NOTAS: ["C7:D100", "E7:FL100"],   # D (oculta) = grupo del estudiante
    ACCIONES: ["E5:F16"],
}
MARCAS_X = (INSTRUMENTOS, "AV8:CJ96")       # celdas de "X": un clic la pone o la quita
FILAS_ESTUDIANTES = (7, 100)                 # Nota de Estudiantes: un estudiante por fila (C = nombre)
FILAS_INSTRUMENTOS = (8, 96)                 # Instrumentos de Evaluación: una parte de instrumento por fila
NUMERACION = (NOTAS, (7, 2))                 # B7 = ""&SEQUENCE(COUNTA(C7:C100)): N° de cada estudiante
# Lo que queda fijo al bajar / al ir a la derecha: (filas fijas arriba, columna hasta donde queda fija).
# Arriba queda la cabecera SIN la fila alta del texto vertical (con ella lo fijo llenaba media pantalla):
# títulos, códigos de las capacidades y los títulos de las columnas; la fila del texto vertical se va al
# bajar por debajo de lo fijo (vista_xlsx parte las combinadas en el borde). A la izquierda, hasta la
# última columna de las combinadas de la esquina (en ventanas angostas, menos: ajustarFijas en vista_xlsx).
# Tampoco quedan fijas las filas que la plantilla oculta con formato ;;; (los códigos repetidos: Instrumentos 4,
# Nota 3, Depurado 3), que solo dejaban una franja en blanco.
# AHORA (2026-11-07, pedido del docente): nada queda fijo; la hoja editable se desplaza igual que el ejemplo de
# Opciones. Para volver a fijar la cabecera y las primeras columnas, poner:
#   FIJAR = {INSTRUMENTOS: ([2, 3, 6, 7], 47), NOTAS: ([2, 5, 6], 4), DEPURADO: ([2, 5, 6], 6)}
FIJAR = {}
# Hoja oculta "A" de la plantilla oficial: elige las 4 capacidades de MENOR nivel de logro para Acciones de
# Mejora (A!B..E -> Acciones de Mejora A..D, filas 5, 8, 11, 14). Sus fórmulas fallaban: buscaban la capacidad
# por su nivel con VLOOKUP (con empates salía 2 veces la misma), los rangos de C8/C11/C14 se corrían 3 filas
# (P12:P84, P15:P87...) y P59 (el promedio de 5.b, sin código) entraba como una capacidad más (salía #N/A o 0).
# Se cambian, en el cálculo y en el Excel descargado, por fórmulas que entiende cualquier Excel:
#   M9:M81  clave de cada capacidad medida = su nivel + fila/10^9 (desempata por fila; las filas sin código no)
#   K       la k-ésima clave más chica;  E, C, D: nivel, código y descripción de esa fila (VLOOKUP exacto)
#   A, B    el Resultado del Estudiante (como antes); "" si no hay una k-ésima capacidad
HOJA_A = "A"
# Semáforo del nivel de logro (4 + 5) en Resultados Porcentuales y Acciones de Mejora, pedido del docente:
# rojo hasta 75%, amarillo más de 75%, verde más de 85% (la plantilla traía amarillo desde 75% y verde desde
# 80%). Se cambia en la web y en el Excel descargado. Las acciones de mejora son para los rojos y amarillos.
SEMAFORO_AMARILLO, SEMAFORO_VERDE = 0.75, 0.85
HOJAS_SEMAFORO = ("Resultados Porcentuales", "Acciones de Mejora")
# Presentación (pedido del docente, 2026-11-21), en la web y en el Excel descargado:
#  - Instrumentos de Evaluación: sin las 2 columnas angostas y vacías AR y AS (auxiliares de la plantilla: AR cuenta
#    las X con COUNTIF). Se OCULTAN, no se borran: así ninguna fórmula ni rango con nombre se corre.
#  - Depurado de Instrumentos: la plantilla ocultaba su cabecera de verdad (filas 5-6: N°, Instrumento de Evaluación,
#    Parte del Instrumento, Código, Puntaje Máximo) y la tapaba con una IMAGEN de esa cabecera; el borde de la imagen
#    más el de las celdas se veía como doble subrayado. Se muestran las filas 5-6 (mismo estilo que la cabecera de
#    Instrumentos), se quita la imagen y las filas de datos (B:F) llevan bordes delgados como en Instrumentos (la
#    plantilla los traía gruesos a los lados; B conserva el grueso de la izquierda, el borde de la tabla).
COLS_OCULTAS = {INSTRUMENTOS: [44, 45]}       # AR, AS
FILAS_VISIBLES = {DEPURADO: [5, 6]}
BORDES_DELGADOS = (DEPURADO, "B7:F99")
SIN_IMAGEN = (DEPURADO,)                      # hojas cuyo dibujo (la imagen de la cabecera) no va en el Excel


def correcciones() -> dict:
    """{hoja: {(fila, col): fórmula}}: lo que se corrige de la plantilla (en el cálculo y en el Excel)."""
    # Rango de Calificación en PORCENTAJE: la plantilla divide entre 20 fijo (A9 = A3/20). Se divide entre el
    # tope de la escala (B3, "Hasta" del nivel 5): con la escala de 0 a 20 da lo mismo y así también sirve la
    # de 1 a 5 (B3 = 5).
    rango = {(9 + i, 1): f"=A{3 + i}/$B$3" for i in range(5)}
    rango[(9, 2)] = "=B3/$B$3"
    return {HOJA_A: correcciones_hoja_a(), RANGO: rango}


def correcciones_hoja_a() -> dict:
    """{(fila, col): fórmula} de la hoja A corregida."""
    rp = "'Resultados Porcentuales'!"
    salida = {(r, 13): f'=IF(AND(ISNUMBER({rp}P{r}),{rp}B{r}<>""),{rp}P{r}+{r}/1000000000,"")' for r in range(9, 82)}
    for k, f in enumerate((5, 8, 11, 14), start=1):
        salida[(f, 11)] = f'=IFERROR(SMALL($M$9:$M$81,{k}),"")'
        salida[(f, 5)] = f'=IF(K{f}="","",VLOOKUP(K{f},CHOOSE({{1,2}},$M$9:$M$81,{rp}$P$9:$P$81),2,FALSE))'
        salida[(f, 3)] = f'=IF(K{f}="","",VLOOKUP(K{f},CHOOSE({{1,2,2}},$M$9:$M$81,{rp}$A$9:$N$81),2,FALSE))'
        salida[(f, 4)] = f'=IF(K{f}="","",VLOOKUP(K{f},CHOOSE({{1,2,2}},$M$9:$M$81,{rp}$A$9:$N$81),3,FALSE))'
        salida[(f, 2)] = f'=IFERROR(VLOOKUP(A{f},$I$5:$J$13,2,FALSE),"")'
    return salida


NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS = {"m": NS}


def _delgado(lado: Side, conservar: bool = False) -> Side:
    """El borde grueso (medium) de un lado como delgado (thin), con su color; conservar=True lo deja como está."""
    if conservar or lado is None or lado.style != "medium":
        return lado
    return Side(style="thin", color=lado.color)


def _celdas_de(rango):
    f0, c0, f1, c1 = fx._limites(rango)
    return f0, c0, f1, c1


def _dentro(f, c, rango):
    f0, c0, f1, c1 = _celdas_de(rango)
    return f0 <= f <= f1 and c0 <= c <= c1


def coord(f, c) -> str:
    return f"{get_column_letter(c)}{f}"


def _pos(clave: str):
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", clave)
    return int(m.group(2)), column_index_from_string(m.group(1))


# =============================================================== la plantilla (leída una vez)
class Plantilla:
    """Plantilla oficial: libro con estilos (openpyxl) + libro para calcular (formulas.Libro)."""
    _memo = {}

    def __init__(self, contenido: bytes):
        self.contenido = contenido
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            self.wb = load_workbook(io.BytesIO(contenido))
        self.libro = vx.libro_calculo(contenido)
        self.estilos = vx._Css()
        self.visibles = [ws.title for ws in self.wb.worksheets if ws.sheet_state == "visible"]
        # La plantilla trae bordes solo para los primeros estudiantes: los que siguen toman el formato de
        # la última fila con formato (como al extender la tabla en Excel; así lo hace el ejemplo aprobado).
        ws = self.wb[NOTAS]
        self.ultima_con_formato = max((f for f in range(FILAS_ESTUDIANTES[0], FILAS_ESTUDIANTES[1] + 1)
                                       if ws.cell(f, 3).border.bottom.style), default=FILAS_ESTUDIANTES[1])
        self._corregir()
        self._semaforo()
        self._presentacion()
        # en la web, la fila 3 de Nota de Estudiantes muestra el código de cada capacidad (la plantilla lo oculta
        # con el formato ;;;), como la fila 2 de "actualizado"; el Excel descargado queda como la plantilla
        for c in range(5, ws.max_column + 1):
            if ws.cell(3, c).number_format == ";;;":
                ws.cell(3, c).number_format = "General"

    def _corregir(self):
        """Las fórmulas corregidas de la plantilla (ver correcciones(): hoja A y Rango en porcentaje)."""
        for hoja, formulas in correcciones().items():
            if hoja not in self.libro.formulas:
                continue
            for (f, c), texto in formulas.items():
                self.libro.formulas[hoja][(f, c)] = fx._Lector(fx.relativizar(texto[1:], f, c)).leer()

    def _semaforo(self):
        """Umbrales del semáforo (ver SEMAFORO_VERDE) en las reglas de íconos de 3 niveles."""
        for hoja in HOJAS_SEMAFORO:
            if hoja not in self.wb.sheetnames:
                continue
            for reglas in self.wb[hoja].conditional_formatting._cf_rules.values():
                for regla in reglas:
                    conjunto = regla.iconSet if regla.type == "iconSet" else None
                    if conjunto is not None and len(conjunto.cfvo or []) == 3:
                        for x, umbral in zip(conjunto.cfvo[1:], (SEMAFORO_AMARILLO, SEMAFORO_VERDE)):
                            x.type, x.val, x.gte = "num", umbral, False

    def _presentacion(self):
        """En la web, lo mismo que el Excel descargado (ver COLS_OCULTAS, FILAS_VISIBLES, BORDES_DELGADOS)."""
        for hoja, cols in COLS_OCULTAS.items():
            for c in cols:
                self.wb[hoja].column_dimensions[get_column_letter(c)].hidden = True
        for hoja, filas in FILAS_VISIBLES.items():
            for f in filas:
                self.wb[hoja].row_dimensions[f].hidden = False
        hoja, rango = BORDES_DELGADOS
        f0, c0, f1, c1 = fx._limites(rango)
        ws = self.wb[hoja]
        for f in range(f0, f1 + 1):
            for c in range(c0, c1 + 1):
                b = ws.cell(f, c).border
                ws.cell(f, c).border = Border(left=_delgado(b.left, c == c0), right=_delgado(b.right), top=b.top,
                                              bottom=b.bottom, diagonal=b.diagonal)

    def grupos_instrumentos(self) -> list[list[int]]:
        """Filas de Instrumentos de Evaluación (8-96) agrupadas como en la plantilla: cada grupo es una
        combinada de la columna C (un instrumento con sus partes)."""
        if not hasattr(self, "_grupos"):
            ws, (f0, f1) = self.wb[INSTRUMENTOS], FILAS_INSTRUMENTOS
            ancla = {f: m.min_row for m in ws.merged_cells.ranges
                     if m.min_col <= 3 <= m.max_col and m.min_row >= f0 and m.max_row <= f1
                     for f in range(m.min_row, m.max_row + 1)}
            self._grupos = []
            for f in range(f0, f1 + 1):
                if f == f0 or ancla.get(f, f) != ancla.get(f - 1, f - 1):
                    self._grupos.append([])
                self._grupos[-1].append(f)
        return self._grupos

    def fila_modelo(self, hoja, f) -> int:
        """Fila de la que sale el formato de la fila f (en Nota de Estudiantes, la última con formato)."""
        return min(f, self.ultima_con_formato) if hoja == NOTAS and f >= FILAS_ESTUDIANTES[0] else f

    @classmethod
    def de(cls, contenido: bytes) -> "Plantilla":
        clave = hashlib.sha256(contenido).hexdigest()
        if clave not in cls._memo:
            cls._memo.clear()
            cls._memo[clave] = cls(contenido)
        return cls._memo[clave]

    def es_editable(self, hoja, f, c) -> bool:
        return (any(_dentro(f, c, r) for r in EDITABLES.get(hoja, ()))
                and (f, c) not in self.libro.formulas[hoja] and (f, c) not in self.libro.zonas[hoja])

    def formato(self, hoja, f, c) -> str:
        return self.wb[hoja].cell(f, c).number_format


# =============================================================== datos del docente
def entradas_iniciales(p: Plantilla) -> dict:
    """Un curso nuevo: la plantilla tal cual (catálogo de instrumentos, rangos), pero sin los
    estudiantes de muestra que trae."""
    vacias = {}
    for (f, c) in p.libro.constantes[NOTAS]:
        if FILAS_ESTUDIANTES[0] <= f <= FILAS_ESTUDIANTES[1] and c in (3, 4) or (
                FILAS_ESTUDIANTES[0] <= f <= FILAS_ESTUDIANTES[1] and c >= 5 and p.es_editable(NOTAS, f, c)):
            vacias[coord(f, c)] = ""
    return {NOTAS: vacias}


def limpiar_entradas(p: Plantilla, entradas: dict) -> dict:
    """Solo celdas que el docente puede llenar; textos tal cual los escribió ("" = vacía)."""
    salida = {}
    for hoja, celdas in (entradas or {}).items():
        if hoja not in EDITABLES or not isinstance(celdas, dict):
            continue
        buenas = {}
        for clave, valor in celdas.items():
            try:
                f, c = _pos(str(clave).upper())
            except Exception:
                continue
            if p.es_editable(hoja, f, c):
                buenas[coord(f, c)] = "" if valor is None else str(valor)[:2000]
        if buenas:
            salida[hoja] = buenas
    return salida


_RE_NUM = re.compile(r"[-+]?(\d+([.,]\d*)?|[.,]\d+)")
_RE_FECHA = re.compile(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})")


def convertir(texto: str, formato: str):
    """Lo que escribió el docente -> valor de Excel: número ("13,5" = 13.5), fecha (si la celda es
    de fecha), porcentaje ("80%") o texto. "" = celda vacía."""
    t = (texto or "").strip()
    if t == "":
        return None
    if _RE_NUM.fullmatch(t):
        n = float(t.replace(",", "."))
        return int(n) if n.is_integer() and not re.search(r"[.,]", t) else n
    if t.endswith("%") and _RE_NUM.fullmatch(t[:-1].strip()):
        return float(t[:-1].strip().replace(",", ".")) / 100
    m = _RE_FECHA.fullmatch(t)
    if m and vx._es_fecha(formato):
        d, mes, a = (int(x) for x in m.groups())
        try:
            return datetime(a + 2000 if a < 100 else a, mes, d)
        except ValueError:
            return t
    return texto


def _valores(p: Plantilla, entradas: dict) -> dict:
    return {hoja: {_pos(k): convertir(v, p.formato(hoja, *_pos(k))) for k, v in celdas.items()}
            for hoja, celdas in entradas.items()}


def n_estudiantes(p: Plantilla, valores: dict) -> int:
    propias = valores.get(NOTAS, {})
    n = 0
    for f in range(FILAS_ESTUDIANTES[0], FILAS_ESTUDIANTES[1] + 1):
        v = propias[(f, 3)] if (f, 3) in propias else p.libro.constantes[NOTAS].get((f, 3))
        if v not in (None, ""):
            n = f - FILAS_ESTUDIANTES[0] + 1
    return n


def calcular(p: Plantilla, entradas: dict):
    """El cálculo de todo el libro con los datos del docente. La numeración de estudiantes (N°)
    se extiende a todos los que haya (la plantilla la trae hasta el 24)."""
    valores = _valores(p, entradas)
    n = n_estudiantes(p, valores)
    hoja, pos = NUMERACION
    return p.libro.calcular(valores, {(hoja, pos): (max(n, 1), 1)}), n


# =============================================================== qué se ve de cada hoja
def _vista(p: Plantilla, calc, hoja: str, n: int):
    """Filas y columnas que se muestran de la hoja (las ocultas nunca)."""
    ws = p.wb[hoja]
    ancho_px, cols_ocultas, alto_px, filas_ocultas = vx.dimensiones(ws)
    valor = lambda f, c: calc.valor(hoja, f, c)
    if hoja == INSTRUMENTOS:
        # solo las filas que tienen algo (sin los espacios vacíos de cada instrumento); un curso que todavía
        # no tiene nada muestra el catálogo de la plantilla entero
        cols = [c for c in range(1, column_index_from_string("CJ") + 1) if c not in cols_ocultas]
        filas = [f for f in range(1, FILAS_INSTRUMENTOS[1] + 1) if f not in filas_ocultas]
        usadas = filas_usadas_instrumentos(p, valor)
        if usadas:
            filas = [f for f in filas if f < FILAS_INSTRUMENTOS[0] or f in usadas]
    elif hoja == NOTAS:
        # los estudiantes que hay y una fila vacía para agregar otro (5 si todavía no hay ninguno)
        ultima = min(FILAS_ESTUDIANTES[1], FILAS_ESTUDIANTES[0] - 1 + (n + 1 if n else 5))
        # sin las filas 5 y 6 (código del instrumento y Nota Máx.): como "actualizado", debajo de cada capacidad
        # van directo las notas (las fórmulas las siguen usando; el Excel descargado las conserva)
        filas = [f for f in range(1, ultima + 1) if f not in filas_ocultas and f not in (5, 6)]
        # como "actualizado" (random.py): TODAS las capacidades, una columna cada una (la 1ra de sus 4, donde va
        # su primer instrumento), aunque no tengan nada marcado; y si una tiene más instrumentos, también esos
        fl = column_index_from_string("FL")
        con_codigo = {c for c in range(5, fl + 1) if valor(5, c) not in (None, "")}
        cols = [c for c in range(1, 5) if c not in cols_ocultas] + sorted(set(range(5, fl + 1, 4)) | con_codigo)
    else:
        ult_f, ult_c = vx.area_con_datos(ws, valor, filas_ocultas, cols_ocultas, vx.formatear)
        if hoja == DEPURADO:  # solo los instrumentos que miden algo (el resto de la hoja son ceros ocultos)
            ult_f = max([f for f in range(7, ult_f + 1) if any(valor(f, c) not in (None, "") for c in range(2, 7))],
                        default=7)
        filas = [f for f in range(1, ult_f + 1) if f not in filas_ocultas]
        if hoja == ACCIONES:  # como el ejemplo aprobado: solo las capacidades que llevan acciones de mejora
            ocultas = filas_sin_acciones(valor)
            filas = [f for f in filas if f not in ocultas]
        cols = [c for c in range(1, ult_c + 1) if c not in cols_ocultas]
    return filas, cols


def filas_usadas_instrumentos(p: Plantilla, valor) -> set:
    """Filas de Instrumentos de Evaluación (8-96) que tienen algo: instrumento, parte, código, puntaje o X."""
    datos = [3, 4, 46, 47] + list(range(column_index_from_string("AV"), column_index_from_string("CJ") + 1))
    return {f for f in range(FILAS_INSTRUMENTOS[0], FILAS_INSTRUMENTOS[1] + 1)
            if any(valor(f, c) not in (None, "") for c in datos)}


def filas_sin_acciones(valor) -> set:
    """Acciones de Mejora: filas de los grupos (5-7, 8-10, 11-13, 14-16) que no llevan acciones: capacidad en
    verde (más de SEMAFORO_VERDE) o sin capacidad, y sin nada escrito. Como en el ejemplo aprobado 3.2, solo se
    ven las capacidades con acciones de mejora (las rojas y amarillas)."""
    ocultas = set()
    for f0 in range(5, 17, 3):
        nivel = valor(f0, 4)
        necesita = isinstance(nivel, (int, float)) and not isinstance(nivel, bool) and nivel <= SEMAFORO_VERDE
        escrito = any(valor(f, c) not in (None, "") for f in range(f0, f0 + 3) for c in (5, 6))
        if not necesita and not escrito:
            ocultas.update(range(f0, f0 + 3))
    return ocultas


def _valor_notas(calc, f, c):
    """Lo que se ve en Nota de Estudiantes. La plantilla solo trae el código de las capacidades hasta la 2.7
    (fila 3); en la web va el de todas, sacado de Instrumentos de Evaluación (fila 4, AV en adelante)."""
    v = calc.valor(NOTAS, f, c)
    if f == 3 and v in (None, "") and c >= 5 and (c - 5) % 4 == 0:
        v = calc.valor(INSTRUMENTOS, 4, column_index_from_string("AV") + (c - 5) // 4)
    return v


def _anchos_notas(p: Plantilla, cols) -> dict:
    """Nota de Estudiantes: de cada capacidad se ven solo sus instrumentos; esas columnas se reparten al menos
    la mitad del ancho de las 4, así la descripción de la capacidad (combinada encima) sigue entrando."""
    ancho_px = vx.dimensiones(p.wb[NOTAS])[0]
    visibles, anchos = set(cols), {}
    for g in range(5, column_index_from_string("FL") + 1, 4):
        vis = [g + k for k in range(4) if g + k in visibles]
        total = sum(ancho_px(g + k) for k in range(4))
        if vis and sum(ancho_px(c) for c in vis) < total / 2:
            anchos.update({c: round(total / 2 / len(vis)) for c in vis})
    return anchos


def _estructura(vistas: dict) -> str:
    return hashlib.md5(json.dumps({h: v for h, v in vistas.items()}, sort_keys=True).encode()).hexdigest()


def _cambia(p: Plantilla, calc, hoja, f, c) -> bool:
    return calc.es_formula(hoja, f, c)


def html_editable(p: Plantilla, entradas: dict, hoja_inicial: int = 0) -> bytes:
    calc, n = fx.con_pila_amplia(calcular, p, entradas)
    return fx.con_pila_amplia(_html, p, calc, n, hoja_inicial)


def _html(p: Plantilla, calc, n: int, hoja_inicial: int) -> bytes:
    cuerpos, vistas = [], {}
    hojas = [p.wb[h] for h in p.visibles]
    for i, ws in enumerate(hojas):
        hoja = ws.title
        filas, cols = _vista(p, calc, hoja, n)
        vistas[hoja] = [filas, cols]
        cf = vx.FormatoCondicional(ws, calc, hoja)
        fijar_f, fijar_c = FIJAR.get(hoja, ([], 0))
        tabla = vx.tabla_hoja(
            ws, (lambda f, c: _valor_notas(calc, f, c)) if hoja == NOTAS else (lambda f, c, h=hoja: calc.valor(h, f, c)),
            filas=filas, cols=cols,
            editable=lambda f, c, h=hoja: p.es_editable(h, f, c),
            marcar=lambda f, c, h=hoja: _cambia(p, calc, h, f, c) or bool(cf.reglas),
            cf=cf, fijar_filas=fijar_f, fijar_cols=fijar_c, estilos=p.estilos,
            fila_estilo=lambda f, h=hoja: p.fila_modelo(h, f), anchos=_anchos_notas(p, cols) if hoja == NOTAS else None)
        x = f' data-x="{MARCAS_X[1]}"' if hoja == MARCAS_X[0] else ""
        cuerpos.append(f'<div class="hoja" id="h{i}" data-hoja="{html.escape(hoja)}" data-filas="{",".join(map(str, filas))}"'
                       f' data-cols="{",".join(map(str, cols))}"{x}>{tabla}</div>')
    meta = json.dumps({"hojas": p.visibles, "estructura": _estructura(vistas), "estudiantes": n})
    extra_js = f"window.resultados = {meta};"
    return vx.pagina(hojas, "".join(cuerpos), extra_css=CSS_EDITABLE, extra_js=extra_js,
                     inicial=min(max(hoja_inicial, 0), len(hojas) - 1)).encode("utf-8")


CSS_EDITABLE = """
  table.xl td.entrada { cursor:text; }
  table.xl td.entrada:hover { box-shadow: inset 0 0 0 9999px rgba(255,214,102,.28); }
  table.xl td.entrada:focus { outline:2px solid #7a1f2b; outline-offset:-2px; box-shadow: inset 0 0 0 9999px #fffbea; }
  table.xl td.entrada.vacia-ed:not(:focus):empty { box-shadow: inset 0 0 0 9999px rgba(255,214,102,.13); }
  .hoja[data-x] td.marca-x { cursor:pointer; text-align:center; }
"""


def parche(p: Plantilla, entradas: dict) -> dict:
    """Texto y colores (formato condicional) de las celdas que dependen de fórmulas, para actualizar la
    web sin volver a armar la página; "estructura" cambia si hay que volver a armarla."""
    def correr():
        calc, n = calcular(p, entradas)
        vistas, celdas = {}, {}
        for hoja in p.visibles:
            ws = p.wb[hoja]
            filas, cols = _vista(p, calc, hoja, n)
            vistas[hoja] = [filas, cols]
            cf = vx.FormatoCondicional(ws, calc, hoja)
            salida = {}
            for f in filas:
                for c in cols:
                    if not (calc.es_formula(hoja, f, c) or cf.reglas):
                        continue
                    v = calc.valor(hoja, f, c)
                    css = cf.css(f, c, v) if (cf.reglas or cf.iconos) else {}
                    salida[f"{f},{c}"] = [vx.formatear(v, ws.cell(p.fila_modelo(hoja, f), c).number_format), css.get("color", ""),
                                          css.get("background", ""), css.get("font-weight", ""), css.get("_icono", "")]
            celdas[hoja] = salida
        return {"estructura": _estructura(vistas), "celdas": celdas, "estudiantes": n}
    return fx.con_pila_amplia(correr)


# =============================================================== el .xlsx lleno (en su XML)
def generar_xlsx(p: Plantilla, entradas: dict, pura: bool = False) -> bytes:
    """La plantilla oficial con lo del docente escrito en sus celdas y los resultados ya calculados
    (Excel igual recalcula al abrir). Se edita el XML: nada de la plantilla se pierde.
    pura=True (pedido del docente, 2026-11-20): la plantilla tal cual, solo con los datos: con el semáforo de la
    plantilla y sin ocultar filas vacías. Las fórmulas corregidas (Rango en porcentaje y hoja oculta A) SÍ van
    (2026-11-21, el docente eligió "Rango 1–5 + fórmulas internas"): con A9 = A3/20 de la plantilla, un Rango de
    1 a 5 deja Resultados en 0 cuando Excel recalcula al abrir. No se ven: el Rango sigue mostrando sus %."""
    calc, n = fx.con_pila_amplia(calcular, p, entradas)
    valores = _valores(p, entradas)
    entrada = zipfile.ZipFile(io.BytesIO(p.contenido))
    rutas = _rutas_hojas(entrada)
    estilos, delgados = _estilos_delgados(entrada, rutas)
    sin_imagen = _dibujos_a_quitar(entrada, rutas)   # {ruta de las relaciones de la hoja: rId del dibujo}
    salida = io.BytesIO()
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as z:
        for item in entrada.infolist():
            datos = entrada.read(item.filename)
            hoja = rutas.get(item.filename)
            if hoja is not None:
                datos = fx.con_pila_amplia(_escribir_hoja, datos, p, calc, hoja, valores.get(hoja, {}), n, pura)
                datos = _presentacion_hoja(datos, hoja, delgados, sin_imagen.get(_rels_de(item.filename)))
            elif item.filename == "xl/workbook.xml":
                datos = _recalcular_al_abrir(datos)
            elif item.filename == "xl/styles.xml":
                datos = estilos
            elif item.filename in sin_imagen:
                datos = _sin_relacion(datos, sin_imagen[item.filename])
            elif re.fullmatch(r"xl/drawings/drawing\d+\.xml", item.filename):
                datos = _sin_cuadro_capacidad(datos)
            elif item.filename == "xl/calcChain.xml":
                continue  # Excel lo vuelve a armar
            z.writestr(item, datos)
    return _sin_calc_chain(salida.getvalue())


def _rutas_hojas(z) -> dict:
    libro = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    destino = {r.get("Id"): r.get("Target") for r in rels}
    salida = {}
    for hoja in libro.iter(f"{{{NS}}}sheet"):
        rid = hoja.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        ruta = destino[rid].lstrip("/")
        salida[ruta if ruta.startswith("xl/") else "xl/" + ruta] = hoja.get("name")
    return salida


def _recalcular_al_abrir(datos: bytes) -> bytes:
    raiz = etree.fromstring(datos)
    calc = raiz.find("m:calcPr", _NS)
    if calc is None:
        calc = etree.SubElement(raiz, f"{{{NS}}}calcPr")
    calc.set("fullCalcOnLoad", "1")
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"


def _sin_cuadro_capacidad(datos: bytes) -> bytes:
    """Quita el cuadro rojo de la plantilla ("Rectángulo 1": la descripción de la capacidad elegida con los botones
    de opción, enlazada a una celda) de Instrumentos de Evaluación, Nota de Estudiantes e I F. Pedido del docente
    (2026-11-21): no debe estar. Los botones de opción y lo demás del dibujo quedan igual."""
    raiz = etree.fromstring(datos)
    quitar = [ancla for ancla in raiz.iter(f"{{{XDR}}}twoCellAnchor", f"{{{XDR}}}oneCellAnchor", f"{{{XDR}}}absoluteAnchor")
              if any(sp.get("textlink") for sp in ancla.findall(f"{{{XDR}}}sp"))]
    if not quitar:
        return datos
    for ancla in quitar:
        # se quita el elemento de primer nivel que lo contiene (si va dentro de mc:AlternateContent, el bloque entero)
        while ancla.getparent() is not raiz:
            ancla = ancla.getparent()
        if ancla.getparent() is not None:
            raiz.remove(ancla)
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _rels_de(ruta_hoja: str) -> str:
    """xl/worksheets/sheet2.xml -> xl/worksheets/_rels/sheet2.xml.rels"""
    carpeta, nombre = ruta_hoja.rsplit("/", 1)
    return f"{carpeta}/_rels/{nombre}.rels"


def _dibujos_a_quitar(z, rutas) -> dict:
    """{relaciones de la hoja: rId de su dibujo} de las hojas de SIN_IMAGEN (la imagen de la cabecera de Depurado)."""
    salida = {}
    for ruta, hoja in rutas.items():
        if hoja in SIN_IMAGEN and _rels_de(ruta) in z.namelist():
            for r in etree.fromstring(z.read(_rels_de(ruta))):
                if r.get("Type", "").endswith("/drawing"):
                    salida[_rels_de(ruta)] = r.get("Id")
    return salida


def _sin_relacion(datos: bytes, rid: str) -> bytes:
    raiz = etree.fromstring(datos)
    for r in list(raiz):
        if r.get("Id") == rid:
            raiz.remove(r)
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def _estilos_delgados(z, rutas) -> tuple[bytes, dict]:
    """styles.xml con los estilos de BORDES_DELGADOS: copias de los de la plantilla con los bordes gruesos (medium) de
    los lados como delgados (la 1ra columna conserva el de la izquierda). Devuelve (styles.xml, {(s, 1ra col): s nuevo})."""
    original = z.read("xl/styles.xml")
    hoja, rango = BORDES_DELGADOS
    ruta = next((r for r, h in rutas.items() if h == hoja), None)
    if ruta is None:
        return original, {}
    f0, c0, f1, c1 = fx._limites(rango)
    usados = set()
    for x in etree.fromstring(z.read(ruta)).iter(f"{{{NS}}}c"):
        f, c = _pos(x.get("r"))
        if f0 <= f <= f1 and c0 <= c <= c1 and x.get("s"):
            usados.add((x.get("s"), c == c0))
    st = etree.fromstring(original)
    bordes, xfs = st.find("m:borders", _NS), st.find("m:cellXfs", _NS)
    nuevos_bordes, mapa = {}, {}
    for s, primera in sorted(usados):
        xf = xfs[int(s)]
        clave = (xf.get("borderId", "0"), primera)
        if clave not in nuevos_bordes:
            borde = copy.deepcopy(bordes[int(clave[0])])
            for lado in ("left", "right"):
                e = borde.find(f"m:{lado}", _NS)
                if e is not None and e.get("style") == "medium" and not (lado == "left" and primera):
                    e.set("style", "thin")
            bordes.append(borde)
            nuevos_bordes[clave] = len(bordes) - 1
        nuevo = copy.deepcopy(xf)
        nuevo.set("borderId", str(nuevos_bordes[clave]))
        nuevo.set("applyBorder", "1")
        xfs.append(nuevo)
        mapa[(s, primera)] = str(len(xfs) - 1)
    bordes.set("count", str(len(bordes)))
    xfs.set("count", str(len(xfs)))
    return etree.tostring(st, xml_declaration=True, encoding="UTF-8", standalone=True), mapa


def _presentacion_hoja(datos: bytes, hoja: str, delgados: dict, rid_dibujo: str | None) -> bytes:
    """Columnas ocultas, filas que se muestran, bordes delgados y sin la imagen (ver COLS_OCULTAS...)."""
    if hoja not in COLS_OCULTAS and hoja not in FILAS_VISIBLES and hoja != BORDES_DELGADOS[0] and not rid_dibujo:
        return datos
    raiz = etree.fromstring(datos)
    for c in COLS_OCULTAS.get(hoja, ()):
        _ocultar_columna(raiz, c)
    for fila in raiz.find("m:sheetData", _NS).findall("m:row", _NS):
        if int(fila.get("r")) in FILAS_VISIBLES.get(hoja, ()) and "hidden" in fila.attrib:
            del fila.attrib["hidden"]
    if hoja == BORDES_DELGADOS[0] and delgados:
        f0, c0, f1, c1 = fx._limites(BORDES_DELGADOS[1])
        for x in raiz.iter(f"{{{NS}}}c"):
            f, c = _pos(x.get("r"))
            nuevo = delgados.get((x.get("s"), c == c0)) if f0 <= f <= f1 and c0 <= c <= c1 else None
            if nuevo:
                x.set("s", nuevo)
    if rid_dibujo:
        for d in raiz.findall("m:drawing", _NS):
            if d.get(f"{{{REL}}}id") == rid_dibujo:
                raiz.remove(d)
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def _ocultar_columna(raiz, c: int):
    """Oculta la columna c en <cols> (si está dentro de un <col min..max>, lo parte)."""
    cols = raiz.find("m:cols", _NS)
    if cols is None:
        return
    for col in cols.findall("m:col", _NS):
        a, b = int(col.get("min")), int(col.get("max"))
        if not a <= c <= b:
            continue
        for x, y in ((a, c - 1), (c, c), (c + 1, b)):
            if x > y:
                continue
            nueva = copy.deepcopy(col)
            nueva.set("min", str(x))
            nueva.set("max", str(y))
            if x == c:
                nueva.set("hidden", "1")
            col.addprevious(nueva)
        cols.remove(col)
        return


def _sin_calc_chain(contenido: bytes) -> bytes:
    """Quita calcChain.xml de [Content_Types] y de las relaciones del libro (ya no va en el zip)."""
    entrada = zipfile.ZipFile(io.BytesIO(contenido))
    salida = io.BytesIO()
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as z:
        for item in entrada.infolist():
            datos = entrada.read(item.filename)
            if item.filename == "[Content_Types].xml":
                datos = re.sub(rb'<Override[^>]*calcChain\.xml"[^>]*/>', b"", datos)
            elif item.filename == "xl/_rels/workbook.xml.rels":
                datos = re.sub(rb'<Relationship[^>]*calcChain\.xml"[^>]*/>', b"", datos)
            z.writestr(item, datos)
    return salida.getvalue()


def _escribir_hoja(datos: bytes, p: Plantilla, calc, hoja: str, propias: dict, n: int, pura: bool = False) -> bytes:
    raiz = etree.fromstring(datos)
    sheet_data = raiz.find("m:sheetData", _NS)
    filas = {int(fila.get("r")): fila for fila in sheet_data.findall("m:row", _NS)}
    celdas = {}
    for fila in filas.values():
        for c in fila.findall("m:c", _NS):
            celdas[c.get("r")] = c

    def celda(f, c, crear=True):
        ref = coord(f, c)
        if ref in celdas or not crear:
            return celdas.get(ref)
        fila = filas.get(f)
        if fila is None:
            fila = etree.Element(f"{{{NS}}}row", r=str(f))
            siguiente = next((filas[k] for k in sorted(filas) if k > f), None)
            if siguiente is not None:
                siguiente.addprevious(fila)
            else:
                sheet_data.append(fila)
            filas[f] = fila
        nueva = etree.Element(f"{{{NS}}}c", r=ref)
        estilo = _estilo_por_defecto(raiz, fila, c)
        if estilo:
            nueva.set("s", estilo)
        siguiente = next((x for x in fila.findall("m:c", _NS) if _pos(x.get("r"))[1] > c), None)
        if siguiente is not None:
            siguiente.addprevious(nueva)
        else:
            fila.append(nueva)
        celdas[ref] = nueva
        return nueva

    # 0) las fórmulas corregidas de la plantilla (ver correcciones(): hoja A y Rango en porcentaje); también en la
    #    versión pura: sin ellas Excel, al recalcular, no cuenta las notas de 1 a 5 (Resultados en 0)
    for (f, c), texto in correcciones().get(hoja, {}).items():
        x = celda(f, c)
        for viejo in x.findall("m:f", _NS):
            x.remove(viejo)
        nueva = etree.Element(f"{{{NS}}}f")
        nueva.text = texto[1:]
        x.insert(0, nueva)
    # 0a) semáforo con los umbrales del docente (ver SEMAFORO_VERDE): "más de" (gte=0)
    for conjunto in raiz.iter(f"{{{NS}}}iconSet") if hoja in HOJAS_SEMAFORO and not pura else ():
        cfvo = conjunto.findall("m:cfvo", _NS)
        if len(cfvo) == 3:
            for x, umbral in zip(cfvo[1:], (SEMAFORO_AMARILLO, SEMAFORO_VERDE)):
                x.set("type", "num")
                x.set("val", fx.texto_general(umbral))
                x.set("gte", "0")
    # 0b) Acciones de Mejora: los grupos sin acciones (capacidades en verde) quedan ocultos (como en la web)
    for f in sorted(filas_sin_acciones(lambda f, c: calc.valor(hoja, f, c))) if hoja == ACCIONES and not pura else ():
        if filas.get(f) is None:
            celda(f, 5)  # crea la fila
        filas[f].set("hidden", "1")
    # 0c) Instrumentos: las filas vacías de cada instrumento quedan ocultas (como en la web)
    usadas = filas_usadas_instrumentos(p, lambda f, c: calc.valor(hoja, f, c)) if hoja == INSTRUMENTOS and not pura else None
    for f in range(FILAS_INSTRUMENTOS[0], FILAS_INSTRUMENTOS[1] + 1) if usadas else ():
        if f not in usadas:
            fila = filas.get(f)
            if fila is None:
                celda(f, 2)  # crea la fila
                fila = filas[f]
            fila.set("hidden", "1")
    # 1) lo que escribió el docente
    for (f, c), v in propias.items():
        _poner_valor(celda(f, c), v, formula=False)
    # 1b) estudiantes después de la última fila con formato de la plantilla: el formato de esa fila
    modelo = filas.get(p.ultima_con_formato) if hoja == NOTAS else None
    for f in range(p.ultima_con_formato + 1, FILAS_ESTUDIANTES[0] + n) if modelo is not None else ():
        for m in modelo.findall("m:c", _NS):
            if m.get("s"):
                celda(f, _pos(m.get("r"))[1]).set("s", m.get("s"))
    # 2) resultados ya calculados en cada fórmula y en las celdas de las matrices
    for ref, x in list(celdas.items()):
        f, c = _pos(ref)
        if x.find("m:f", _NS) is not None or calc.es_formula(hoja, f, c):
            _poner_valor(x, calc.valor(hoja, f, c), formula=True)
    for (f, c) in set(calc.zonas[hoja]) | set(calc.libro.zonas[hoja]):  # también lo que ya no ocupa la matriz
        x = celda(f, c, crear=False)
        v = calc.valor(hoja, f, c)
        if x is None and v not in (None, ""):
            x = celda(f, c)
        if x is not None:
            _poner_valor(x, v, formula=True)
    # 3) matrices dinámicas (FILTER, SEQUENCE): su rango es lo que ocupa el resultado nuevo
    for (f, c) in calc.libro.dinamicas.get(hoja, ()):
        x = celda(f, c, crear=False)
        formula = x.find("m:f", _NS) if x is not None else None
        if formula is None or formula.get("t") != "array":
            continue
        r = calc.resultado_matriz(hoja, f, c)
        alto, ancho = (r.alto, r.ancho) if isinstance(r, (fx.Rango, fx.Arreglo)) else (1, 1)
        if (f, c) == NUMERACION[1] and hoja == NUMERACION[0]:
            alto = max(n, 1)
        formula.set("ref", coord(f, c) if alto == ancho == 1 else f"{coord(f, c)}:{coord(f + alto - 1, c + ancho - 1)}")
        if not fx.es_error(calc.valor(hoja, f, c)) and "vm" in x.attrib:
            del x.attrib["vm"]  # ya no es el error guardado como "valor enriquecido"
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def _estilo_por_defecto(raiz, fila, c):
    if fila.get("customFormat") == "1" and fila.get("s"):
        return fila.get("s")
    cols = raiz.find("m:cols", _NS)
    if cols is not None:
        for col in cols.findall("m:col", _NS):
            if int(col.get("min")) <= c <= int(col.get("max")) and col.get("style"):
                return col.get("style")
    return None


def _poner_valor(x, v, formula: bool):
    """Escribe el valor en la celda <c> del XML. formula=True: deja la fórmula y cambia su resultado."""
    f = x.find("m:f", _NS)
    formula = formula and f is not None
    if fx.es_error(v) and str(v) not in ("#N/A", "#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NUM!", "#NULL!"):
        if "vm" in x.attrib:  # error nuevo de Excel (#CALC!): se deja como lo guardó Excel
            return
        v = fx.VALOR
    for hijo in list(x):
        if hijo is not f or not formula:
            x.remove(hijo)
    if "t" in x.attrib:
        del x.attrib["t"]
    if v is None or (v == "" and not formula):
        if formula and f is not None:
            x.set("t", "str")
            etree.SubElement(x, f"{{{NS}}}v").text = ""
        return
    if isinstance(v, datetime):
        v = fx.a_numero(v)
    if isinstance(v, bool):
        x.set("t", "b")
        etree.SubElement(x, f"{{{NS}}}v").text = "1" if v else "0"
    elif isinstance(v, (int, float)):
        etree.SubElement(x, f"{{{NS}}}v").text = fx.texto_general(v) if isinstance(v, float) else str(v)
    elif fx.es_error(v):
        x.set("t", "e")
        etree.SubElement(x, f"{{{NS}}}v").text = str(v)
    elif formula:
        x.set("t", "str")
        etree.SubElement(x, f"{{{NS}}}v").text = str(v)
    else:
        x.set("t", "inlineStr")
        es = etree.SubElement(x, f"{{{NS}}}is")
        t = etree.SubElement(es, f"{{{NS}}}t")
        t.text = str(v)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


# =============================================================== el Word 3.1 (Indicaciones), lleno
# El documento oficial "3.1 Indicaciones Resultados del Estudiante EPIS.docx" tal cual, con sus tablas
# llenas con lo que calcula el Excel: en cada tabla de Capacidades Medibles el % de estudiantes en cada
# nivel (5 a 1) y 4+5, los instrumentos que miden cada capacidad y el total del Resultado; y la tabla
# de Propuesta de Acciones de Mejora con las capacidades de nivel bajo y sus acciones. El docente
# puede corregir cualquiera de esas celdas: lo suyo se guarda aparte ({id: texto}) y manda.
import copy as _copy
import unicodedata as _ud

from docx import Document as _Document
from docx.oxml import OxmlElement as _Ox
from docx.oxml.ns import qn as _qn

META_LOGRO = 0.75  # "Métrica deseada: 75%"


def _clave_texto(t) -> str:
    t = "".join(ch for ch in _ud.normalize("NFD", str(t or "")) if _ud.category(ch) != "Mn")
    return re.sub(r"[^a-z0-9]", "", t.lower())


def _codigo(v) -> str:
    return fx.texto_general(v) if isinstance(v, (int, float)) else str(v or "").strip()


def datos_excel(p: Plantilla, calc) -> dict:
    """Lo que el Excel calculó, ordenado por Resultado del Estudiante y capacidad."""
    val = lambda h, f, c: (lambda v: None if fx.es_error(v) else v)(calc.valor(h, f, c))
    # instrumentos (partes) que miden cada capacidad: las "X" de Instrumentos de Evaluación
    instrumentos = {}
    for col in range(column_index_from_string("AV"), column_index_from_string("CJ") + 1):
        cod = _codigo(val(INSTRUMENTOS, 4, col))
        if not cod:
            continue
        partes = []
        for f in range(8, 97):
            if str(val(INSTRUMENTOS, f, col) or "").strip().lower() == "x":
                # la parte del instrumento ("EA Pregunta 1"); sin nombre, su código (AT)
                nombre = str(val(INSTRUMENTOS, f, 4) or val(INSTRUMENTOS, f, 46) or "").strip()
                if nombre and nombre not in partes:
                    partes.append(nombre)
        instrumentos[cod] = partes
    pct = lambda f: [val(PORCENTUALES, f, c) for c in range(10, 15)] + [val(PORCENTUALES, f, 15)]
    resultados, actual = [], None
    for f in range(1, 90):
        if str(val(PORCENTUALES, f, 15) or "").replace(" ", "") == "4+5":
            actual = {"nombre": str(val(PORCENTUALES, f, 3) or ""), "desc": str(val(PORCENTUALES, f + 1, 3) or ""),
                      "n": val(PORCENTUALES, f + 1, 9), "pct": pct(f + 1), "capacidades": []}
            resultados.append(actual)
        elif actual is not None and val(PORCENTUALES, f, 2) not in (None, ""):
            cod = _codigo(val(PORCENTUALES, f, 2))
            actual["capacidades"].append({"codigo": cod, "desc": str(val(PORCENTUALES, f, 3) or ""),
                                          "n": val(PORCENTUALES, f, 9), "pct": pct(f),
                                          "instrumentos": instrumentos.get(cod, [])})
    acciones = []
    for k, f in enumerate(range(5, 17, 3)):
        nivel = val(ACCIONES, f, 4)
        acciones.append({"k": k, "resultado": str(val(ACCIONES, f, 1) or "").strip(),
                         "codigo": _codigo(val(ACCIONES, f, 2)), "desc": str(val(ACCIONES, f, 3) or "").strip(),
                         "nivel": nivel if isinstance(nivel, (int, float)) and not isinstance(nivel, bool) else None,
                         "acciones": [str(val(ACCIONES, ff, 5) or "").strip() for ff in range(f, f + 3)
                                      if str(val(ACCIONES, ff, 5) or "").strip()]})
    # Rango de Calificación (nivel, desde, hasta): la tabla "Relación entre Nota y Nivel" del Word
    rango = []
    for f in range(3, 8):
        nivel, desde, hasta = val(RANGO, f, 3), val(RANGO, f, 1), val(RANGO, f, 2)
        if all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in (nivel, desde, hasta)):
            rango.append({"nivel": int(nivel), "desde": desde, "hasta": hasta})
    return {"resultados": resultados, "acciones": acciones, "rango": rango}


def _porcentaje(v) -> str:
    if not isinstance(v, (int, float)) or isinstance(v, bool):
        return ""
    return f"{round(v * 100)}%"


def _medida(cap_o_res) -> bool:
    n = cap_o_res.get("n")
    return isinstance(n, (int, float)) and not isinstance(n, bool) and n > 0


def _poner_texto(celda, texto: str):
    """Cambia el texto de una celda conservando el formato de su primer párrafo y su primera letra
    (color, tamaño, alineación). Varias líneas = varios párrafos con el mismo formato."""
    parrafos = celda.paragraphs
    modelo = parrafos[0]._p
    rpr = None
    primera = modelo.find(_qn("w:r"))
    if primera is not None and primera.find(_qn("w:rPr")) is not None:
        rpr = _copy.deepcopy(primera.find(_qn("w:rPr")))
    elif modelo.find(_qn("w:pPr") + "/" + _qn("w:rPr")) is not None:
        rpr = _copy.deepcopy(modelo.find(_qn("w:pPr") + "/" + _qn("w:rPr")))
    for p in parrafos[1:]:
        p._p.getparent().remove(p._p)
    for hijo in list(modelo):
        if hijo.tag != _qn("w:pPr"):
            modelo.remove(hijo)
    lineas = (texto or "").split("\n")
    destino = modelo
    for i, linea in enumerate(lineas):
        if i:
            nuevo = _copy.deepcopy(modelo)
            for hijo in list(nuevo):
                if hijo.tag != _qn("w:pPr"):
                    nuevo.remove(hijo)
            destino.addnext(nuevo)
            destino = nuevo
        if linea == "":
            continue
        r = _Ox("w:r")
        if rpr is not None:
            r.append(_copy.deepcopy(rpr))
        t = _Ox("w:t")
        t.text = linea
        t.set(_qn("xml:space"), "preserve")
        r.append(t)
        destino.append(r)


def _celdas_unicas(fila):
    unicas = []
    for c in fila.cells:
        if not unicas or unicas[-1]._tc is not c._tc:
            unicas.append(c)
    return unicas


def llenar_word_31(contenido: bytes, datos: dict, propios: dict | None = None, marcas: bool = False):
    """El Word 3.1 con sus tablas llenas. Devuelve (bytes, {id: texto calculado}). Con marcas=True
    cada celda llenada lleva ⟦w:id⟧ (la web pone ahí el campo editable)."""
    propios = propios or {}
    doc = _Document(io.BytesIO(contenido))
    automaticos = {}

    def poner(celda, ident, texto):
        automaticos[ident] = texto
        _poner_texto(celda, f"⟦w:{ident}⟧" if marcas else propios.get(ident, texto))

    resultados = datos["resultados"]
    claves_res = [(_clave_texto(r["desc"])[:40], r) for r in resultados]
    for ti, tabla in enumerate(doc.tables):
        filas = tabla.rows
        if len(filas) < 3:
            continue
        cab = [c.text.strip() for c in _celdas_unicas(filas[1])]
        if _llenar_rango(tabla, datos.get("rango") or [], poner, ti):  # "Relación entre Nota y Nivel"
            continue
        if not cab or not cab[0].startswith("Capacidades") or cab[-1].replace(" ", "") != "4+5":
            # la tabla de Propuesta de Acciones de Mejora
            if [c.text.strip() for c in _celdas_unicas(filas[0])][:1] == ["Resultado del Estudiante"] and \
                    any("Acci" in c.text for c in _celdas_unicas(filas[0])):
                _llenar_acciones(tabla, datos["acciones"], poner)
            continue
        clave = _clave_texto(_celdas_unicas(filas[0])[0].text)[:40]
        res = next((r for k, r in claves_res if k and (k == clave or k.startswith(clave[:25]))), None)
        if res is None:
            continue
        caps = list(res["capacidades"])
        filas_cap = [i for i in range(2, len(filas)) if not _celdas_unicas(filas[i])[0].text.strip().startswith(("Instrumento", "Total"))
                     and len(_celdas_unicas(filas[i])) >= 7]
        # cada fila de capacidad con su capacidad del Excel: por orden (mismo número) o por texto
        pares = []
        if len(filas_cap) == len(caps):
            pares = list(zip(filas_cap, caps))
        else:
            for i in filas_cap:
                k = _clave_texto(_celdas_unicas(filas[i])[0].text)[:40]
                cap = next((c for c in caps if _clave_texto(c["desc"])[:40] == k), None)
                if cap:
                    pares.append((i, cap))
        for i, cap in pares:
            celdas = _celdas_unicas(filas[i])
            for j, v in enumerate(cap["pct"]):
                poner(celdas[1 + j], f"t{ti}-{i}-{1 + j}", _porcentaje(v) if _medida(cap) else "")
            siguiente = i + 1 < len(filas) and _celdas_unicas(filas[i + 1])[0]
            if siguiente is not False and siguiente.text.strip().startswith("Instrumento"):
                texto = "Instrumento: " + ", ".join(cap["instrumentos"]) if cap["instrumentos"] else "Instrumento:"
                poner(siguiente, f"t{ti}-{i + 1}-0", texto)
        total = next((i for i in range(len(filas)) if _celdas_unicas(filas[i])[0].text.strip() == "Total"), None)
        if total is not None:
            celdas = _celdas_unicas(filas[total])
            for j, v in enumerate(res["pct"]):
                if 1 + j < len(celdas):
                    poner(celdas[1 + j], f"t{ti}-{total}-{1 + j}", _porcentaje(v) if _medida(res) else "")
    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue(), automaticos


def _llenar_rango(tabla, rango: list, poner, ti) -> bool:
    """Relación entre Nota y Nivel (Nivel | Significado | "De 14 a 20"): la nota de cada nivel sale del Rango
    de Calificación del Excel (así sirve también la escala de 1 a 5). True si era esa tabla."""
    filas = tabla.rows
    if [c.text.strip() for c in _celdas_unicas(filas[0])][:1] != ["Nivel"] or \
            not any(_celdas_unicas(f)[-1].text.strip().startswith(("De ", "Menor")) for f in filas[1:]):
        return False
    por_nivel = {r["nivel"]: r for r in rango}
    num = lambda v: fx.texto_general(float(v)) if isinstance(v, (int, float)) else str(v)
    for i, fila in enumerate(filas[1:], start=1):
        celdas = _celdas_unicas(fila)
        try:
            r = por_nivel.get(int(celdas[0].text.strip()))
        except ValueError:
            r = None
        if r is None or len(celdas) < 2:
            continue
        sube = por_nivel.get(r["nivel"] + 1)
        texto = f"Menor de {num(sube['desde'])}" if r["desde"] == 0 and sube else f"De {num(r['desde'])} a {num(r['hasta'])}"
        poner(celdas[-1], f"t{ti}-{i}-{len(celdas) - 1}", texto)
    return True


def _llenar_acciones(tabla, acciones: list, poner):
    """Propuesta de Acciones de Mejora: una fila por capacidad con nivel de logro bajo (o con acciones
    escritas en el Excel), en lugar de las filas de ejemplo del formato."""
    filas = tabla.rows
    modelo = _copy.deepcopy(filas[1]._tr)
    for fila in list(filas)[1:]:
        tabla._tbl.remove(fila._tr)
    for tc in modelo.findall(_qn("w:tc")):  # sin celdas combinadas hacia abajo
        tcpr = tc.find(_qn("w:tcPr"))
        if tcpr is not None and tcpr.find(_qn("w:vMerge")) is not None:
            tcpr.remove(tcpr.find(_qn("w:vMerge")))
    elegidas = [a for a in acciones if a["desc"] and (a["acciones"] or (a["nivel"] is not None and a["nivel"] < META_LOGRO))]
    for a in elegidas or [None]:
        tr = _copy.deepcopy(modelo)
        tabla._tbl.append(tr)
        fila = tabla.rows[-1]
        celdas = _celdas_unicas(fila)
        k = a["k"] if a else "x"
        textos = [a["resultado"], a["desc"], _porcentaje(a["nivel"]), "\n".join(a["acciones"]), ""] if a else \
            ["—", "Ninguna capacidad con nivel de logro menor del 75%.", "", "", ""]
        for j, (celda, texto) in enumerate(zip(celdas, textos)):
            poner(celda, f"acc{k}-{j}", texto)


def word_31_editable(contenido_31: bytes, p: Plantilla, entradas: dict, propios: dict) -> bytes:
    """El 3.1 como página para la web: sus tablas con marcas ⟦w:id⟧ y, al final, los valores
    calculados (window.word31) para que la web ponga cada campo."""
    from documentos.vista_html import docx_a_html

    def correr():
        calc, _ = calcular(p, entradas)
        return datos_excel(p, calc)
    datos = fx.con_pila_amplia(correr)
    docx, automaticos = llenar_word_31(contenido_31, datos, propios, marcas=True)
    pagina = docx_a_html(docx, paginas=True).decode("utf-8")
    script = f"<script>window.word31 = {json.dumps(automaticos, ensure_ascii=False)};</script>"
    return pagina.replace("</body>", script + "</body>").encode("utf-8")


def word_31_docx(contenido_31: bytes, p: Plantilla, entradas: dict, propios: dict) -> bytes:
    def correr():
        calc, _ = calcular(p, entradas)
        return datos_excel(p, calc)
    return llenar_word_31(contenido_31, fx.con_pila_amplia(correr), propios)[0]
