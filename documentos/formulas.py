# Calcula las fórmulas de un libro de Excel solo con Python (sin Excel, sin LibreOffice y sin
# librerías nuevas): lo usa la Medición de Resultados del Estudiante (documentos/resultados.py)
# para mostrar en la web los resultados que el Excel calcularía con los datos del docente.
#
#   libro = Libro(bytes_del_xlsx)          lee la plantilla una vez (fórmulas, valores, matrices)
#   calc = libro.calcular(entradas)        entradas = {hoja: {(fila, col): valor}} encima de la plantilla
#   calc.valor(hoja, fila, col)            valor calculado (con memoria: cada celda se calcula una vez)
#
# Cubre lo que usa la plantilla oficial: + - * / ^ & % y comparaciones; IF, IFERROR, ISBLANK, AND,
# OR, NOT, SUM, AVERAGE, COUNT, COUNTA, COUNTBLANK, COUNTIF(S), VLOOKUP, OFFSET, COLUMNS, ROWS, CHOOSE,
# LEFT, MID, RIGHT, LEN, CHAR, SMALL, LARGE, MIN, MAX, ROUND, INDIRECT, TRANSPOSE, FILTER y SEQUENCE.
# Las matrices "derramadas" (FILTER) y las de Ctrl+Shift+Enter se reparten en sus celdas como en Excel.
import io
import math
import re
import sys
import threading
import warnings
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.formula import ArrayFormula


# =============================================================== valores especiales
class ErrorXl:
    __slots__ = ("codigo",)

    def __init__(self, codigo):
        self.codigo = codigo

    def __repr__(self):
        return self.codigo

    __str__ = __repr__


NA, VALOR, DIV0, REF, NOMBRE, NUM, CALC = (ErrorXl(c) for c in
                                            ("#N/A", "#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NUM!", "#CALC!"))
_ERRORES = {e.codigo: e for e in (NA, VALOR, DIV0, REF, NOMBRE, NUM, CALC)}
_ERRORES["#NULL!"] = ErrorXl("#NULL!")
es_error = lambda v: isinstance(v, ErrorXl)


class Arreglo:
    """Matriz de valores (filas x columnas) que no vive en celdas: {1,2,2}, CHOOSE, TRANSPOSE, FILTER..."""
    __slots__ = ("filas",)

    def __init__(self, filas):
        self.filas = filas

    alto = property(lambda s: len(s.filas))
    ancho = property(lambda s: len(s.filas[0]) if s.filas else 0)

    def valores(self):
        return self.filas

    def en(self, i, j):
        return self.filas[i][j]


class Rango:
    """Rango de celdas de una hoja (se lee recién cuando hace falta)."""
    __slots__ = ("calc", "hoja", "f0", "c0", "f1", "c1")

    def __init__(self, calc, hoja, f0, c0, f1, c1):
        self.calc, self.hoja = calc, hoja
        self.f0, self.c0, self.f1, self.c1 = min(f0, f1), min(c0, c1), max(f0, f1), max(c0, c1)

    alto = property(lambda s: s.f1 - s.f0 + 1)
    ancho = property(lambda s: s.c1 - s.c0 + 1)

    def en(self, i, j):
        return self.calc.valor(self.hoja, self.f0 + i, self.c0 + j)

    def valores(self):
        return [[self.calc.valor(self.hoja, f, c) for c in range(self.c0, self.c1 + 1)]
                for f in range(self.f0, self.f1 + 1)]

    def planos(self):
        for f in range(self.f0, self.f1 + 1):
            for c in range(self.c0, self.c1 + 1):
                yield self.calc.valor(self.hoja, f, c)


def _matriz(v):
    return isinstance(v, (Rango, Arreglo))


def _plano(v):
    if isinstance(v, Rango):
        return list(v.planos())
    if isinstance(v, Arreglo):
        return [x for fila in v.filas for x in fila]
    return [v]


def escalar(v):
    """Una matriz donde va un solo valor: su primera celda (como la intersección de Excel)."""
    if isinstance(v, (Rango, Arreglo)):
        return v.en(0, 0) if v.alto and v.ancho else VALOR
    return v


# =============================================================== conversiones (como Excel)
_EPOCA = datetime(1899, 12, 30)


def a_numero(v):
    v = escalar(v)
    if v is None:
        return 0
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)) or es_error(v):
        return v
    if isinstance(v, datetime):
        return (v - _EPOCA).total_seconds() / 86400
    if isinstance(v, date):
        return (v - _EPOCA.date()).days
    texto = str(v).strip()
    try:
        return float(texto[:-1]) / 100 if texto.endswith("%") else float(texto)
    except ValueError:
        return VALOR


def texto_general(n) -> str:
    """Número como lo muestra Excel en formato General (1 -> '1', 1.1 -> '1.1')."""
    if isinstance(n, float):
        if n.is_integer() and abs(n) < 1e15:
            return str(int(n))
        return f"{n:.15g}"
    return str(n)


def a_texto(v):
    v = escalar(v)
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, (int, float)):
        return texto_general(v)
    if isinstance(v, (datetime, date)):
        return texto_general(a_numero(v))
    return v if isinstance(v, (str, ErrorXl)) else str(v)


def a_logico(v):
    v = escalar(v)
    if v is None:
        return False
    if isinstance(v, bool) or es_error(v):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        t = v.strip().upper()
        return True if t in ("TRUE", "VERDADERO") else False if t in ("FALSE", "FALSO") else VALOR
    return VALOR


def _rango_tipo(v):
    return 0 if isinstance(v, (int, float)) and not isinstance(v, bool) else 1 if isinstance(v, str) else 2


def comparar(a, b, op):
    if es_error(a):
        return a
    if es_error(b):
        return b
    if isinstance(a, (datetime, date)):
        a = a_numero(a)
    if isinstance(b, (datetime, date)):
        b = a_numero(b)
    if a is None:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else 0
    if b is None:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else 0
    ta, tb = _rango_tipo(a), _rango_tipo(b)
    if ta != tb:
        x, y = ta, tb
    elif ta == 1:
        x, y = a.lower(), b.lower()
    elif ta == 0:
        # como Excel, los números se comparan con 15 cifras: 0.5499999999999999 (promedio de 0.55, 0.7
        # y 0.4) es 0.55; si no, cae entre dos tramos de la escala y no se cuenta en ninguno
        x, y = float(f"{a:.15g}"), float(f"{b:.15g}")
    else:
        x, y = a, b
    return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[op]


# =============================================================== lectura de fórmulas
_RE_REF = (r"(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w\.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
_RE_TOKEN = re.compile(r"""
    (?P<esp>\s+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<err>(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w\.]*)!)?\#(?:N/A|VALUE!|DIV/0!|REF!|NAME\?|NUM!|NULL!|CALC!))
  | (?P<rel>«[^»]*»)
  | (?P<ref>""" + _RE_REF + r""")(?![\w(])
  | (?P<num>(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<func>[A-Za-z_][\w\.]*(?=\())
  | (?P<name>[A-Za-z_][\w\.]*)
  | (?P<op><>|<=|>=|[-+*/^&=<>%])
  | (?P<punct>[(),{};])
""", re.VERBOSE)
_RE_STR_O_REF = re.compile(r'("(?:[^"]|"")*")|(' + _RE_REF + r")(?![\w(])")
_RE_CELDA = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def _hoja_de(texto):
    if "!" not in texto:
        return None, texto
    hoja, _, resto = texto.rpartition("!")
    if hoja.startswith("'"):
        hoja = hoja[1:-1].replace("''", "'")
    return hoja, resto


def relativizar(formula: str, fila: int, col: int) -> str:
    """Cambia cada referencia por «hoja|f|abs|c|abs[|f|abs|c|abs]» relativa a la celda: así las fórmulas
    iguales copiadas hacia abajo / al costado comparten la misma lectura (se leen una sola vez)."""
    def cambiar(m):
        if m.group(1):
            return m.group(1)
        hoja, resto = _hoja_de(m.group(2))
        partes = []
        for celda in resto.split(":"):
            ca, letras, fa, num = _RE_CELDA.fullmatch(celda).groups()
            c, f = column_index_from_string(letras), int(num)
            partes += [str(f if fa else f - fila), "1" if fa else "0", str(c if ca else c - col), "1" if ca else "0"]
        return "«" + (hoja or "") + "|" + "|".join(partes) + "»"
    return _RE_STR_O_REF.sub(cambiar, formula)


class _Lector:
    """Fórmula (texto relativo) -> árbol de tuplas: ('num', v) ('str', v) ('ref', hoja, (f, fa, c, ca)[, (...)])
    ('nombre', n) ('fn', NOMBRE, [args]) ('op', o, a, b) ('neg', a) ('pct', a) ('arr', filas) ('vacio',)."""

    def __init__(self, texto):
        self.t, pos = [], 0
        while pos < len(texto):
            m = _RE_TOKEN.match(texto, pos)
            if not m:
                raise ValueError(f"No se pudo leer la fórmula: {texto}")
            if m.lastgroup != "esp":
                self.t.append((m.lastgroup, m.group()))
            pos = m.end()
        self.i = 0

    def ver(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def tomar(self, valor=None):
        tipo, v = self.ver()
        if valor is not None and v != valor:
            raise ValueError(f"Se esperaba {valor!r} y vino {v!r}")
        self.i += 1
        return tipo, v

    def leer(self):
        arbol = self.comparacion()
        if self.i != len(self.t):
            raise ValueError(f"Sobra texto en la fórmula: {self.t[self.i:]}")
        return arbol

    def comparacion(self):
        a = self.concatenar()
        while self.ver()[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self.tomar()[1]
            a = ("op", op, a, self.concatenar())
        return a

    def concatenar(self):
        a = self.sumar()
        while self.ver()[1] == "&":
            self.tomar()
            a = ("op", "&", a, self.sumar())
        return a

    def sumar(self):
        a = self.multiplicar()
        while self.ver()[1] in ("+", "-"):
            op = self.tomar()[1]
            a = ("op", op, a, self.multiplicar())
        return a

    def multiplicar(self):
        a = self.potencia()
        while self.ver()[1] in ("*", "/"):
            op = self.tomar()[1]
            a = ("op", op, a, self.potencia())
        return a

    def potencia(self):
        a = self.unario()
        while self.ver()[1] == "^":
            self.tomar()
            a = ("op", "^", a, self.unario())
        return a

    def unario(self):
        if self.ver()[1] in ("-", "+"):
            op = self.tomar()[1]
            a = self.unario()
            return ("neg", a) if op == "-" else a
        a = self.primario()
        while self.ver()[1] == "%":
            self.tomar()
            a = ("pct", a)
        return a

    def primario(self):
        tipo, v = self.tomar()
        if tipo == "num":
            return ("num", float(v) if any(ch in v for ch in ".eE") else int(v))
        if tipo == "str":
            return ("str", v[1:-1].replace('""', '"'))
        if tipo == "err":
            return ("err", _ERRORES[v[v.index("#"):]])
        if tipo == "rel":
            hoja, *n = v[1:-1].split("|")
            n = [int(x) for x in n]
            return ("ref", hoja or None, tuple(n[:4]), tuple(n[4:]) or None)
        if tipo == "name":
            if v.upper() in ("TRUE", "VERDADERO"):
                return ("bool", True)
            if v.upper() in ("FALSE", "FALSO"):
                return ("bool", False)
            return ("nombre", v)
        if tipo == "func":
            nombre = v.upper()
            for prefijo in ("_XLFN._XLWS.", "_XLFN.", "_XLWS."):
                nombre = nombre.removeprefix(prefijo)
            self.tomar("(")
            args = []
            if self.ver()[1] != ")":
                while True:
                    if self.ver()[1] in (",", ")"):
                        args.append(("vacio",))
                    else:
                        args.append(self.comparacion())
                    if self.ver()[1] == ",":
                        self.tomar()
                        continue
                    break
            self.tomar(")")
            return ("fn", nombre, args)
        if v == "(":
            a = self.comparacion()
            self.tomar(")")
            return a
        if v == "{":
            filas, fila = [], []
            while True:
                signo = -1 if self.ver()[1] == "-" and self.tomar() else 1
                nodo = self.primario()
                fila.append(nodo[1] * signo if nodo[0] == "num" else nodo[1])
                sep = self.tomar()[1]
                if sep == ";":
                    filas.append(fila)
                    fila = []
                elif sep == "}":
                    filas.append(fila)
                    return ("arr", filas)
        raise ValueError(f"Fórmula no reconocida cerca de {v!r}")


# =============================================================== el libro (plantilla leída una vez)
class Libro:
    def __init__(self, contenido: bytes):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = load_workbook(io.BytesIO(contenido))
        self.hojas = [ws.title for ws in wb.worksheets]
        self.visibles = [ws.title for ws in wb.worksheets if ws.sheet_state == "visible"]
        self.constantes = {h: {} for h in self.hojas}   # (f, c) -> valor
        self.formulas = {h: {} for h in self.hojas}     # (f, c) -> árbol
        self.matrices = {h: {} for h in self.hojas}     # (f, c) maestra -> (alto, ancho) del rango de la matriz
        self.nombres = {}
        cache = {}
        for ws in wb.worksheets:
            for fila in ws.iter_rows():
                for celda in fila:
                    v = celda.value
                    if v is None:
                        continue
                    pos = (celda.row, celda.column)
                    if isinstance(v, ArrayFormula):
                        texto = v.text or "="
                        f0, c0, f1, c1 = _limites(v.ref or celda.coordinate)
                        self.matrices[ws.title][pos] = (f1 - f0 + 1, c1 - c0 + 1)
                    elif isinstance(v, str) and v.startswith("="):
                        texto = v
                    else:
                        self.constantes[ws.title][pos] = v
                        continue
                    if texto.strip() == "=":  # parte de una matriz: la llena su celda maestra
                        continue
                    clave = relativizar(texto[1:], *pos)
                    if clave not in cache:
                        try:
                            cache[clave] = _Lector(clave).leer()
                        except Exception:
                            cache[clave] = ("err", NOMBRE)
                    self.formulas[ws.title][pos] = cache[clave]
        self.dinamicas = _matrices_dinamicas(contenido)  # {hoja: {(f, c)}} (las que "derraman")
        for nombre, definido in wb.defined_names.items():
            destinos = list(definido.destinations)
            if destinos:
                hoja, ref = destinos[0]
                self.nombres[nombre.upper()] = (hoja, _limites(ref.replace("$", "")))
        # matrices: zona que ocupa cada una. Las dinámicas (FILTER, SEQUENCE...) "derraman": pueden
        # crecer hasta el tamaño de su origen y lo que el archivo trae guardado en su zona es el
        # resultado viejo (no se usa). Las de Ctrl+Shift+Enter ocupan su rango fijo.
        self.zonas = {h: {} for h in self.hojas}  # (f, c) -> (f, c) de la maestra
        for hoja, maestras in self.matrices.items():
            for (f, c), (alto, ancho) in maestras.items():
                arbol = self.formulas[hoja].get((f, c))
                if (f, c) in self.dinamicas.get(hoja, ()) and arbol is not None:
                    maximo = _tamano_derrame(arbol, f, c) or (1, 1)
                    alto, ancho = max(alto, maximo[0]), max(ancho, maximo[1])
                    self.matrices[hoja][(f, c)] = (alto, ancho)
                for i in range(alto):
                    for j in range(ancho):
                        if (i, j) != (0, 0):
                            self.zonas[hoja][(f + i, c + j)] = (f, c)
                            self.constantes[hoja].pop((f + i, c + j), None)

    def calcular(self, entradas: dict | None = None, ajustes: dict | None = None) -> "Calculo":
        return Calculo(self, entradas or {}, ajustes or {})


def _matrices_dinamicas(contenido: bytes) -> dict:
    """Celdas maestras de matrices dinámicas: en el XML llevan cm="1" (openpyxl no lo lee)."""
    import zipfile
    salida = {}
    try:
        z = zipfile.ZipFile(io.BytesIO(contenido))
        libro = z.read("xl/workbook.xml").decode("utf-8", "replace")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
        destino = dict(re.findall(r'<Relationship[^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels))
        destino.update({i: t for t, i in re.findall(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
        for m in re.finditer(r'<sheet\b[^>]*>', libro):
            etiqueta = m.group()
            nombre = re.search(r'name="([^"]*)"', etiqueta).group(1)
            rid = re.search(r'r:id="([^"]*)"', etiqueta).group(1)
            ruta = destino[rid].lstrip("/")
            ruta = ruta if ruta.startswith("xl/") else "xl/" + ruta
            nombre = (nombre.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
                      .replace("&quot;", '"').replace("&apos;", "'"))
            xml = z.read(ruta).decode("utf-8", "replace")
            salida[nombre] = {(int(r), column_index_from_string(c)) for c, r in
                              re.findall(r'<c r="([A-Z]{1,3})(\d+)"[^>]*?\bcm="1"', xml)}
    except Exception:
        pass
    return salida


def _limites(ref: str):
    ref = ref.replace("$", "")
    a, _, b = ref.partition(":")
    ca, fa = _RE_CELDA.fullmatch(a).group(2, 4)
    cb, fb = _RE_CELDA.fullmatch(b or a).group(2, 4)
    return int(fa), column_index_from_string(ca), int(fb), column_index_from_string(cb)


def _tamano_derrame(arbol, f, c):
    """Lo más grande que puede ocupar un FILTER: el tamaño de su primer argumento."""
    if arbol[0] != "fn" or arbol[1] != "FILTER" or not arbol[2]:
        return None
    origen = arbol[2][0]

    def tam(n):
        if n[0] == "ref":
            a = n[2]
            b = n[3] or a
            f0 = a[0] if a[1] else f + a[0]
            f1 = b[0] if b[1] else f + b[0]
            c0 = a[2] if a[3] else c + a[2]
            c1 = b[2] if b[3] else c + b[2]
            return abs(f1 - f0) + 1, abs(c1 - c0) + 1
        if n[0] == "fn" and n[1] == "CHOOSE" and n[2] and n[2][0][0] == "arr":
            filas = max((tam(x) or (1, 1))[0] for x in n[2][1:])
            return filas, len(n[2][0][1][0])
        return None
    return tam(origen)


# =============================================================== el cálculo (plantilla + datos del docente)
class Calculo:
    def __init__(self, libro: Libro, entradas: dict, ajustes: dict):
        self.libro = libro
        self.entradas = {h: dict(v) for h, v in entradas.items()}
        self.memo = {}
        self.en_curso = set()
        # ajustes = {(hoja, (f, c)): (alto, ancho)}: otro tamaño para una matriz (p.ej. la numeración)
        self.zonas = {h: dict(z) for h, z in libro.zonas.items()}
        self.tamanos = {h: dict(m) for h, m in libro.matrices.items()}
        for (hoja, pos), (alto, ancho) in ajustes.items():
            viejo = self.tamanos[hoja].get(pos)
            if viejo:
                for i in range(viejo[0]):
                    for j in range(viejo[1]):
                        self.zonas[hoja].pop((pos[0] + i, pos[1] + j), None)
            self.tamanos[hoja][pos] = (alto, ancho)
            for i in range(alto):
                for j in range(ancho):
                    if (i, j) != (0, 0):
                        self.zonas[hoja][(pos[0] + i, pos[1] + j)] = pos

    # ------------------------------------------------------------- celdas
    def es_formula(self, hoja, f, c) -> bool:
        return (f, c) in self.libro.formulas[hoja] or (f, c) in self.zonas[hoja]

    def valor(self, hoja, f, c):
        clave = (hoja, f, c)
        if clave in self.memo:
            return self.memo[clave]
        maestra = self.zonas[hoja].get((f, c))
        if maestra is not None:
            v = self._de_matriz(hoja, maestra, f, c)
        elif (f, c) in self.libro.formulas[hoja]:
            if clave in self.en_curso:
                return 0  # referencia circular: Excel también da 0
            self.en_curso.add(clave)
            try:
                v = self._evaluar_celda(hoja, f, c)
            finally:
                self.en_curso.discard(clave)
        elif (f, c) in self.entradas.get(hoja, {}):
            v = self.entradas[hoja][(f, c)]
        else:
            v = self.libro.constantes[hoja].get((f, c))
        self.memo[clave] = v
        return v

    def _evaluar_celda(self, hoja, f, c):
        arbol = self.libro.formulas[hoja][(f, c)]
        r = self.evaluar(arbol, hoja, f, c)
        if (f, c) in self.tamanos[hoja]:  # maestra de una matriz: guarda toda la matriz
            self.memo[("matriz", hoja, f, c)] = r
            return self._elemento(r, 0, 0)
        v = escalar(r) if _matriz(r) else r
        return 0 if v is None else v  # "=A1" con A1 vacía muestra 0

    def _de_matriz(self, hoja, maestra, f, c):
        self.valor(hoja, *maestra)
        r = self.memo.get(("matriz", hoja, *maestra))
        if r is None:
            return None
        return self._elemento(r, f - maestra[0], c - maestra[1], hoja, maestra)

    def _elemento(self, r, i, j, hoja=None, maestra=None):
        """Celda (i, j) de lo que dio una matriz. Lo vacío se ve 0 (como "=A1" con A1 vacía); fuera
        del resultado: vacío si es un derrame (FILTER) y #N/A si es una matriz de Ctrl+Shift+Enter."""
        derrame = hoja is not None and self._es_derrame(hoja, maestra)
        if not _matriz(r):
            if (i, j) == (0, 0) or not derrame:
                return 0 if r is None else r
            return None
        if i < r.alto and j < r.ancho:
            v = r.en(i, j)
            return 0 if v is None else v
        return None if derrame else NA

    def _es_derrame(self, hoja, maestra):
        return maestra in self.libro.dinamicas.get(hoja, ())

    def resultado_matriz(self, hoja, f, c):
        """Lo que dio la matriz con maestra en (f, c) (para escribir su rango en el .xlsx)."""
        self.valor(hoja, f, c)
        return self.memo.get(("matriz", hoja, f, c))

    # ------------------------------------------------------------- expresiones
    def _ref(self, nodo, hoja, f, c):
        _, hoja_ref, a, b = nodo
        hoja_ref = hoja_ref or hoja
        if hoja_ref not in self.libro.constantes:
            return REF
        fa = a[0] if a[1] else f + a[0]
        ca = a[2] if a[3] else c + a[2]
        if b is None:
            return Rango(self, hoja_ref, fa, ca, fa, ca)
        fb = b[0] if b[1] else f + b[0]
        cb = b[2] if b[3] else c + b[2]
        return Rango(self, hoja_ref, fa, ca, fb, cb)

    def evaluar(self, nodo, hoja, f, c):
        tipo = nodo[0]
        if tipo in ("num", "str", "bool", "err"):
            return nodo[1]
        if tipo == "ref":
            return self._ref(nodo, hoja, f, c)
        if tipo == "arr":
            return Arreglo([list(fila) for fila in nodo[1]])
        if tipo == "vacio":
            return None
        if tipo == "nombre":
            definido = self.libro.nombres.get(nodo[1].upper())
            if not definido:
                return NOMBRE
            hoja_n, (f0, c0, f1, c1) = definido
            return Rango(self, hoja_n, f0, c0, f1, c1)
        if tipo == "neg":
            return _elementos(lambda x: _aritmetica("-", 0, x), self.evaluar(nodo[1], hoja, f, c))
        if tipo == "pct":
            return _elementos(lambda x: _aritmetica("/", x, 100), self.evaluar(nodo[1], hoja, f, c))
        if tipo == "op":
            a = self.evaluar(nodo[2], hoja, f, c)
            b = self.evaluar(nodo[3], hoja, f, c)
            return _binario(nodo[1], a, b)
        if tipo == "fn":
            return self._funcion(nodo[1], nodo[2], hoja, f, c)
        return VALOR

    def _funcion(self, nombre, args, hoja, f, c):
        ev = lambda n: self.evaluar(n, hoja, f, c)
        # perezosas: solo se calcula la rama que corresponde
        if nombre == "IF":
            cond = a_logico(ev(args[0]))
            if es_error(cond):
                return cond
            if cond:
                return ev(args[1]) if len(args) > 1 else True
            return ev(args[2]) if len(args) > 2 else False
        if nombre == "IFERROR":
            v = ev(args[0])
            v1 = escalar(v) if isinstance(v, Rango) and v.alto == v.ancho == 1 else v
            return ev(args[1]) if es_error(v1) else v
        if nombre == "INDIRECT":
            texto = a_texto(ev(args[0]))
            if es_error(texto):
                return texto
            try:
                h, resto = _hoja_de(texto)
                f0, c0, f1, c1 = _limites(resto.upper())
            except Exception:
                return REF
            return Rango(self, h or hoja, f0, c0, f1, c1)
        if nombre == "OFFSET":
            base = ev(args[0])
            if not isinstance(base, Rango):
                return VALOR
            num = lambda k, d: d if len(args) <= k or args[k][0] == "vacio" else a_numero(ev(args[k]))
            df, dc, alto, ancho = num(1, 0), num(2, 0), num(3, base.alto), num(4, base.ancho)
            for x in (df, dc, alto, ancho):
                if es_error(x):
                    return x
            f0, c0 = base.f0 + int(df), base.c0 + int(dc)
            if f0 < 1 or c0 < 1 or alto < 1 or ancho < 1:
                return REF
            return Rango(self, base.hoja, f0, c0, f0 + int(alto) - 1, c0 + int(ancho) - 1)
        valores = [ev(a) for a in args]
        fn = _FUNCIONES.get(nombre)
        if fn is None:
            return NOMBRE
        try:
            return fn(*valores)
        except (ZeroDivisionError, OverflowError):
            return DIV0
        except (TypeError, ValueError, IndexError):
            return VALOR


# =============================================================== operadores
def _aritmetica(op, a, b):
    a, b = a_numero(a), a_numero(b)
    if es_error(a):
        return a
    if es_error(b):
        return b
    if op == "+":
        return a + b
    if op == "-":
        return a - b
    if op == "*":
        return a * b
    if op == "/":
        return DIV0 if b == 0 else a / b
    if op == "^":
        try:
            return a ** b
        except (OverflowError, ZeroDivisionError):
            return NUM
    return VALOR


def _escalar_op(op, a, b):
    if op == "&":
        a, b = a_texto(a), a_texto(b)
        if es_error(a):
            return a
        return b if es_error(b) else a + b
    if op in ("=", "<>", "<", ">", "<=", ">="):
        return comparar(a, b, op)
    return _aritmetica(op, a, b)


def _binario(op, a, b):
    ma = _matriz(a) and not (a.alto == 1 and a.ancho == 1)
    mb = _matriz(b) and not (b.alto == 1 and b.ancho == 1)
    if not ma and not mb:
        return _escalar_op(op, escalar(a), escalar(b))
    va = a.valores() if _matriz(a) else [[a]]
    vb = b.valores() if _matriz(b) else [[b]]
    alto, ancho = max(len(va), len(vb)), max(len(va[0]), len(vb[0]))
    pick = lambda m, i, j: m[i if len(m) > 1 else 0][j if len(m[0]) > 1 else 0] \
        if (len(m) > 1 and i < len(m) or len(m) == 1) and (len(m[0]) > 1 and j < len(m[0]) or len(m[0]) == 1) else NA
    return Arreglo([[_escalar_op(op, pick(va, i, j), pick(vb, i, j)) for j in range(ancho)] for i in range(alto)])


def _elementos(fn, v):
    if _matriz(v) and not (v.alto == 1 and v.ancho == 1):
        return Arreglo([[fn(x) for x in fila] for fila in v.valores()])
    return fn(escalar(v))


# =============================================================== funciones
def _numeros(args, directos=True):
    """Números para SUM/AVERAGE/MIN...: en rangos solo los números; los argumentos directos se convierten."""
    salida = []
    for a in args:
        if _matriz(a):
            for v in _plano(a):
                if es_error(v):
                    raise _Falla(v)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    salida.append(v)
        elif a is not None and directos:
            n = a_numero(a)
            if es_error(n):
                raise _Falla(n)
            salida.append(n)
    return salida


class _Falla(Exception):
    def __init__(self, error):
        self.error = error


def _con_falla(fn):
    def envoltura(*a):
        try:
            return fn(*a)
        except _Falla as e:
            return e.error
    return envoltura


@_con_falla
def _sum(*a):
    return sum(_numeros(a))


@_con_falla
def _average(*a):
    n = _numeros(a)
    return sum(n) / len(n) if n else DIV0


@_con_falla
def _min(*a):
    n = _numeros(a)
    return min(n) if n else 0


@_con_falla
def _max(*a):
    n = _numeros(a)
    return max(n) if n else 0


def _count(*a):
    return sum(1 for x in a for v in _plano(x) if isinstance(v, (int, float)) and not isinstance(v, bool))


def _counta(*a):
    return sum(1 for x in a for v in _plano(x) if v is not None)


def _countblank(r):
    return sum(1 for v in _plano(r) if v is None or v == "")


def _criterio(crit):
    """COUNTIF: "x", ">=5", "<>", 5 ... -> función que dice si un valor cumple."""
    crit = escalar(crit)
    if isinstance(crit, (int, float)) and not isinstance(crit, bool):
        return lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and comparar(v, crit, "=")
    texto = a_texto(crit)
    m = re.match(r"^(<=|>=|<>|<|>|=)?(.*)$", texto, re.S)
    op, resto = m.group(1) or "=", m.group(2)
    try:
        numero = float(resto)
    except ValueError:
        numero = None
    if numero is not None:
        def cumple(v):
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return comparar(v, numero, op)
            return op == "<>"
        return cumple
    if resto == "":
        return (lambda v: v is None or v == "") if op == "=" else (lambda v: not (v is None or v == ""))
    patron = re.compile("^" + re.escape(resto.lower()).replace(r"\*", ".*").replace(r"\?", ".") + "$", re.S) \
        if any(ch in resto for ch in "*?") else None

    def cumple(v):
        if not isinstance(v, str):
            return op == "<>"
        igual = bool(patron.match(v.lower())) if patron else v.lower() == resto.lower()
        if op == "=":
            return igual
        if op == "<>":
            return not igual
        return comparar(v, resto, op)
    return cumple


def _countif(r, crit):
    cumple = _criterio(crit)
    return sum(1 for v in _plano(r) if not es_error(v) and cumple(v))


def _countifs(*a):
    pares = [(_plano(a[i]), _criterio(a[i + 1])) for i in range(0, len(a) - 1, 2)]
    n = len(pares[0][0])
    return sum(1 for k in range(n) if all(not es_error(vals[k]) and cumple(vals[k]) for vals, cumple in pares))


def _vlookup(x, tabla, col, aproximada=None):
    x = escalar(x)
    if es_error(x):
        return x
    col = a_numero(col)
    if es_error(col):
        return col
    col = int(col)
    if not _matriz(tabla) or col < 1 or col > tabla.ancho:
        return REF
    aproximada = aproximada is None or a_logico(aproximada) is True
    encontrada = None
    for i in range(tabla.alto):
        v = tabla.en(i, 0)
        if v is None or es_error(v) or _rango_tipo(v) != _rango_tipo(x):
            continue
        if comparar(v, x, "=") is True:
            return tabla.en(i, col - 1)
        if aproximada and comparar(v, x, "<") is True:
            encontrada = i
    return tabla.en(encontrada, col - 1) if aproximada and encontrada is not None else NA


def _choose(indice, *opciones):
    if _matriz(indice) and not (indice.alto == indice.ancho == 1):
        idx = indice.valores()
        alto = max([len(idx)] + [o.alto for o in opciones if _matriz(o)])
        ancho = len(idx[0])
        filas = []
        for i in range(alto):
            fila = []
            for j in range(ancho):
                k = int(a_numero(idx[i if len(idx) > 1 else 0][j]))
                o = opciones[k - 1]
                if _matriz(o):
                    ii = i if o.alto > 1 else 0
                    jj = j if o.ancho > 1 else 0
                    fila.append(o.en(ii, jj) if ii < o.alto and jj < o.ancho else NA)
                else:
                    fila.append(o)
            filas.append(fila)
        return Arreglo(filas)
    k = a_numero(indice)
    if es_error(k):
        return k
    k = int(k)
    return opciones[k - 1] if 1 <= k <= len(opciones) else VALOR


def _texto_fn(fn):
    def envoltura(*a):
        a = [escalar(x) for x in a]
        for x in a:
            if es_error(x):
                return x
        return fn(*a)
    return envoltura


def _left(t, n=1):
    n = int(a_numero(n))
    return a_texto(t)[:n] if n >= 0 else VALOR


def _right(t, n=1):
    n = int(a_numero(n))
    return a_texto(t)[-n:] if n > 0 else ""


def _mid(t, inicio, n):
    inicio, n = int(a_numero(inicio)), int(a_numero(n))
    return a_texto(t)[inicio - 1:inicio - 1 + n] if inicio >= 1 and n >= 0 else VALOR


@_con_falla
def _small(r, k):
    n = sorted(_numeros([r], directos=False))
    k = int(a_numero(k))
    return n[k - 1] if 1 <= k <= len(n) else NUM


@_con_falla
def _large(r, k):
    n = sorted(_numeros([r], directos=False), reverse=True)
    k = int(a_numero(k))
    return n[k - 1] if 1 <= k <= len(n) else NUM


def _round(x, d=0):
    x, d = a_numero(x), int(a_numero(d))
    if es_error(x):
        return x
    m = 10 ** d
    return math.floor(abs(x) * m + 0.5) / m * (1 if x >= 0 else -1)


def _and(*a):
    vals = [v for x in a for v in (_plano(x) if _matriz(x) else [x]) if not (_matriz(x) and (v is None or isinstance(v, str)))]
    for v in vals:
        r = a_logico(v)
        if es_error(r):
            return r
        if not r:
            return False
    return True


def _or(*a):
    for x in a:
        for v in (_plano(x) if _matriz(x) else [x]):
            if _matriz(x) and (v is None or isinstance(v, str)):
                continue
            r = a_logico(v)
            if es_error(r):
                return r
            if r:
                return True
    return False


def _isblank(v):
    if isinstance(v, Rango):
        return v.en(0, 0) is None
    return v is None


def _transpose(m):
    if not _matriz(m):
        return m
    vals = m.valores()
    return Arreglo([list(col) for col in zip(*vals)])


def _filter(m, incluir, si_vacio=None):
    vals = m.valores() if _matriz(m) else [[m]]
    inc = incluir.valores() if _matriz(incluir) else [[incluir]]
    alto, ancho = len(vals), len(vals[0])
    if len(inc) == 1 and len(inc[0]) == ancho and ancho > 1:   # filtra columnas
        cols = [j for j in range(ancho) if a_logico(inc[0][j]) is True]
        filas = [[fila[j] for j in cols] for fila in vals] if cols else []
    else:                                                      # filtra filas
        sel = [i for i in range(alto) if a_logico(inc[i][0] if i < len(inc) else False) is True]
        filas = [vals[i] for i in sel]
    if not filas or not filas[0]:
        return si_vacio if si_vacio is not None else CALC
    return Arreglo(filas)


def _sequence(filas, columnas=1, inicio=1, paso=1):
    filas, columnas = int(a_numero(filas)), int(a_numero(columnas if columnas is not None else 1))
    inicio = a_numero(inicio if inicio is not None else 1)
    paso = a_numero(paso if paso is not None else 1)
    if filas < 1 or columnas < 1:
        return CALC
    return Arreglo([[inicio + (i * columnas + j) * paso for j in range(columnas)] for i in range(filas)])


_FUNCIONES = {
    "SUM": _sum, "AVERAGE": _average, "MIN": _min, "MAX": _max, "COUNT": _count, "COUNTA": _counta,
    "COUNTBLANK": _countblank, "COUNTIF": _countif, "COUNTIFS": _countifs, "VLOOKUP": _vlookup,
    "CHOOSE": _choose, "LEFT": _texto_fn(_left), "RIGHT": _texto_fn(_right), "MID": _texto_fn(_mid),
    "LEN": _texto_fn(lambda t: len(a_texto(t))), "CHAR": _texto_fn(lambda n: chr(int(a_numero(n)))),
    "SMALL": _small, "LARGE": _large, "ROUND": _round, "AND": _and, "OR": _or,
    "NOT": lambda v: (lambda r: r if es_error(r) else not r)(a_logico(v)),
    "ISBLANK": _isblank, "ISERROR": lambda v: es_error(escalar(v)), "ISNUMBER": lambda v: isinstance(
        escalar(v), (int, float)) and not isinstance(escalar(v), bool), "COLUMNS": lambda r: r.ancho if _matriz(r) else 1,
    "ROWS": lambda r: r.alto if _matriz(r) else 1, "TRANSPOSE": _transpose, "FILTER": _filter,
    "SEQUENCE": _sequence, "ABS": lambda x: abs(a_numero(x)),
}


# =============================================================== ejecución con pila amplia
def con_pila_amplia(fn, *args):
    """Ejecuta fn en un hilo con pila grande: las fórmulas encadenadas se calculan en recursión."""
    resultado, falla = [], []

    def correr():
        limite = sys.getrecursionlimit()
        sys.setrecursionlimit(max(limite, 20000))
        try:
            resultado.append(fn(*args))
        except BaseException as e:  # se vuelve a lanzar en el hilo que llamó
            falla.append(e)
        finally:
            sys.setrecursionlimit(limite)
    anterior = threading.stack_size()
    for tamano in (256, 64, 16):  # MB; algunos sistemas no permiten tanto
        try:
            threading.stack_size(tamano * 1024 * 1024)
            break
        except (ValueError, RuntimeError):
            continue
    try:
        hilo = threading.Thread(target=correr)
        hilo.start()
    finally:
        threading.stack_size(anterior)
    hilo.join()
    if falla:
        raise falla[0]
    return resultado[0]


__all__ = ["Libro", "Calculo", "ErrorXl", "es_error", "texto_general", "con_pila_amplia", "get_column_letter"]
