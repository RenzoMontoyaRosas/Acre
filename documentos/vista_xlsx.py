# Vista de un .xlsx como página HTML, solo con Python (openpyxl), para el visor.
#
# Se ve como en Excel: una pestaña por hoja VISIBLE; columnas y filas ocultas fuera; anchos y altos;
# celdas combinadas; letra, rellenos, bordes, alineación (también texto vertical) y formatos de número
# (0, 0.00, 0%, fechas, ";;;" que oculta). Solo se muestra hasta donde hay datos (Excel suele marcar
# rangos enormes con bordes vacíos). El formato condicional ("si pasa X, letra roja") se calcula con
# documentos/formulas.py. La descarga sigue siendo el .xlsx original, intacto.
#
#   xlsx_a_html(bytes)     visor de cualquier .xlsx (valores que guardó Excel)
#   tabla_hoja(...)        una hoja como <table>; la usa también la Medición de Resultados (editable)
import hashlib
import html
import io
import itertools
import re
import warnings
from datetime import date, datetime, timedelta

from openpyxl import load_workbook

from documentos import formulas as fx

# Colores del tema de Office (0 fondo claro, 1 texto oscuro, 2-3, 4-9 énfasis).
_TEMA = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]
_MAX_FILAS, _MAX_COLS = 500, 120


# =============================================================== colores y estilos
def color(c) -> str | None:
    if c is None:
        return None
    try:
        tinte = c.tint or 0
        if c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) >= 6:
            if c.rgb in ("00000000",):
                return None
            base = c.rgb[-6:]
        elif c.type == "theme" and c.theme is not None and c.theme < len(_TEMA):
            base = _TEMA[c.theme]
        elif c.type == "indexed" and c.indexed is not None:
            from openpyxl.styles.colors import COLOR_INDEX
            if c.indexed >= len(COLOR_INDEX) or c.indexed in (64, 65):
                return None
            base = COLOR_INDEX[c.indexed][-6:]
        else:
            return None
        r, g, b = (int(base[i:i + 2], 16) for i in (0, 2, 4))
        if tinte > 0:
            r, g, b = (round(v + (255 - v) * tinte) for v in (r, g, b))
        elif tinte < 0:
            r, g, b = (round(v * (1 + tinte)) for v in (r, g, b))
        return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        return None


def _borde(lado) -> str | None:
    if lado is None or not lado.style:
        return None
    grosor = {"medium": 2, "mediumDashed": 2, "mediumDashDot": 2, "thick": 3, "double": 3}.get(lado.style, 1)
    estilo = ("double" if lado.style == "double" else "dotted" if lado.style in ("dotted", "hair")
              else "dashed" if "ash" in lado.style else "solid")
    return f"{grosor}px {estilo} {color(lado.color) or '#000'}"


def _mas_grueso(a: str | None, b: str | None) -> str | None:
    """De dos bordes del mismo lado compartido, el más grueso (como Excel cuando ambas celdas lo tienen)."""
    if not a or not b:
        return a or b
    return b if int(b.split("px")[0]) > int(a.split("px")[0]) else a


class _Css:
    """CSS de cada estilo de celda (se calcula una vez por estilo)."""

    def __init__(self):
        self.memo = {}

    def de(self, celda) -> dict:
        clave = tuple(celda._style) if getattr(celda, "_style", None) is not None else None
        if clave in self.memo:
            return self.memo[clave]
        css = {}
        f = celda.font
        if f is not None:
            if f.name:
                css["font-family"] = f"'{f.name}',Carlito,Arial,sans-serif"
            if f.sz:
                css["font-size"] = f"{f.sz}pt"
            if f.b:
                css["font-weight"] = "bold"
            if f.i:
                css["font-style"] = "italic"
            if f.u and f.u != "none":
                css["text-decoration"] = "underline"
            c = color(f.color)
            if c and c != "#000000":
                css["color"] = c
        if celda.fill is not None and celda.fill.fill_type == "solid":
            c = color(celda.fill.fgColor)
            if c:
                css["background"] = c
        a = celda.alignment
        if a is not None:
            if a.horizontal in ("center", "centerContinuous", "distributed"):
                css["text-align"] = "center"
            elif a.horizontal in ("right", "left", "justify"):
                css["text-align"] = a.horizontal
            css["vertical-align"] = {"center": "middle", "top": "top", "justify": "middle",
                                     "distributed": "middle"}.get(a.vertical, "bottom")
            if a.wrap_text or a.horizontal in ("justify", "distributed") or a.vertical in ("justify", "distributed"):
                css["white-space"] = "pre-wrap"  # en Excel "justificar" también ajusta el texto a la celda
            if a.indent:
                css["padding-left"] = f"{round(a.indent * 9 + 3)}px"
            if a.text_rotation in (90, 255):
                css["_vertical"] = "1"
        b = celda.border
        if b is not None:
            for lado in ("top", "right", "bottom", "left"):
                v = _borde(getattr(b, lado))
                if v:
                    css["border-" + lado] = v
        self.memo[clave] = css
        return css


# =============================================================== formatos de número
_EPOCA = datetime(1899, 12, 30)
_FECHAS_INTERNAS = {14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 22: "dd/mm/yyyy hh:mm"}


def formatear(v, formato: str) -> str:
    """Valor como lo muestra Excel con ese formato de número."""
    if v is None:
        return ""
    if fx.es_error(v):
        return str(v)
    formato = formato or "General"
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, (datetime, date)) and not _es_fecha(formato):
        v = fx.a_numero(v)
    secciones = _secciones(formato)
    if isinstance(v, str):
        if len(secciones) >= 4:
            return _literal(secciones[3]).replace("@", v) if secciones[3] else ""
        return v
    if isinstance(v, (datetime, date)) or (_es_fecha(formato) and isinstance(v, (int, float))):
        fecha = v if isinstance(v, (datetime, date)) else _EPOCA + timedelta(days=float(v))
        return _fecha(fecha, formato)
    if not isinstance(v, (int, float)):
        return str(v)
    if len(secciones) > 1:
        sec = secciones[0] if v > 0 else secciones[1] if v < 0 else (secciones[2] if len(secciones) > 2 else secciones[0])
        if v < 0 and sec is secciones[1]:
            v = -v
    else:
        sec = secciones[0]
    if sec.strip() == "":
        return ""
    if sec.upper() in ("GENERAL", ""):
        return _general(v)
    if sec == "@":
        return _general(v)
    sec_limpia = re.sub(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]', "", sec)
    pct = "%" in sec_limpia
    if pct:
        v = v * 100
    m = re.search(r"[0#?]+(?:[.,][0#?]+)?", sec_limpia)
    if not m:
        return _literal(sec)
    patron = m.group()
    decimales = len(re.split(r"[.]", patron)[1]) if "." in patron else 0
    miles = "," in sec_limpia.split(".")[0] and "#,##" in sec_limpia
    numero = f"{v:,.{decimales}f}" if miles else f"{v:.{decimales}f}"
    return _literal(sec.replace(patron, "\x00", 1)).replace("\x00", numero)


def _secciones(formato):
    partes, actual, comillas = [], "", False
    for ch in formato:
        if ch == '"':
            comillas = not comillas
        if ch == ";" and not comillas:
            partes.append(actual)
            actual = ""
        else:
            actual += ch
    partes.append(actual)
    return partes


def _literal(sec):
    sec = re.sub(r"\[[^\]]*\]", "", sec)
    sec = re.sub(r"_.|\*.", "", sec)
    sec = re.sub(r'"([^"]*)"', r"\1", sec)
    return re.sub(r"\\(.)", r"\1", sec)


def _general(v) -> str:
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e11:
            return str(int(v))
        texto = f"{v:.10g}"
        return texto
    return str(v)


def _es_fecha(formato) -> bool:
    limpio = re.sub(r'"[^"]*"|\[[^\]]*\]', "", formato or "").lower()
    return bool(re.search(r"(?<![a-z])(d{1,4}|m{1,5}|y{2,4}|h{1,2}|ss)(?![a-z])", limpio)) and "general" not in limpio


def _fecha(f, formato) -> str:
    if isinstance(f, date) and not isinstance(f, datetime):
        f = datetime(f.year, f.month, f.day)
    limpio = re.sub(r'"[^"]*"|\[[^\]]*\]', "", formato).lower()
    if "h" in limpio:
        return f.strftime("%d/%m/%Y %H:%M")
    return f.strftime("%d/%m/%Y")


# =============================================================== formato condicional
_SEMAFORO = ["#E0312B", "#F5C242", "#3EA457"]  # rojo, ámbar, verde (Excel: 3TrafficLights)


class FormatoCondicional:
    """Reglas "expresión" y "valor de celda" de una hoja, calculadas con documentos/formulas.py, y los
    conjuntos de íconos de 3 niveles (semáforo): css()["_icono"] = color del ícono ("" = la celda va sin ícono)."""

    def __init__(self, ws, calc, hoja):
        self.reglas, self.iconos = [], []
        self.calc, self.hoja = calc, hoja
        if calc is None:
            return
        for rango, reglas in ws.conditional_formatting._cf_rules.items():
            zonas = []
            for r in str(rango.sqref).split():
                try:
                    zonas.append(fx._limites(r))
                except Exception:
                    continue
            if not zonas:
                continue
            f0, c0 = zonas[0][0], zonas[0][1]
            for regla in reglas:
                if regla.type == "iconSet" and regla.iconSet is not None and len(regla.iconSet.cfvo or []) == 3:
                    self.iconos.append((zonas, regla.iconSet, {}))
                if regla.type not in ("expression", "cellIs") or not regla.formula:
                    continue
                css = _css_dxf(regla.dxf)
                if not css:
                    continue
                try:
                    arboles = [fx._Lector(fx.relativizar(t, f0, c0)).leer() for t in regla.formula]
                except Exception:
                    continue
                self.reglas.append((regla.priority or 0, zonas, regla.type, regla.operator, arboles, css, f0, c0))
        self.reglas.sort(key=lambda r: r[0])

    def css(self, f, c, valor) -> dict:
        salida = {}
        for zonas, conjunto, limites in self.iconos:
            if any(z[0] <= f <= z[2] and z[1] <= c <= z[3] for z in zonas):
                salida["_icono"] = self._icono(zonas, conjunto, limites, valor)
        for _, zonas, tipo, op, arboles, css, f0, c0 in self.reglas:
            if not any(z[0] <= f <= z[2] and z[1] <= c <= z[3] for z in zonas):
                continue
            try:
                if tipo == "expression":
                    r = fx.a_logico(self.calc.evaluar(arboles[0], self.hoja, f, c))
                    cumple = r is True
                else:
                    if valor is None or fx.es_error(valor):
                        continue
                    vals = [fx.escalar(self.calc.evaluar(a, self.hoja, f, c)) for a in arboles]
                    cumple = _cumple(op, valor, vals)
            except Exception:
                continue
            if cumple:
                for k, v in css.items():
                    salida.setdefault(k, v)
        return salida


    def _icono(self, zonas, conjunto, limites, valor) -> str:
        # Como Excel: sin ícono para lo que no es número (vacío, texto, error).
        if isinstance(valor, bool) or not isinstance(valor, (int, float)):
            return ""
        if "v" not in limites:  # umbrales de la regla (percent = % entre el mínimo y el máximo de la zona)
            nums = [v for z in zonas for ff in range(z[0], z[2] + 1) for cc in range(z[1], z[3] + 1)
                    if isinstance(v := self.calc.valor(self.hoja, ff, cc), (int, float)) and not isinstance(v, bool)]
            menor, mayor = (min(nums), max(nums)) if nums else (0, 0)
            limites["v"] = [menor + (mayor - menor) * float(x.val or 0) / 100 if x.type in ("percent", "percentile")
                            else menor if x.type == "min" else mayor if x.type == "max" else float(x.val or 0)
                            for x in conjunto.cfvo]
        nivel = sum(1 for umbral, x in zip(limites["v"][1:], conjunto.cfvo[1:])
                    if valor > umbral or (valor == umbral and x.gte is not False))
        return _SEMAFORO[2 - nivel if conjunto.reverse else nivel]


def _cumple(op, v, vals):
    cmp = lambda a, o: fx.comparar(v, a, o) is True
    if op == "between":
        return cmp(vals[0], ">=") and cmp(vals[1], "<=")
    if op == "notBetween":
        return not (cmp(vals[0], ">=") and cmp(vals[1], "<="))
    simbolo = {"equal": "=", "notEqual": "<>", "greaterThan": ">", "lessThan": "<",
               "greaterThanOrEqual": ">=", "lessThanOrEqual": "<="}.get(op)
    return bool(simbolo) and cmp(vals[0], simbolo)


def _css_dxf(dxf) -> dict:
    css = {}
    if dxf is None:
        return css
    try:
        if dxf.font is not None:
            c = color(dxf.font.color)
            if c:
                css["color"] = c
            if dxf.font.b:
                css["font-weight"] = "bold"
        if dxf.fill is not None:
            c = color(dxf.fill.bgColor) or color(dxf.fill.fgColor)
            if c:
                css["background"] = c
    except Exception:
        pass
    return css


# =============================================================== dimensiones
def dimensiones(ws):
    """Ancho (px) y oculto de cada columna; alto (px) y oculto de cada fila."""
    base = ws.sheet_format.defaultColWidth or ((ws.sheet_format.baseColWidth or 8) + 0.71)
    anchos, cols_ocultas = {}, set()
    for d in ws.column_dimensions.values():
        if not d.min:
            continue
        for i in range(d.min, (d.max or d.min) + 1):
            if d.hidden:
                cols_ocultas.add(i)
            if d.width:
                anchos[i] = d.width
    ancho_px = lambda i: round(anchos.get(i, base) * 7 + 5)
    alto_def = ws.sheet_format.defaultRowHeight or 15
    altos, filas_ocultas = {}, set()
    for r, d in ws.row_dimensions.items():
        if d.hidden:
            filas_ocultas.add(r)
        if d.ht:
            altos[r] = d.ht
    alto_px = lambda r: round(altos.get(r, alto_def) * 4 / 3)
    return ancho_px, cols_ocultas, alto_px, filas_ocultas


def area_con_datos(ws, valor, filas_ocultas=(), cols_ocultas=(), formatear_fn=None) -> tuple[int, int]:
    """Última fila y columna con algo que se VE (valor o celda combinada con valor)."""
    ult_f = ult_c = 0
    for fila in ws.iter_rows(max_row=min(ws.max_row, _MAX_FILAS), max_col=min(ws.max_column, _MAX_COLS)):
        for celda in fila:
            v = valor(celda.row, celda.column)
            if v in (None, "") or celda.row in filas_ocultas or celda.column in cols_ocultas:
                continue
            if formatear_fn and formatear_fn(v, celda.number_format) == "":
                continue
            ult_f, ult_c = max(ult_f, celda.row), max(ult_c, celda.column)
    for rango in ws.merged_cells.ranges:
        if rango.min_row <= ult_f and rango.min_col <= ult_c:
            ult_f, ult_c = max(ult_f, rango.max_row), max(ult_c, rango.max_col)
    return ult_f, ult_c


# =============================================================== una hoja
def tabla_hoja(ws, valor, *, filas=None, cols=None, editable=None, marcar=None, cf=None, fijar_filas=(),
               fijar_cols=0, estilos=None, fila_estilo=None, anchos=None) -> str:
    """La hoja como <table>. valor(f, c) da lo que se muestra; filas/cols = cuáles se ven (por defecto
    hasta donde hay datos, sin las ocultas); editable(f, c) marca las celdas que llena el docente
    (data-k + class "entrada"); marcar(f, c) pone data-k a las que cambian al recalcular; fijar_filas:
    filas que quedan fijas arriba al bajar (p.ej. los códigos de las capacidades); fijar_cols: hasta qué
    columna queda fija a la izquierda; fila_estilo(f): de qué fila sale el formato de la fila f (por defecto, ella misma);
    anchos: {columna: px} que reemplazan el ancho de la hoja (p.ej. para repartir el de columnas que no se ven)."""
    estilos = estilos or _Css()
    ancho_px, cols_ocultas, alto_px, filas_ocultas = dimensiones(ws)
    if anchos:
        ancho_hoja = ancho_px
        ancho_px = lambda c: anchos.get(c, ancho_hoja(c))
    if filas is None or cols is None:
        ult_f, ult_c = area_con_datos(ws, valor, filas_ocultas, cols_ocultas, formatear)
        if not ult_f:
            return '<p class="vacia">(hoja vacía)</p>'
        filas = filas or [r for r in range(1, ult_f + 1) if r not in filas_ocultas]
        cols = cols or [c for c in range(1, ult_c + 1) if c not in cols_ocultas]
    filas_set, cols_set, fijas = set(filas), set(cols), set(fijar_filas)
    # combinadas: ancla = primera celda visible del rango; tamaño = filas/columnas visibles. Una combinada
    # que tiene filas fijas y filas que se desplazan se parte en tramos (cada tramo fijo o no): el primero
    # lleva el valor y los demás son relleno con el mismo formato, sin borde entre ellos. Así se puede fijar
    # la cabecera sin la fila alta del texto vertical (si no, la combinada entera tendría que quedar fija).
    anclas, tapadas, dueno = {}, set(), {}
    for rango in ws.merged_cells.ranges:
        fv = [r for r in range(rango.min_row, rango.max_row + 1) if r in filas_set]
        cv = [c for c in range(rango.min_col, rango.max_col + 1) if c in cols_set]
        if not fv or not cv:
            continue
        tramos = [list(g) for _, g in itertools.groupby(fv, key=lambda r: r in fijas)]
        for k, tramo in enumerate(tramos):
            anclas[(tramo[0], cv[0])] = (tramo, len(cv), rango, k == 0, k == len(tramos) - 1)
            for r in tramo:
                for c in cv:
                    dueno[(r, c)] = (tramo[0], cv[0])
                    if (r, c) != (tramo[0], cv[0]):
                        tapadas.add((r, c))
    # columnas fijas a la izquierda y filas fijas arriba: posición acumulada
    izquierda, x = {}, 0
    for c in cols:
        if c <= fijar_cols:
            izquierda[c] = x
            x += ancho_px(c)
    arriba, y = {}, 0
    for r in filas:
        if r in fijar_filas:
            arriba[r] = y
            y += alto_px(r)
    sig_f = dict(zip(filas, filas[1:]))
    sig_c = dict(zip(cols, cols[1:]))
    ant_f = dict(zip(filas[1:], filas))
    ant_c = dict(zip(cols[1:], cols))

    # 1) cada celda visible (o ancla de combinada): estilo, bordes propios y si queda fija
    celdas = {}
    for r in filas:
        for c in cols:
            if (r, c) in tapadas:
                continue
            span, origen, alto_celda = "", (r, c), alto_px(r)
            ultima_f, ultima_c = r, c
            ancho_vis = ancho_total = ancho_px(c)
            tramo, primero, ultimo = [r], True, True
            if (r, c) in anclas:
                tramo, nc, rango, primero, ultimo = anclas[(r, c)]
                origen = (rango.min_row, rango.min_col)
                nf = len(tramo)
                span = (f' rowspan="{nf}"' if nf > 1 else "") + (f' colspan="{nc}"' if nc > 1 else "")
                alto_celda = sum(alto_px(rr) for rr in tramo)
                ultima_f, ultima_c = (rango.max_row if ultimo else tramo[-1]), rango.max_col
                rango_cols = range(rango.min_col, rango.max_col + 1)
                ancho_vis = sum(ancho_px(cc) for cc in rango_cols if cc in cols_set)
                ancho_total = sum(ancho_px(cc) for cc in rango_cols if cc not in cols_ocultas)
            celda = ws.cell(fila_estilo(origen[0]), origen[1]) if fila_estilo else ws.cell(*origen)
            css = dict(estilos.de(celda))
            if (r, c) in anclas:  # bordes derecho/abajo de las celdas del borde del rango combinado
                rango = anclas[(r, c)][2]
                for lado, (rr, cc) in (("right", (rango.min_row, rango.max_col)), ("bottom", (rango.max_row, rango.min_col))):
                    v = estilos.de(ws.cell(rr, cc)).get("border-" + lado)
                    if v:
                        css["border-" + lado] = v
            bordes = {lado: css.pop("border-" + lado, None) for lado in ("top", "right", "bottom", "left")}
            if not primero:   # tramo de una combinada partida: sin borde entre tramos
                bordes["top"] = None
            if not ultimo:
                bordes["bottom"] = None
            fila_fija = (all(rr in arriba for rr in tramo) if (r, c) in anclas
                         else r in arriba)
            # combinada que sigue más allá de lo fijo: no se fija
            izquierda_c = None if c in izquierda and ultima_c > fijar_cols else izquierda.get(c)
            ult_vis_f = tramo[-1] if (r, c) in anclas else r
            ult_vis_c = max(cc for cc in range(c, ultima_c + 1) if cc in cols_set)
            celdas[(r, c)] = dict(span=span, origen=origen, alto=alto_celda, css=css, bordes=bordes, formato=celda.number_format,
                                  ancho_vis=ancho_vis, recortada=ancho_vis < ancho_total,
                                  fija_f=fila_fija, fija_c=izquierda_c is not None, izq=izquierda_c,
                                  ult_f=ult_vis_f, ult_c=ult_vis_c, relleno=not primero,
                                  partida=(r, c) in anclas and not (primero and ultimo))

    # 2) cada borde compartido lo dibuja UNA sola celda (el más grueso de los dos lados). Con
    # border-collapse las celdas fijas (sticky) dejan sus bordes atrás al desplazarse: por eso la tabla
    # va con bordes separados y el borde entre lo fijo y lo que se desplaza lo lleva la celda fija.
    vecina = lambda f, c: celdas.get(dueno.get((f, c), (f, c)))
    for (r, c), d in celdas.items():
        arriba_v = vecina(ant_f[r], c) if r in ant_f else None
        izq_v = vecina(r, ant_c[c]) if c in ant_c else None
        abajo_v = vecina(sig_f[d["ult_f"]], c) if d["ult_f"] in sig_f else None
        der_v = vecina(r, sig_c[d["ult_c"]]) if d["ult_c"] in sig_c else None
        propios = d["bordes"]
        final = {}
        if arriba_v is None or not (arriba_v["fija_f"] and not d["fija_f"]):
            final["top"] = _mas_grueso(propios["top"], arriba_v and arriba_v["bordes"]["bottom"])
        if izq_v is None or not (izq_v["fija_c"] and not d["fija_c"]):
            final["left"] = _mas_grueso(propios["left"], izq_v and izq_v["bordes"]["right"])
        if abajo_v is None or (d["fija_f"] and not abajo_v["fija_f"]):
            final["bottom"] = _mas_grueso(propios["bottom"], abajo_v and abajo_v["bordes"]["top"])
        if der_v is None or (d["fija_c"] and not der_v["fija_c"]):
            final["right"] = _mas_grueso(propios["right"], der_v and der_v["bordes"]["left"])
        d["css"].update({"border-" + lado: v for lado, v in final.items() if v})

    # ancho fijo = la suma de las columnas: un texto largo sin ajustar no ensancha la columna (como en Excel)
    partes = [f'<table class="xl" style="width:{sum(ancho_px(c) for c in cols)}px"><colgroup>']
    partes += [f'<col style="width:{ancho_px(c)}px">' for c in cols]
    partes.append("</colgroup>")
    for r in filas:
        clase = ' class="arriba"' if r in arriba else ""  # fila fija arriba (ajustarArriba en SCRIPT_PESTANAS)
        partes.append(f'<tr{clase} style="height:{alto_px(r)}px">')
        for c in cols:
            if (r, c) in tapadas:
                continue
            d = celdas[(r, c)]
            origen, css, izquierda_c, fila_fija = d["origen"], d["css"], d["izq"], d["fija_f"]
            v = None if d["relleno"] else valor(*origen)
            texto = formatear(v, d["formato"])
            if d["partida"]:  # el tramo es más bajo que la combinada: sin los renglones vacíos de relleno
                texto = texto.strip("\n")
            if cf is not None and not d["relleno"]:
                css.update(cf.css(origen[0], origen[1], v))
            if "text-align" not in css and texto:
                if fx.es_error(v) or isinstance(v, bool):
                    css["text-align"] = "center"
                elif isinstance(v, (int, float, datetime, date)):
                    css["text-align"] = "right"
            if izquierda_c is not None or fila_fija:
                css["position"] = "sticky"
                css.setdefault("background", "#fff")
                css["z-index"] = "4" if (izquierda_c is not None and fila_fija) else "3" if fila_fija else "2"
            if izquierda_c is not None:
                css["left"] = f"{izquierda_c}px"
            if fila_fija:
                css["top"] = f"{arriba[r]}px"  # el alto real lo ajusta ajustarArriba (SCRIPT_PESTANAS)
            if fx.es_error(v):
                css["color"] = "#9a9a9a"
            vertical = css.pop("_vertical", None)
            icono = css.pop("_icono", None)
            if d["recortada"] and texto and not vertical and css.get("white-space") != "pre-wrap":
                # combinada de la que aquí no se muestran todas las columnas (p.ej. capacidades sin
                # instrumentos): la letra se achica para que el título entre, en vez de cortarse.
                # shortcut: ancho del texto estimado por cantidad de letras; medirlo de verdad si se queda corto.
                pt = float(re.sub(r"[^\d.]", "", css.get("font-size", "11")) or 11)
                estimado = len(texto) * pt * 4 / 3 * (0.52 if css.get("font-weight") == "bold" else 0.47)
                if estimado > d["ancho_vis"] - 6:
                    css["font-size"] = f"{max(7.0, pt * (d['ancho_vis'] - 6) / estimado):.1f}pt"
            attrs = d["span"]
            clases = []
            if d["relleno"]:
                pass
            elif editable is not None and editable(*origen):
                clases.append("entrada")
                attrs += f' data-k="{origen[0]},{origen[1]}"'
            elif marcar is not None and marcar(*origen):
                attrs += f' data-k="{origen[0]},{origen[1]}"'
            if izquierda_c is not None:
                clases.append("fija")
            if clases:
                attrs += f' class="{" ".join(clases)}"'
            contenido = html.escape(texto)
            if vertical and not d["relleno"]:  # texto vertical: se acomoda en el alto de la fila (como en Excel)
                contenido = f'<div class="vert" style="height:{max(d["alto"] - 4, 10)}px">{contenido}</div>'
            elif icono is not None and (icono or not texto or fx.es_error(v)):  # semáforo a la izquierda (como en
                # Excel); un texto fijo de la zona (p.ej. el título "4 + 5") va sin el espacio del ícono
                contenido = f'<span class="icono" style="color:{icono or "transparent"}"></span><span class="v">{contenido}</span>'
            partes.append(f'<td{attrs} style="{";".join(f"{k}:{w}" for k, w in css.items())}">{contenido}</td>')
        partes.append("</tr>")
    partes.append("</table>")
    return "".join(partes)


CSS_HOJAS = """
  html { background:#fff; height:100%; }
  /* las pestañas quedan arriba y cada hoja se desplaza en su propio recuadro (como en Excel) */
  body { margin:0; height:100%; display:flex; flex-direction:column; overflow:hidden;
         font-family:Calibri,Carlito,Arial,sans-serif; font-size:11pt; color:#000; background:#fff; }
  .pestanas { flex:none; background:#f3f3f3; border-bottom:1px solid #cfcfcf; padding:5px 6px; display:flex;
              flex-wrap:wrap; gap:4px; z-index:5; }
  .pestanas button { border:1px solid #c4c4c4; background:#fff; padding:3px 11px; cursor:pointer; font:12px system-ui,sans-serif;
                     border-radius:3px; color:#222; }
  .pestanas button.activa { background:#217346; color:#fff; border-color:#217346; }
  .hoja { display:none; padding:0 0 40px; }
  .hoja.activa { display:block; flex:1 1 auto; min-height:0; overflow:auto; }
  table.xl { border-collapse:separate; border-spacing:0; table-layout:fixed; margin:10px 12px 0; }
  table.xl td { padding:1px 3px; overflow:hidden; white-space:nowrap; text-overflow:clip; font-size:11pt; line-height:1.2;
                box-sizing:border-box; }
  table.xl td[style*="sticky"] { background-clip:padding-box; }
  table.xl td .vert { writing-mode:vertical-rl; transform:rotate(180deg); white-space:normal;
                      margin:0 auto; text-align:left; overflow:hidden; }
  table.xl td .icono { float:left; width:.8em; height:.8em; margin:.18em 4px 0 0; border-radius:50%; background:currentColor; }
  .vacia { color:#888; font-style:italic; }
"""

SCRIPT_PESTANAS = """
function ver(i) {
  document.querySelectorAll('.hoja').forEach((h, k) => h.classList.toggle('activa', k === i));
  document.querySelectorAll('.pestanas button').forEach((b, k) => b.classList.toggle('activa', k === i));
  window.hojaActiva = i;
  ajustarFijas();
  try { window.dispatchEvent(new CustomEvent('hoja', { detail: i })); } catch (e) {}
}
// Columnas fijas a la izquierda: si ocupan más del 55% del ancho visible (ventana angosta o doble
// columna), solo quedan fijas las primeras que entran; las demás se desplazan con el resto.
function ajustarFijas() {
  const hoja = document.querySelector('.hoja.activa');
  if (!hoja || !hoja.clientWidth) return;  // todavía no se ve (el marco se muestra después de armarse)
  ajustarArriba(hoja);
  if (!hoja._fijas) hoja._fijas = [...hoja.querySelectorAll('td.fija')].map(td =>
    ({ td, izq: parseFloat(td.style.left) || 0, arriba: td.style.top }));
  if (!hoja._fijas.length) return;
  hoja._fijas.forEach(x => { x.ancho = x.td.offsetWidth; });
  const total = Math.max(...hoja._fijas.map(x => x.izq + x.ancho));
  const corte = total <= hoja.clientWidth * 0.55 ? Infinity : hoja.clientWidth * 0.55;
  let ancho = 0;
  hoja._fijas.forEach(x => {
    const fija = x.izq + x.ancho <= corte;
    if (fija) ancho = Math.max(ancho, x.izq + x.ancho);
    x.td.style.left = fija ? x.izq + 'px' : '';
    x.td.style.position = fija || x.arriba ? 'sticky' : '';
    // la esquina (fija arriba y a la izquierda) va encima; si deja de estar fija a la izquierda baja a
    // la capa de la cabecera, para que al desplazarse a la derecha pase por debajo de la esquina
    x.td.style.zIndex = fija && x.arriba ? '4' : x.arriba ? '3' : fija ? '2' : '';
  });
  hoja.style.scrollPaddingLeft = ancho + 'px';  // al moverse con el teclado, la celda no queda tapada
}
addEventListener('resize', ajustarFijas);
// Filas fijas arriba (tr.arriba), como "Inmovilizar paneles" de Excel: la cabecera no se mueve al bajar.
// Cada fila fija va debajo de las anteriores según su alto REAL (puede quedar más alta que en Excel si su
// texto no entra).
function ajustarArriba(hoja) {
  const filas = [...hoja.querySelectorAll('tr')];
  let y = 0, ultima = -1;
  filas.forEach((tr, i) => {
    if (!tr.classList.contains('arriba')) return;
    tr.querySelectorAll('td').forEach(td => { if (td.style.top) td.style.top = y + 'px'; });
    y += tr.offsetHeight;
    ultima = i;
  });
  hoja._datos = ultima < 0 ? null : filas.slice(ultima + 1);  // filas que pasan por debajo de lo fijo
  hoja._altoCab = y;
  hoja.style.scrollPaddingTop = y + 'px';  // al moverse con el teclado, la celda no queda tapada
}
// Al terminar de bajar o subir, la hoja se acomoda de fila en fila como en Excel: ninguna fila queda cortada
// debajo de lo fijo, y la parte de la cabecera que no queda fija (la fila alta del texto vertical) se pasa
// de una vez (bajando, a la primera fila de datos; subiendo, al principio).
function alinearFilas(hoja) {
  const filas = hoja._datos, y = hoja.scrollTop, antes = hoja._yAlineado || 0;
  if (!filas || !filas.length || hoja.scrollHeight - hoja.clientHeight - y < 2) { hoja._yAlineado = y; return; }
  const base = hoja.getBoundingClientRect().top - y + hoja._altoCab;
  const pos = filas.map(tr => tr.getBoundingClientRect().top - base);  // scrollTop que deja esa fila arriba
  let destino;
  if (y > 0 && y < pos[0]) destino = y > antes ? pos[0] : 0;
  else if (y >= pos[0]) destino = pos.reduce((m, p) => Math.abs(p - y) < Math.abs(m - y) ? p : m, pos[0]);
  hoja._yAlineado = destino === undefined ? y : destino;
  if (destino !== undefined && Math.abs(destino - y) >= 1) hoja.scrollTo({ top: destino });
}
document.querySelectorAll('.hoja').forEach(hoja => {
  let reloj = null;
  const fin = () => { clearTimeout(reloj); reloj = null; alinearFilas(hoja); };
  if ('onscrollend' in window) hoja.addEventListener('scrollend', fin);
  else hoja.addEventListener('scroll', () => { clearTimeout(reloj); reloj = setTimeout(fin, 150); }, { passive: true });
});
"""


# =============================================================== visor de cualquier .xlsx
_LIBROS = {}


def libro_calculo(contenido: bytes):
    """El libro leído para el motor de fórmulas (se guarda: leerlo toma ~1 s)."""
    clave = hashlib.sha256(contenido).hexdigest()
    if clave not in _LIBROS:
        if len(_LIBROS) > 4:
            _LIBROS.pop(next(iter(_LIBROS)))
        _LIBROS[clave] = fx.Libro(contenido)
    return _LIBROS[clave]


def xlsx_a_html(contenido: bytes) -> bytes:
    """Bytes de un .xlsx -> página HTML con una pestaña por hoja visible (valores que guardó Excel)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # imágenes .wmf, validaciones, etc. que openpyxl no usa
        wb = load_workbook(io.BytesIO(contenido))
        valores = load_workbook(io.BytesIO(contenido), data_only=True)
    try:
        calc = libro_calculo(contenido).calcular()  # solo para el formato condicional
    except Exception:
        calc = None
    hojas = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
    estilos = _Css()
    cuerpos = []
    for i, ws in enumerate(hojas):
        wv = valores[ws.title]
        valor = lambda f, c, wv=wv: wv.cell(f, c).value
        cf = FormatoCondicional(ws, calc, ws.title) if calc is not None else None
        cuerpos.append(f'<div class="hoja" id="h{i}">{tabla_hoja(ws, valor, cf=cf, estilos=estilos)}</div>')
    return pagina(hojas, "".join(cuerpos)).encode("utf-8")


def pagina(hojas, cuerpos: str, extra_css: str = "", extra_js: str = "", inicial: int = 0) -> str:
    botones = "".join(f'<button type="button" onclick="ver({i})">{html.escape(ws.title)}</button>'
                      for i, ws in enumerate(hojas))
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Vista previa</title>
<style>{CSS_HOJAS}{extra_css}</style></head><body>
<div class="pestanas">{botones}</div>{cuerpos}
<script>{SCRIPT_PESTANAS} ver({inicial});{extra_js}</script>
</body></html>"""
