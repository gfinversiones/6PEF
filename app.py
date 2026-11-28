"""
App Streamlit para los modelos PEF.

Ejecutar:   streamlit run app.py

- Elegís el proyecto en la barra lateral (cada .xlsx de la carpeta `proyectos/`).
- La hoja INPUTS se completa a mano (también se puede pegar desde Excel).
- Los resultados se recalculan con las mismas fórmulas del Excel.
"""
from __future__ import annotations

# ======================= MOTOR DE CÁLCULO =======================
"""
Motor de cálculo para los modelos PEF (Excel).

Lee las fórmulas del propio archivo .xlsx y las recalcula en Python,
de modo que la app respeta exactamente la lógica del Excel.
Soporta las funciones que usan los modelos: IF, SUM, OR, AND, ISNUMBER,
PMT, EDATE, NPV, IRR, MIRR, ROUND, COUNTIF, MATCH, TRUE/FALSE y algunas más.
"""

import calendar
import datetime as _dt
import fnmatch
import math
import re
from typing import Any

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

# --------------------------------------------------------------------------
# Valores de error de Excel
# --------------------------------------------------------------------------


class XLErr:
    __slots__ = ("code",)

    def __init__(self, code: str):
        self.code = code

    def __repr__(self):
        return self.code

    def __eq__(self, other):
        return isinstance(other, XLErr) and other.code == self.code

    def __hash__(self):
        return hash(self.code)


DIV0 = XLErr("#DIV/0!")
VALUE = XLErr("#VALUE!")
NA = XLErr("#N/A")
NUM = XLErr("#NUM!")
REF = XLErr("#REF!")
NAME = XLErr("#NAME?")


class Rng:
    """Rango rectangular de valores (filas x columnas)."""

    __slots__ = ("rows",)

    def __init__(self, rows):
        self.rows = rows

    def flat(self):
        for r in self.rows:
            yield from r

    @property
    def shape(self):
        return len(self.rows), (len(self.rows[0]) if self.rows else 0)


# --------------------------------------------------------------------------
# Fechas (serial de Excel, sistema 1900)
# --------------------------------------------------------------------------
_EPOCH = _dt.datetime(1899, 12, 30)


def to_serial(d) -> float:
    if isinstance(d, _dt.datetime):
        delta = d - _EPOCH
    else:  # date
        delta = _dt.datetime(d.year, d.month, d.day) - _EPOCH
    return delta.days + delta.seconds / 86400.0


def from_serial(x: float) -> _dt.datetime:
    return _EPOCH + _dt.timedelta(days=float(x))


# --------------------------------------------------------------------------
# Coerciones y operadores
# --------------------------------------------------------------------------


def _num(v):
    """Convierte a número (para operadores aritméticos). Devuelve XLErr si no se puede."""
    t = type(v)
    if t is float or t is int:
        return v
    if v is None:
        return 0
    if t is bool:
        return int(v)
    if t is XLErr:
        return v
    if t is str:
        s = v.strip()
        if s == "":
            return VALUE
        try:
            return float(s.replace(",", ""))
        except ValueError:
            return VALUE
    if isinstance(v, (_dt.datetime, _dt.date)):
        return to_serial(v)
    if t is Rng:
        r = v.rows
        if len(r) == 1 and len(r[0]) == 1:
            return _num(r[0][0])
        return VALUE
    return VALUE


def _elementwise(fn, a, b):
    """Soporte básico de operaciones matriciales (fórmulas tipo {=MATCH(TRUE, A1:A9>0, 0)})."""
    if type(a) is Rng and type(b) is Rng:
        return Rng([[fn(x, y) for x, y in zip(ra, rb)] for ra, rb in zip(a.rows, b.rows)])
    if type(a) is Rng:
        return Rng([[fn(x, b) for x in r] for r in a.rows])
    return Rng([[fn(a, y) for y in r] for r in b.rows])


def _arith(op):
    def f(a, b):
        if (type(a) is Rng and a.shape != (1, 1)) or (type(b) is Rng and b.shape != (1, 1)):
            return _elementwise(f, a, b)
        x = _num(a)
        if type(x) is XLErr:
            return x
        y = _num(b)
        if type(y) is XLErr:
            return y
        try:
            return op(x, y)
        except ZeroDivisionError:
            return DIV0
        except (OverflowError, ValueError):
            return NUM

    return f


def _pow(x, y):
    r = x ** y
    if isinstance(r, complex):
        raise ValueError
    return r


op_add = _arith(lambda x, y: x + y)
op_sub = _arith(lambda x, y: x - y)
op_mul = _arith(lambda x, y: x * y)
op_div = _arith(lambda x, y: x / y)
op_pow = _arith(_pow)


def op_neg(a):
    if type(a) is Rng:
        return Rng([[op_neg(x) for x in r] for r in a.rows])
    x = _num(a)
    return x if type(x) is XLErr else -x


def op_pos(a):
    return a


def op_pct(a):
    return op_div(a, 100)


def _to_text(v):
    if v is None:
        return ""
    if type(v) is bool:
        return "TRUE" if v else "FALSE"
    if type(v) is float:
        if v.is_integer():
            return str(int(v))
        return repr(v)
    return str(v)


def op_concat(a, b):
    if type(a) is Rng or type(b) is Rng:
        return _elementwise(op_concat, a, b)
    if type(a) is XLErr:
        return a
    if type(b) is XLErr:
        return b
    return _to_text(a) + _to_text(b)


def _type_rank(v):
    t = type(v)
    if t is bool:
        return 2
    if t is str:
        return 1
    return 0


def _cmp(a, b):
    """Comparación estilo Excel: -1, 0, 1 (o XLErr)."""
    if type(a) is XLErr:
        return a
    if type(b) is XLErr:
        return b
    if isinstance(a, (_dt.datetime, _dt.date)):
        a = to_serial(a)
    if isinstance(b, (_dt.datetime, _dt.date)):
        b = to_serial(b)
    # celda vacía se compara como 0, "" o FALSE según el otro operando
    if a is None:
        a = "" if type(b) is str else (False if type(b) is bool else 0)
    if b is None:
        b = "" if type(a) is str else (False if type(a) is bool else 0)
    ra, rb = _type_rank(a), _type_rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if ra == 1:
        a, b = a.lower(), b.lower()
    if a == b:
        return 0
    return -1 if a < b else 1


def _compare(pred):
    def f(a, b):
        if type(a) is Rng or type(b) is Rng:
            return _elementwise(f, a, b)
        c = _cmp(a, b)
        if type(c) is XLErr:
            return c
        return pred(c)

    return f


op_eq = _compare(lambda c: c == 0)
op_ne = _compare(lambda c: c != 0)
op_lt = _compare(lambda c: c < 0)
op_gt = _compare(lambda c: c > 0)
op_le = _compare(lambda c: c <= 0)
op_ge = _compare(lambda c: c >= 0)

BIN_OPS = {
    "+": ("op_add", 30),
    "-": ("op_sub", 30),
    "*": ("op_mul", 40),
    "/": ("op_div", 40),
    "^": ("op_pow", 50),
    "&": ("op_concat", 20),
    "=": ("op_eq", 10),
    "<>": ("op_ne", 10),
    "<": ("op_lt", 10),
    ">": ("op_gt", 10),
    "<=": ("op_le", 10),
    ">=": ("op_ge", 10),
}


def _truth(v):
    if type(v) is Rng:
        v = next(v.flat(), None)
    if type(v) is XLErr:
        return v
    if v is None:
        return False
    if type(v) is str:
        u = v.upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
        return VALUE
    x = _num(v)
    if type(x) is XLErr:
        return x
    return x != 0


# --------------------------------------------------------------------------
# Funciones de Excel
# --------------------------------------------------------------------------


def _args_numbers(args):
    """Números a la manera de SUM/NPV: en rangos se ignoran textos/booleanos/vacíos."""
    out = []
    for a in args:
        if type(a) is Rng:
            for v in a.flat():
                t = type(v)
                if t is XLErr:
                    raise _ErrSignal(v)
                if (t is float or t is int) and t is not bool:
                    out.append(v)
                elif isinstance(v, (_dt.datetime, _dt.date)):
                    out.append(to_serial(v))
        else:
            if type(a) is XLErr:
                raise _ErrSignal(a)
            if a is None:
                continue
            x = _num(a)
            if type(x) is XLErr:
                raise _ErrSignal(x)
            out.append(x)
    return out


class _ErrSignal(Exception):
    def __init__(self, err):
        self.err = err


def _guard(fn):
    def wrapper(*args):
        try:
            return fn(*args)
        except _ErrSignal as e:
            return e.err
        except ZeroDivisionError:
            return DIV0
        except (OverflowError, ValueError):
            return NUM

    wrapper.__name__ = fn.__name__
    return wrapper


def _scalar(v):
    if type(v) is Rng:
        r = v.rows
        if len(r) == 1 and len(r[0]) == 1:
            return r[0][0]
        return VALUE
    return v


def _n(v):
    v = _scalar(v)
    x = _num(v)
    if type(x) is XLErr:
        raise _ErrSignal(x)
    return x


@_guard
def F_SUM(*args):
    return sum(_args_numbers(args))


@_guard
def F_AVERAGE(*args):
    xs = _args_numbers(args)
    if not xs:
        return DIV0
    return sum(xs) / len(xs)


@_guard
def F_MAX(*args):
    xs = _args_numbers(args)
    return max(xs) if xs else 0


@_guard
def F_MIN(*args):
    xs = _args_numbers(args)
    return min(xs) if xs else 0


@_guard
def F_ABS(x):
    return abs(_n(x))


def _logicals(args):
    vals = []
    for a in args:
        if type(a) is Rng:
            for v in a.flat():
                if type(v) is XLErr:
                    raise _ErrSignal(v)
                if type(v) is bool or type(v) in (int, float):
                    vals.append(bool(v))
        else:
            t = _truth(a)
            if type(t) is XLErr:
                raise _ErrSignal(t)
            vals.append(t)
    if not vals:
        raise _ErrSignal(VALUE)
    return vals


@_guard
def F_OR(*args):
    return any(_logicals(args))


@_guard
def F_AND(*args):
    return all(_logicals(args))


@_guard
def F_NOT(x):
    t = _truth(x)
    if type(t) is XLErr:
        return t
    return not t


def F_TRUE():
    return True


def F_FALSE():
    return False


def F_ISNUMBER(v):
    v = _scalar(v)
    return type(v) in (int, float)


def F_ISERROR(v):
    return type(_scalar(v)) is XLErr


def F_ISBLANK(v):
    return _scalar(v) is None


def F_ISTEXT(v):
    return type(_scalar(v)) is str


@_guard
def F_ROUND(x, d=0):
    x = _n(x)
    d = int(_n(d))
    m = 10.0 ** d
    y = abs(x) * m
    r = math.floor(y + 0.5 + 1e-9)
    return math.copysign(r / m, x) if r else 0.0


@_guard
def F_ROUNDUP(x, d=0):
    x, d = _n(x), int(_n(d))
    m = 10.0 ** d
    return math.copysign(math.ceil(abs(x) * m - 1e-9) / m, x)


@_guard
def F_ROUNDDOWN(x, d=0):
    x, d = _n(x), int(_n(d))
    m = 10.0 ** d
    return math.copysign(math.floor(abs(x) * m + 1e-9) / m, x)


@_guard
def F_INT(x):
    return math.floor(_n(x))


@_guard
def F_PMT(rate, nper, pv, fv=0, typ=0):
    rate, nper, pv, fv, typ = _n(rate), _n(nper), _n(pv), _n(fv), _n(typ)
    if rate == 0:
        return -(pv + fv) / nper
    f = (1 + rate) ** nper
    return -(rate * (pv * f + fv)) / ((1 + rate * typ) * (f - 1))


@_guard
def F_EDATE(start, months):
    s = _n(start)
    m = int(_n(months))
    d = from_serial(s)
    total = d.month - 1 + m
    y = d.year + total // 12
    mo = total % 12 + 1
    day = min(d.day, calendar.monthrange(y, mo)[1])
    return float(int(to_serial(_dt.datetime(y, mo, day))))


@_guard
def F_YEAR(x):
    return from_serial(_n(x)).year


@_guard
def F_MONTH(x):
    return from_serial(_n(x)).month


@_guard
def F_DAY(x):
    return from_serial(_n(x)).day


@_guard
def F_DATE(y, m, d):
    y, m, d = int(_n(y)), int(_n(m)), int(_n(d))
    total = m - 1
    y += total // 12
    m = total % 12 + 1
    return float(int(to_serial(_dt.datetime(y, m, 1)))) + d - 1


@_guard
def F_NPV(rate, *values):
    r = _n(rate)
    xs = _args_numbers(values)
    return sum(v / (1 + r) ** (i + 1) for i, v in enumerate(xs))


def _irr(xs, guess=0.1):
    def npv(r):
        return sum(v / (1 + r) ** i for i, v in enumerate(xs))

    def dnpv(r):
        return sum(-i * v / (1 + r) ** (i + 1) for i, v in enumerate(xs))

    r = guess
    for _ in range(100):
        try:
            f = npv(r)
            d = dnpv(r)
        except (ZeroDivisionError, OverflowError):
            break
        if d == 0:
            break
        nr = r - f / d
        if nr <= -1:
            nr = (r - 1) / 2
        if abs(nr - r) < 1e-12:
            return nr
        r = nr
    # Respaldo: bisección
    lo, hi = -0.9999, 10.0
    try:
        flo, fhi = npv(lo), npv(hi)
    except (ZeroDivisionError, OverflowError):
        raise _ErrSignal(NUM)
    if flo * fhi > 0:
        raise _ErrSignal(NUM)
    for _ in range(300):
        mid = (lo + hi) / 2
        fm = npv(mid)
        if flo * fm <= 0:
            hi, fhi = mid, fm
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


@_guard
def F_IRR(values, guess=0.1):
    xs = _args_numbers([values])
    if not (any(v > 0 for v in xs) and any(v < 0 for v in xs)):
        return NUM
    return _irr(xs, _n(guess))


@_guard
def F_MIRR(values, finance_rate, reinvest_rate):
    xs = _args_numbers([values])
    fr, rr = _n(finance_rate), _n(reinvest_rate)
    n = len(xs)
    pos = sum(v / (1 + rr) ** i for i, v in enumerate(xs) if v > 0)
    neg = sum(v / (1 + fr) ** i for i, v in enumerate(xs) if v < 0)
    if pos == 0 or neg == 0:
        return DIV0
    return (-pos * (1 + rr) ** (n - 1) / neg) ** (1 / (n - 1)) - 1


@_guard
def F_COUNTIF(rng, crit):
    crit = _scalar(crit)
    vals = list(rng.flat()) if type(rng) is Rng else [rng]
    if isinstance(crit, str):
        m = re.match(r"^(<=|>=|<>|<|>|=)?(.*)$", crit, re.S)
        op, target = m.group(1) or "=", m.group(2)
        try:
            tnum = float(target)
        except ValueError:
            tnum = None
        cnt = 0
        for v in vals:
            if tnum is not None and type(v) in (int, float):
                c = (v > tnum) - (v < tnum)
            elif type(v) is str and tnum is None:
                if op in ("=", "<>") and any(ch in target for ch in "*?"):
                    ok = fnmatch.fnmatchcase(v.lower(), target.lower())
                    cnt += ok if op == "=" else (not ok)
                    continue
                c = (v.lower() > target.lower()) - (v.lower() < target.lower())
            else:
                if op == "<>":
                    cnt += 1
                continue
            cnt += {"=": c == 0, "<>": c != 0, "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
        return cnt
    return sum(1 for v in vals if type(v) is not XLErr and _cmp(v, crit) == 0)


@_guard
def F_MATCH(lookup, arr, mtype=1):
    lookup = _scalar(lookup)
    vals = list(arr.flat()) if type(arr) is Rng else [arr]
    mtype = _n(mtype)
    if mtype == 0:
        for i, v in enumerate(vals):
            if type(v) is XLErr:
                continue
            if type(v) is type(lookup) or (type(v) in (int, float) and type(lookup) in (int, float)):
                if _cmp(v, lookup) == 0:
                    return i + 1
        return NA
    best = None
    for i, v in enumerate(vals):
        if v is None or type(v) is XLErr:
            continue
        c = _cmp(v, lookup)
        if (mtype > 0 and c <= 0) or (mtype < 0 and c >= 0):
            best = i + 1
        else:
            break
    return best if best is not None else NA


@_guard
def F_LOOKUP(lookup, arr, result=None):
    """Forma vectorial. Devuelve el último valor <= lookup (ignora errores),
    que es como se comporta Excel con el truco LOOKUP(2,1/(cond),rango)."""
    lookup = _scalar(lookup)
    vals = list(arr.flat()) if type(arr) is Rng else [arr]
    res = list(result.flat()) if type(result) is Rng else (vals if result is None else [result])
    idx = None
    for i, v in enumerate(vals):
        if v is None or type(v) is XLErr:
            continue
        c = _cmp(v, lookup)
        if type(c) is not XLErr and c <= 0:
            idx = i
    if idx is None or idx >= len(res):
        return NA
    return res[idx]


def F_IFERROR(v, alt):
    return alt if type(_scalar(v)) is XLErr else v


FUNCTIONS = {
    name[2:]: obj for name, obj in list(globals().items()) if name.startswith("F_") and callable(obj)
}


def _if(cond, then_fn, else_fn):
    t = _truth(cond)
    if type(t) is XLErr:
        return t
    return then_fn() if t else else_fn()


# --------------------------------------------------------------------------
# Parser de fórmulas -> código Python
# --------------------------------------------------------------------------

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def _split_ref(ref: str, current_sheet: str):
    if "!" in ref:
        sh, addr = ref.rsplit("!", 1)
        if sh.startswith("'") and sh.endswith("'"):
            sh = sh[1:-1].replace("''", "'")
    else:
        sh, addr = current_sheet, ref
    return sh, addr


def _parse_cell(addr: str):
    m = _CELL_RE.match(addr)
    if not m:
        raise ValueError(f"Referencia no soportada: {addr}")
    return int(m.group(2)), column_index_from_string(m.group(1).upper())


class FormulaError(Exception):
    pass


class _Parser:
    def __init__(self, formula: str, sheet: str):
        tok = Tokenizer(formula)
        self.toks = [t for t in tok.items if t.type != Token.WSPACE]
        self.i = 0
        self.sheet = sheet
        self.deps: set = set()
        self.ranges: list = []

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else None

    def next(self):
        t = self.toks[self.i]
        self.i += 1
        return t

    def parse(self):
        code = self.expr(0)
        if self.i != len(self.toks):
            raise FormulaError("Tokens sobrantes")
        return code

    def operand(self, t):
        st = t.subtype
        v = t.value
        if st == Token.NUMBER:
            return repr(float(v))
        if st == Token.TEXT:
            return repr(v[1:-1].replace('""', '"'))
        if st == Token.LOGICAL:
            return "True" if v.upper() == "TRUE" else "False"
        if st == Token.ERROR:
            return f"XLErr({v!r})"
        if st == Token.RANGE:
            sh, addr = _split_ref(v, self.sheet)
            if ":" in addr:
                a, b = addr.split(":")
                r1, c1 = _parse_cell(a)
                r2, c2 = _parse_cell(b)
                r1, r2 = min(r1, r2), max(r1, r2)
                c1, c2 = min(c1, c2), max(c1, c2)
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        self.deps.add((sh, r, c))
                return f"R({sh!r},{r1},{c1},{r2},{c2})"
            r, c = _parse_cell(addr)
            self.deps.add((sh, r, c))
            return f"V[({sh!r},{r},{c})]"
        raise FormulaError(f"Operando no soportado: {v}")

    def primary(self):
        t = self.next()
        if t.type == Token.OPERAND:
            return self.operand(t)
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            name = t.value[:-1].upper()
            if name.startswith("_XLFN."):
                name = name[6:]
            args = []
            if not (self.peek().type == Token.FUNC and self.peek().subtype == Token.CLOSE):
                while True:
                    p = self.peek()
                    if p.type == Token.SEP or (p.type == Token.FUNC and p.subtype == Token.CLOSE):
                        args.append("None")  # argumento omitido
                    else:
                        args.append(self.expr(0))
                    p = self.next()
                    if p.type == Token.SEP and p.subtype == Token.ARG:
                        continue
                    if p.type == Token.FUNC and p.subtype == Token.CLOSE:
                        break
                    raise FormulaError("Se esperaba , o )")
            else:
                self.next()
            if name == "IF":
                while len(args) < 3:
                    args.append("False" if len(args) == 2 else "None")
                return f"_if({args[0]}, lambda: {args[1]}, lambda: {args[2]})"
            if name not in FUNCTIONS:
                raise FormulaError(f"Función no soportada: {name}")
            return f"F_{name}({', '.join(args)})"
        if t.type == Token.PAREN and t.subtype == Token.OPEN:
            inner = self.expr(0)
            c = self.next()
            if not (c.type == Token.PAREN and c.subtype == Token.CLOSE):
                raise FormulaError("Falta )")
            return f"({inner})"
        if t.type == Token.OP_PRE:
            operand = self.expr(70)
            return f"op_neg({operand})" if t.value == "-" else f"op_pos({operand})"
        raise FormulaError(f"Token inesperado: {t.value!r}")

    def expr(self, min_bp):
        left = self.primary()
        while True:
            t = self.peek()
            if t is None:
                break
            if t.type == Token.OP_POST and t.value == "%":
                self.next()
                left = f"op_pct({left})"
                continue
            if t.type == Token.OP_IN and t.value in BIN_OPS:
                fn, bp = BIN_OPS[t.value]
                if bp <= min_bp:
                    break
                self.next()
                right = self.expr(bp)
                left = f"{fn}({left}, {right})"
                continue
            break
        return left


# --------------------------------------------------------------------------
# Modelo
# --------------------------------------------------------------------------


class Model:
    """Modelo de un archivo PEF: constantes + fórmulas compiladas en orden topológico."""

    def __init__(self, path: str):
        self.path = path
        wb_f = openpyxl.load_workbook(path, data_only=False)
        wb_v = openpyxl.load_workbook(path, data_only=True)
        self.sheetnames = wb_f.sheetnames
        self.constants: dict = {}  # (sheet,row,col) -> valor
        self.cached: dict = {}  # valores guardados por Excel
        self.formulas: dict = {}  # key -> (texto, code, deps)
        self.errors: dict = {}
        env = {k: v for k, v in globals().items() if k.startswith(("op_", "F_"))}
        env.update({"_if": _if, "XLErr": XLErr})
        self._env = env

        for ws in wb_f.worksheets:
            wsv = wb_v[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None:
                        continue
                    key = (ws.title, c.row, c.column)
                    cv = wsv.cell(row=c.row, column=c.column).value
                    if isinstance(cv, (_dt.datetime, _dt.date)):
                        cv = to_serial(cv)
                    self.cached[key] = cv
                    text = None
                    if isinstance(v, ArrayFormula):
                        text = v.text
                    elif isinstance(v, str) and v.startswith("=") and len(v) > 1:
                        text = v
                    if text is not None:
                        try:
                            p = _Parser(text, ws.title)
                            code = p.parse()
                            self.formulas[key] = (text, code, p.deps)
                        except Exception as e:  # noqa: BLE001
                            self.errors[key] = f"{text} -> {e}"
                            self.constants[key] = cv  # se usa el valor cacheado
                    else:
                        if isinstance(v, (_dt.datetime, _dt.date)):
                            v = to_serial(v)
                        self.constants[key] = v

        self._compile()

    def _compile(self):
        # Orden topológico aproximado (se ignoran ciclos "estáticos": p.ej. PRESTAMO
        # tiene D13<->F13 en ramas excluyentes de un IF, igual que Excel lo resuelve
        # dinámicamente). Lo que quede fuera de orden se evalúa a demanda.
        order = []
        state = {}
        for start in self.formulas:
            if start in state:
                continue
            stack = [(start, iter(self.formulas[start][2]))]
            state[start] = 1
            while stack:
                node, it = stack[-1]
                advanced = False
                for d in it:
                    if d in self.formulas and d not in state:
                        state[d] = 1
                        stack.append((d, iter(self.formulas[d][2])))
                        advanced = True
                        break
                if not advanced:
                    stack.pop()
                    state[node] = 2
                    order.append(node)
        self.order = order
        self.compiled = {}
        for k in order:
            code = self.formulas[k][1]
            self.compiled[k] = eval(f"lambda V, R: {code}", self._env)  # noqa: S307 (código generado)

    # ------------------------------------------------------------------
    def calculate(self, overrides: dict | None = None) -> dict:
        compiled = self.compiled
        evaluating = set()

        class _Vals(dict):
            def __missing__(self, k):
                fn = compiled.get(k)
                if fn is None:
                    return None
                if k in evaluating:
                    raise FormulaError(f"Referencia circular en {k}")
                evaluating.add(k)
                try:
                    val = _run(fn)
                finally:
                    evaluating.discard(k)
                self[k] = val
                return val

        V = _Vals(self.constants)
        if overrides:
            V.update(overrides)

        def R(sh, r1, c1, r2, c2):
            return Rng([[V[(sh, r, c)] for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)])

        def _run(fn):
            try:
                val = fn(V, R)
            except FormulaError:
                val = REF
            except RecursionError:
                val = REF
            except Exception:  # noqa: BLE001
                val = VALUE
            if type(val) is Rng:  # resultado matricial en una sola celda
                val = next(val.flat(), None)
            if val is None:  # =A1 con A1 vacía devuelve 0 en Excel
                val = 0.0
            elif type(val) is int:
                val = float(val)
            return val

        for k in self.order:
            if k not in V:
                V[k] = _run(compiled[k])
        return dict(V)

    def is_formula(self, sheet: str, addr: str) -> bool:
        r, c = _parse_cell(addr)
        return (sheet, r, c) in self.formulas


def key(sheet: str, addr: str):
    r, c = _parse_cell(addr)
    return (sheet, r, c)


def col(c: int) -> str:
    return get_column_letter(c)


# ======================= LÓGICA PEF =======================
"""
Lógica específica de los modelos PEF (independiente de Streamlit).

- Estructura de la hoja INPUTS (qué filas se cargan a mano).
- Parámetros editables de CONTROL.
- Indicadores (TIR, VAN, VAFF/VAE, Payback...).
- Tabla de flujo de fondos.
- Búsqueda de tarifa objetivo.
- Exportación a Excel con los cambios.
"""

import io
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd


INPUTS = "INPUTS"
YEAR_COLS = list(range(2, 22))  # B..U  (20 años)

# --------------------------------------------------------------------------
# Proyectos
# --------------------------------------------------------------------------
_ROMAN = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100}


def _roman_to_int(s: str) -> int | None:
    s = s.upper()
    if not s or any(ch not in _ROMAN for ch in s):
        return None
    total = 0
    for a, b in zip(s, s[1:] + " "):
        v = _ROMAN[a]
        total += -v if b != " " and _ROMAN.get(b, 0) > v else v
    return total


def project_sort_key(name: str):
    m = re.search(r"_([IVXLC]+)$", name, re.I)
    n = _roman_to_int(m.group(1)) if m else None
    return (0, n, name) if n is not None else (1, 0, name)


def list_projects(*folders: Path) -> dict[str, Path]:
    """Busca .xlsx (sin distinguir mayúsculas) en las carpetas dadas y sus subcarpetas.
    Si hay dos archivos con el mismo nombre, gana el de la primera carpeta."""
    files: dict[str, Path] = {}
    for folder in folders:
        if not folder.exists():
            continue
        for p in sorted(folder.rglob("*")):
            if (p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
                    and ".git" not in p.parts and p.stem not in files):
                files[p.stem] = p
    return dict(sorted(files.items(), key=lambda kv: project_sort_key(kv[0])))


REQUIRED_SHEETS = {"INPUTS", "CONTROL", "FLUJO"}


def validate_workbook(data: bytes) -> str | None:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
    except Exception as e:  # noqa: BLE001
        return f"No se pudo abrir el archivo: {e}"
    missing = REQUIRED_SHEETS - set(wb.sheetnames)
    if missing:
        return "Al archivo le faltan las hojas: " + ", ".join(sorted(missing))
    return None


# --------------------------------------------------------------------------
# Hoja INPUTS
# --------------------------------------------------------------------------


@dataclass
class InputGroup:
    name: str
    rows: list[tuple[int, str]] = field(default_factory=list)  # filas editables (fila, etiqueta)
    result_row: int | None = None  # fila calculada del grupo (=Monto*F1*F2)


@dataclass
class InputsLayout:
    years: list[str]
    groups: list[InputGroup]
    totals: list[tuple[int, str]]  # filas de totales (TOTAL OBRAS, TOTAL O&M)


def inputs_layout(m: Model) -> InputsLayout:
    years = []
    for c in YEAR_COLS:
        v = m.constants.get((INPUTS, 2, c))
        years.append(str(v).replace("Año ", "") if v is not None else col(c))

    max_row = max(r for (s, r, _c) in m.constants.keys() | m.formulas.keys() if s == INPUTS)
    groups: list[InputGroup] = []
    totals: list[tuple[int, str]] = []
    current: InputGroup | None = None
    for r in range(4, max_row + 1):
        label = m.constants.get((INPUTS, r, 1))
        label = label.strip() if isinstance(label, str) else None
        is_formula_row = any((INPUTS, r, c) in m.formulas for c in YEAR_COLS)
        has_values = any((INPUTS, r, c) in m.constants for c in YEAR_COLS)
        if is_formula_row:
            if label and label.upper().startswith("TOTAL"):
                totals.append((r, label))
                current = None
            elif current is not None and current.result_row is None:
                current.result_row = r
            continue
        if label:
            current = InputGroup(name=label)
            groups.append(current)
            current.rows.append((r, "Monto ($)"))
        elif current is not None and has_values:
            n = len(current.rows)
            current.rows.append((r, f"Factor {n}"))
    return InputsLayout(years=years, groups=groups, totals=totals)


def group_frame(m: Model, layout: InputsLayout, g: InputGroup, overrides: dict) -> pd.DataFrame:
    """DataFrame editable de un grupo: filas = años, columnas = Monto / Factor 1 / Factor 2."""
    data = {}
    for r, lab in g.rows:
        vals = []
        for c in YEAR_COLS:
            k = (INPUTS, r, c)
            v = overrides.get(k, m.constants.get(k))
            vals.append(float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0)
        data[lab] = vals
    return pd.DataFrame(data, index=pd.Index(layout.years, name="Año"))


def frame_to_overrides(m: Model, g: InputGroup, df: pd.DataFrame) -> dict:
    """Convierte lo editado en overrides (sólo celdas que difieren del archivo)."""
    out = {}
    for r, lab in g.rows:
        if lab not in df.columns:
            continue
        for i, c in enumerate(YEAR_COLS):
            k = (INPUTS, r, c)
            v = df[lab].iloc[i]
            v = 0.0 if v is None or (isinstance(v, float) and v != v) else float(v)
            orig = m.constants.get(k)
            orig = float(orig) if isinstance(orig, (int, float)) and not isinstance(orig, bool) else 0.0
            if abs(v - orig) > 1e-12 * max(1.0, abs(orig)):
                out[k] = v
    return out


def inputs_results_frame(V: dict, layout: InputsLayout) -> pd.DataFrame:
    rows = {}
    for g in layout.groups:
        if g.result_row:
            rows[g.name] = [_num(V.get((INPUTS, g.result_row, c))) for c in YEAR_COLS]
    for r, lab in layout.totals:
        rows[lab] = [_num(V.get((INPUTS, r, c))) for c in YEAR_COLS]
    df = pd.DataFrame(rows, index=layout.years).T
    df["TOTAL"] = df.sum(axis=1)
    return df


# --------------------------------------------------------------------------
# Parámetros de CONTROL
# --------------------------------------------------------------------------


@dataclass
class Param:
    addr: str
    label: str
    kind: str  # money | num | int | pct | select
    options: dict | None = None  # valor -> texto (para select)
    help: str | None = None


PARAM_GROUPS: dict[str, list[Param]] = {
    "Tarifa y tránsito": [
        Param("C24", "Tarifa ($)", "num"),
        Param("C20", "UTEQUIS (tránsito base 2026)", "money"),
        Param("C21", "UTEQUIS peajes adicionales", "money", help="Dejar en 0 si no hay."),
        Param("C36", "Crecimiento anual del tránsito", "pct"),
        Param("C37", "Sensib. nuevos peajes año 2 (2028)", "num"),
        Param("C38", "Sensib. nuevos peajes año 3 (2029)", "num"),
        Param("C39", "Sensib. nuevos peajes año 4 (2030)", "num"),
        Param("C40", "Sensib. nuevos peajes año 5 (2031)", "num"),
    ],
    "Plazo y financiamiento": [
        Param("C12", "Escenario de plazo", "select", {1: "15 años", 2: "20 años"}),
        Param("G21", "Tasa de descuento VAN", "pct"),
        Param("G25", "% deuda sobre Obras + Rep.", "pct"),
        Param("G26", "Tasa del crédito (TNA)", "pct"),
        Param("G28", "Total de cuotas", "int"),
        Param("G29", "Sistema de amortización", "select", {1: "Francés", 2: "Alemán"}),
        Param("G32", "Año de gracia", "select", {"si": "Sí", "NO": "No"}),
        Param("L16", "Variante de amortización (impuestos)", "select",
              {1: "Obras en 20 años y Rep. en 5 años", 2: "Obras y Rep. en 5 años",
               3: "Instantánea (año de ejecución)"}),
    ],
    "Sensibilidades CAPEX / OPEX": [
        Param("C29", "CAPEX · Obras obligatorias", "pct"),
        Param("C30", "CAPEX · Gastos repavimentación", "pct"),
        Param("C32", "OPEX · Conservación y mantenimiento", "pct"),
        Param("C33", "OPEX · Atención al usuario", "pct"),
        Param("C34", "OPEX · Administración", "pct"),
        Param("C35", "OPEX · Explotación", "pct"),
    ],
    "Garantías": [
        Param("G39", "Garantía contrato (CAPEX) · costo", "pct"),
        Param("G40", "Garantía obras (OPEX) · costo", "pct"),
        Param("G50", "Póliza caución obras · costo", "pct"),
        Param("G51", "Póliza caución contrato · costo", "pct"),
    ],
    "Impuestos": [
        Param("C43", "Ingresos Brutos", "pct"),
        Param("C44", "Impuesto a las Ganancias", "pct"),
        Param("C45", "Imp. Débitos y Créditos", "pct"),
        Param("C46", "IVA", "pct"),
        Param("C47", "IVA OPEX", "pct"),
        Param("C48", "IVA Conservación y Mant.", "pct"),
        Param("C49", "IVA Atención al Usuario", "pct"),
        Param("C50", "IVA Administración", "pct"),
        Param("C51", "IVA Explotación", "pct"),
        Param("C52", "IVA CAPEX", "pct"),
        Param("C53", "Impuesto de Sellos", "pct"),
        Param("C54", "Tasas Municipales", "pct"),
        Param("C55", "% inversión considerada gasto", "pct"),
        Param("C56", "% deducción de intereses en IIGG", "pct"),
    ],
}


def available_params(m: Model) -> dict[str, list[Param]]:
    """Sólo los parámetros que en este archivo son constantes (no fórmulas)."""
    out = {}
    for g, ps in PARAM_GROUPS.items():
        ok = [p for p in ps if key("CONTROL", p.addr) in m.constants]
        if ok:
            out[g] = ok
    return out


# --------------------------------------------------------------------------
# Resultados
# --------------------------------------------------------------------------


def _num(v):
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


def cv(V, sheet, addr):
    return V.get(key(sheet, addr))


def kpis(V: dict) -> dict:
    return {
        "TIR nominal (con IVA)": cv(V, "CONTROL", "C2"),
        "TIR modificada": cv(V, "CONTROL", "C3"),
        "VAN": cv(V, "CONTROL", "C4"),
        "VAFF / VAE": cv(V, "CONTROL", "C5"),
        "Payback (años)": cv(V, "CONTROL", "C6"),
        "Tarifa": cv(V, "CONTROL", "C24"),
    }


def checks(V: dict) -> list[tuple[str, str]]:
    out = []
    for r in range(12, 22):
        lab = V.get(("CONTROL", r, 14))
        val = V.get(("CONTROL", r, 15))
        if isinstance(lab, str) and lab.strip():
            out.append((lab.strip(), str(val).strip() if val is not None else ""))
    return out


def composition(V: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    egr = []
    for r in range(12, 19):
        lab = V.get(("CONTROL", r, 5))
        if isinstance(lab, str):
            egr.append((lab.strip(), _num(V.get(("CONTROL", r, 7))), _num(V.get(("CONTROL", r, 6)))))
    ing = []
    for r in range(12, 15):
        lab = V.get(("CONTROL", r, 9))
        if isinstance(lab, str):
            ing.append((lab.strip(), _num(V.get(("CONTROL", r, 12))), _num(V.get(("CONTROL", r, 11)))))
    cols = ["Concepto", "Monto (sin IVA)", "%"]
    return pd.DataFrame(egr, columns=cols), pd.DataFrame(ing, columns=cols)


FLUJO_ROWS = [19, 20, 21, 22, 25, 26, 27, 28, 29, 30, 31, 33, 36, 37, 38, 39, 41, 43, 45, 46]
FLUJO_BOLD = {22, 31, 33, 39, 43, 45, 46}
IMPUESTOS_ROWS = list(range(85, 91))
FLUJO_COLS = list(range(3, 23))  # C..V


def flujo_years(V: dict) -> list[str]:
    out = []
    for c in FLUJO_COLS:
        v = V.get(("FLUJO", 4, c))
        out.append(str(int(v)) if isinstance(v, (int, float)) else col(c))
    return out


def flujo_frame(V: dict, rows=FLUJO_ROWS) -> pd.DataFrame:
    years = flujo_years(V)
    data, idx = [], []
    for r in rows:
        lab = V.get(("FLUJO", r, 2))
        lab = str(lab).strip() if lab is not None else f"Fila {r}"
        vals = [_num(V.get(("FLUJO", r, c))) for c in FLUJO_COLS]
        tot = V.get(("FLUJO", r, 23))
        data.append(vals + [_num(tot) if isinstance(tot, (int, float)) else None])
        idx.append(lab)
    return pd.DataFrame(data, index=idx, columns=years + ["TOTAL"])


def chart_frame(V: dict) -> pd.DataFrame:
    years = flujo_years(V)
    return pd.DataFrame({
        "Año": years,
        "Flujo neto": [_num(V.get(("FLUJO", 45, c))) for c in FLUJO_COLS],
        "Acumulado": [_num(V.get(("FLUJO", 46, c))) for c in FLUJO_COLS],
        "Ingresos": [_num(V.get(("FLUJO", 22, c))) for c in FLUJO_COLS],
        "Egresos": [_num(V.get(("FLUJO", 43, c))) for c in FLUJO_COLS],
    })


# --------------------------------------------------------------------------
# Buscar objetivo: tarifa que lleva VAFF/VAE (u otro indicador) a un valor
# --------------------------------------------------------------------------


def goal_seek(m: Model, overrides: dict, target: float,
              var=("CONTROL", "C24"), out=("CONTROL", "C5"), tol=1e-10, max_iter=60):
    vk, ok = key(*var), key(*out)

    def f(x):
        ov = dict(overrides)
        ov[vk] = x
        y = m.calculate(ov).get(ok)
        if not isinstance(y, (int, float)) or isinstance(y, bool):
            return None
        return y - target

    x0 = overrides.get(vk, m.constants.get(vk)) or 1.0
    x0 = float(x0)
    x1 = x0 * 1.05 if x0 else 1.0
    f0, f1 = f(x0), f(x1)
    for _ in range(max_iter):
        if f0 is None or f1 is None:
            break
        if abs(f1) < tol:
            return x1
        if f1 == f0:
            break
        x2 = x1 - f1 * (x1 - x0) / (f1 - f0)
        if x2 <= 0:
            x2 = x1 / 2
        x0, f0, x1, f1 = x1, f1, x2, f(x2)
    if f1 is not None and abs(f1) < 1e-6:
        return x1
    # Respaldo: bisección en un rango amplio
    lo, hi = 1e-6, max(x0, x1, 1.0) * 100
    flo, fhi = f(lo), f(hi)
    if flo is None or fhi is None or flo * fhi > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = f(mid)
        if fm is None:
            return None
        if abs(fm) < tol:
            return mid
        if flo * fm <= 0:
            hi = mid
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


# --------------------------------------------------------------------------
# Exportar
# --------------------------------------------------------------------------


def export_workbook(path: Path, overrides: dict) -> bytes:
    """Devuelve el .xlsx original con los valores modificados (Excel recalcula al abrir)."""
    wb = openpyxl.load_workbook(path)
    for (sh, r, c), v in overrides.items():
        wb[sh].cell(row=r, column=c).value = v
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:  # noqa: BLE001
        pass
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def is_error(v) -> bool:
    return isinstance(v, XLErr)


# ======================= APP STREAMLIT =======================


from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st


APP_DIR = Path(__file__).parent
PROJECTS_DIR = APP_DIR / "proyectos"
PROJECTS_DIR.mkdir(exist_ok=True)

st.set_page_config(page_title="Proyectos PEF", page_icon="🛣️", layout="wide")

ss = st.session_state
ss.setdefault("ov", {})  # proyecto -> {(hoja, fila, col): valor}
ss.setdefault("ver", {})  # proyecto -> versión (para resetear widgets)
ss.setdefault("snap", {})  # key del editor -> DataFrame base
ss.setdefault("msg", None)


# --------------------------------------------------------------------------
# Formatos (estilo argentino: 1.234.567,89)
# --------------------------------------------------------------------------
def _ar(s: str) -> str:
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_money(x, dec=0):
    if isinstance(x, XLErr) or x is None or isinstance(x, str):
        return "—" if not isinstance(x, str) else x
    return "$ " + _ar(f"{x:,.{dec}f}")


def fmt_millions(x):
    if not isinstance(x, (int, float)) or isinstance(x, bool):
        return "—"
    return "$ " + _ar(f"{x / 1e6:,.0f}") + " M"


def fmt_pct(x, dec=2):
    if not isinstance(x, (int, float)) or isinstance(x, bool):
        return "—"
    return _ar(f"{x * 100:,.{dec}f}") + " %"


def fmt_num(x, dec=0):
    if not isinstance(x, (int, float)) or isinstance(x, bool):
        return "—" if not isinstance(x, str) else x
    return _ar(f"{x:,.{dec}f}")


def _f(x):
    return float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def fmt_payback(x):
    if isinstance(x, str):
        return x
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        return f"{x:.0f} año" + ("" if round(x) == 1 else "s")
    return "—"


# --------------------------------------------------------------------------
# Carga de modelos
# --------------------------------------------------------------------------
@st.cache_resource(show_spinner="Leyendo el modelo de Excel…", max_entries=32)
def load_model(path: str, mtime: float) -> Model:  # mtime invalida la caché si cambia el archivo
    return Model(path)


def get_model(path: Path) -> Model:
    return load_model(str(path), path.stat().st_mtime)




def cb_add():
    up = ss.get("uploader")
    if up is None:
        return
    data = up.getvalue()
    err = validate_workbook(data)
    if err:
        ss["msg"] = ("error", err)
        return
    dest = PROJECTS_DIR / Path(up.name).name
    dest.write_bytes(data)
    ss["proyecto"] = dest.stem
    ss["msg"] = ("success", f"Proyecto **{dest.stem}** agregado.")


projects = list_projects(PROJECTS_DIR, APP_DIR)  # busca en proyectos/ y en todo el repo

# --------------------------------------------------------------------------
# Barra lateral
# --------------------------------------------------------------------------
with st.sidebar:
    st.title("🛣️ Proyectos PEF")
    if not projects:
        st.warning("No se encontró ningún archivo .xlsx en el repositorio. Subí uno abajo.")
    proj = st.selectbox("Proyecto", list(projects.keys()), key="proyecto") if projects else None

    with st.expander("➕ Agregar proyecto (.xlsx)"):
        st.file_uploader("Archivo con la misma estructura (INPUTS, CONTROL, FLUJO…)",
                         type=["xlsx"], key="uploader")
        st.button("Agregar", key="btn_add", on_click=cb_add, disabled=ss.get("uploader") is None)

if proj is None:
    st.stop()

path = projects[proj]
m = get_model(path)
ver = ss["ver"].setdefault(proj, 0)
ov: dict = ss["ov"].setdefault(proj, {})
layout = inputs_layout(m)
params = available_params(m)


# --------------------------------------------------------------------------
# Callbacks (se ejecutan antes de redibujar, así todo queda consistente)
# --------------------------------------------------------------------------
def _editor_key(group_idx: int) -> str:
    return f"ed_{proj}_{group_idx}_{ver}"


def cb_editor(group_idx: int):
    g = layout.groups[group_idx]
    ek = _editor_key(group_idx)
    base = ss["snap"].get(ek)
    if base is None:
        return
    df = base.copy()
    state = ss.get(ek, {})
    for ridx, changes in state.get("edited_rows", {}).items():
        for colname, val in changes.items():
            if colname in df.columns:
                df.iat[int(ridx), df.columns.get_loc(colname)] = 0.0 if val is None else float(val)
    group_keys = {(INPUTS, r, c) for r, _ in g.rows for c in YEAR_COLS}
    for k in list(ov):
        if k in group_keys:
            del ov[k]
    ov.update(frame_to_overrides(m, g, df))


def _param_key(addr: str) -> str:
    return f"p_{proj}_{addr}_{ver}"


def _to_display(p: Param, v):
    if p.kind == "pct":
        return float(v) * 100 if isinstance(v, (int, float)) else 0.0
    if p.kind == "int":
        return int(v) if isinstance(v, (int, float)) else 0
    if p.kind == "select":
        return v
    return float(v) if isinstance(v, (int, float)) else 0.0


def cb_param(p: Param):
    k = key("CONTROL", p.addr)
    v = ss[_param_key(p.addr)]
    if p.kind == "pct":
        v = float(v) / 100
    elif p.kind == "int":
        v = int(v)
    elif p.kind in ("num", "money"):
        v = float(v)
    orig = m.constants.get(k)
    same = (v == orig) or (isinstance(v, float) and isinstance(orig, (int, float))
                           and abs(v - orig) <= 1e-12 * max(1, abs(orig)))
    if same:
        ov.pop(k, None)
    else:
        ov[k] = v


def cb_goal_seek():
    target = ss[f"gs_target_{proj}"] / 100
    x = goal_seek(m, ov, target)
    if x is None:
        ss["msg"] = ("error", "No se encontró una tarifa que lleve VAFF/VAE a ese valor.")
        return
    ov[key("CONTROL", "C24")] = x
    ss[_param_key("C24")] = x
    ss["msg"] = ("success", f"Tarifa ajustada a **{fmt_money(x, 2)}** para VAFF/VAE = {fmt_pct(target)}.")


def cb_export(sig):
    ss.setdefault("export", {})[proj] = (sig, export_workbook(path, ov))


def cb_reset():
    ss["ov"][proj] = {}
    ss["ver"][proj] = ver + 1
    ss["msg"] = ("info", "Se restablecieron los valores del archivo.")


def cb_save():
    data = export_workbook(path, ov)
    path.write_bytes(data)
    ss["ov"][proj] = {}
    ss["ver"][proj] = ver + 1
    ss["msg"] = ("success", f"Cambios guardados en `{path.name}`.")


# --------------------------------------------------------------------------
# Cálculo
# --------------------------------------------------------------------------
V = m.calculate(ov)
V0 = m.calculate({})
K, K0 = kpis(V), kpis(V0)

with st.sidebar:
    st.divider()
    n_mod = len(ov)
    st.caption(f"Archivo: `{path.name}`")
    st.metric("Celdas modificadas", n_mod)
    sig = (proj, path.stat().st_mtime, tuple(sorted(ov.items(), key=lambda kv: kv[0])))
    exp = ss.setdefault("export", {}).get(proj)
    if exp and exp[0] == sig:
        st.download_button("⬇️ Descargar Excel", data=exp[1],
                           file_name=f"{proj}{'_modificado' if n_mod else ''}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")
    else:
        st.button("📦 Preparar Excel con los cambios", on_click=cb_export, args=(sig,))
    st.button("↩️ Restablecer valores del archivo", on_click=cb_reset, disabled=not n_mod)
    with st.popover("💾 Guardar cambios en el archivo", disabled=not n_mod):
        st.write(f"Se sobrescribe `{path.name}` en la carpeta `proyectos/` con los valores actuales.")
        st.caption("En Streamlit Community Cloud el disco no es permanente: "
                   "para conservar los cambios, descargá el Excel y subilo al repositorio.")
        st.button("Confirmar y guardar", on_click=cb_save, type="primary")

# --------------------------------------------------------------------------
# Encabezado + indicadores
# --------------------------------------------------------------------------
st.title(f"Proyecto {proj.replace('_', ' ')}")
if ss["msg"]:
    kind, text = ss["msg"]
    getattr(st, kind)(text)
    ss["msg"] = None


def _delta(name, fmt):
    a, b = K[name], K0[name]
    if not ov or not isinstance(a, (int, float)) or not isinstance(b, (int, float)):
        return None
    d = a - b
    if abs(d) < 1e-12:
        return None
    return fmt(d)


c = st.columns(6)
c[0].metric("TIR nominal (con IVA)", fmt_pct(K["TIR nominal (con IVA)"]),
            _delta("TIR nominal (con IVA)", lambda d: _ar(f"{d * 100:+.2f}") + " pp"))
c[1].metric("TIR modificada", fmt_pct(K["TIR modificada"]),
            _delta("TIR modificada", lambda d: _ar(f"{d * 100:+.2f}") + " pp"))
c[2].metric("VAN", fmt_millions(K["VAN"]), _delta("VAN", lambda d: _ar(f"{d / 1e6:+,.0f}") + " M"))
c[3].metric("VAFF / VAE", fmt_pct(K["VAFF / VAE"]),
            _delta("VAFF / VAE", lambda d: _ar(f"{d * 100:+.2f}") + " pp"))
c[4].metric("Payback", fmt_payback(K["Payback (años)"]),
            _delta("Payback (años)", lambda d: f"{d:+.0f} años"), delta_color="inverse")
c[5].metric("Tarifa", fmt_money(K["Tarifa"], 2), _delta("Tarifa", lambda d: _ar(f"{d:+,.2f}")))
if ov:
    st.caption("Las variaciones se comparan contra los valores guardados en el archivo.")

bad = [(lab, val) for lab, val in checks(V) if "error" in val.lower()]
if bad:
    st.error("Controles del modelo con error: " + ", ".join(lab for lab, _ in bad))

tab_in, tab_hip, tab_res, tab_flujo, tab_cmp = st.tabs(
    ["📝 Inputs (carga manual)", "⚙️ Hipótesis", "📊 Resultados", "💵 Flujo de fondos", "🔀 Comparar proyectos"]
)

# --------------------------------------------------------------------------
# INPUTS
# --------------------------------------------------------------------------
with tab_in:
    st.markdown(
        "Cada rubro se calcula como **Monto × Factor 1 × Factor 2** por año, igual que en la hoja INPUTS. "
        "Hacé doble clic en una celda para editarla; también podés **pegar una columna copiada de Excel**."
    )
    names = [g.name.title() for g in layout.groups]
    sel = st.radio("Rubro", list(range(len(names))), format_func=lambda i: names[i],
                   horizontal=True, key=f"rubro_{proj}")
    g = layout.groups[sel]
    ek = _editor_key(sel)
    if ek not in ss or ek not in ss["snap"]:
        ss["snap"][ek] = group_frame(m, layout, g, ov)
    base_df = ss["snap"][ek]

    cfg = {}
    for _r, lab in g.rows:
        if lab.startswith("Monto"):
            cfg[lab] = st.column_config.NumberColumn(lab, format="localized", step=1.0)
        else:
            cfg[lab] = st.column_config.NumberColumn(lab, format="%.4f", step=0.01)

    left, right = st.columns([3, 2])
    with left:
        st.data_editor(base_df, key=ek, column_config=cfg, num_rows="fixed",
                       on_change=cb_editor, args=(sel,), height=740)
    with right:
        res = inputs_results_frame(V, layout)
        if g.name in res.index:
            serie = res.loc[g.name].drop("TOTAL")
            st.markdown(f"**{g.name.title()} – resultado por año**")
            st.bar_chart(pd.DataFrame({"$": serie.values}, index=serie.index), height=260)
            st.metric(f"Total {g.name.title()}", fmt_money(res.loc[g.name, "TOTAL"]))
        mod_group = [k for k in ov if k[0] == INPUTS and k[1] in {r for r, _ in g.rows}]
        if mod_group:
            st.caption(f"{len(mod_group)} celdas modificadas en este rubro.")

    st.subheader("Resumen de INPUTS (calculado)")
    st.dataframe(res.style.format(fmt_num), height=(len(res) + 1) * 35 + 3)

# --------------------------------------------------------------------------
# HIPÓTESIS (CONTROL)
# --------------------------------------------------------------------------
with tab_hip:
    with st.container(border=True):
        st.markdown("**🎯 Buscar tarifa objetivo** — calcula la tarifa que lleva VAFF/VAE al valor indicado "
                    "(equivale a *Buscar objetivo* de Excel sobre CONTROL!C24).")
        gk = f"gs_target_{proj}"
        if gk not in ss:
            v5 = K0["VAFF / VAE"]
            ss[gk] = round(v5 * 100, 2) if isinstance(v5, (int, float)) else 15.0
        a, b, _ = st.columns([1, 1, 2])
        a.number_input("VAFF / VAE objetivo (%)", key=gk, step=0.5, format="%.2f")
        b.write("")
        b.write("")
        b.button("Calcular tarifa", on_click=cb_goal_seek, type="primary")

    for gname, plist in params.items():
        st.subheader(gname)
        cols = st.columns(4)
        for i, p in enumerate(plist):
            k = key("CONTROL", p.addr)
            wk = _param_key(p.addr)
            cur = ov.get(k, m.constants.get(k))
            label = p.label + (" (%)" if p.kind == "pct" else "")
            changed = k in ov
            with cols[i % 4]:
                if p.kind == "select":
                    opts = dict(p.options)
                    match = next((o for o in opts if str(o).lower() == str(cur).lower()), None)
                    if match is None:
                        opts[cur] = str(cur)
                        match = cur
                    if wk not in ss:
                        ss[wk] = match
                    st.selectbox(label, list(opts.keys()), format_func=lambda o, d=opts: d[o],
                                 key=wk, on_change=cb_param, args=(p,), help=p.help)
                else:
                    if wk not in ss:
                        ss[wk] = _to_display(p, cur)
                    if p.kind == "int":
                        st.number_input(label, key=wk, step=1, on_change=cb_param, args=(p,), help=p.help)
                    else:
                        fmt = {"pct": "%.3f", "money": "%.0f", "num": "%.4f"}[p.kind]
                        step = {"pct": 0.1, "money": 1000.0, "num": 1.0}[p.kind]
                        st.number_input(label, key=wk, step=step, format=fmt,
                                        on_change=cb_param, args=(p,), help=p.help)
                if changed:
                    orig = m.constants.get(k)
                    if p.kind == "pct":
                        orig_txt = fmt_pct(orig, 3)
                    elif p.kind == "select":
                        orig_txt = p.options.get(orig, str(orig))
                    else:
                        orig_txt = fmt_num(orig, 2 if p.kind == "num" else 0)
                    st.caption(f"✏️ modificado · en el archivo: {orig_txt}")

# --------------------------------------------------------------------------
# RESULTADOS
# --------------------------------------------------------------------------
with tab_res:
    cdf = chart_frame(V)
    st.markdown("**Flujo neto anual y acumulado ($)**")
    base = alt.Chart(cdf).encode(x=alt.X("Año:O", title=None))
    bars = base.mark_bar().encode(
        y=alt.Y("Flujo neto:Q", title="$", axis=alt.Axis(format="~s")),
        color=alt.condition("datum['Flujo neto'] >= 0", alt.value("#2e7d32"), alt.value("#c62828")),
        tooltip=[alt.Tooltip("Año:O"), alt.Tooltip("Flujo neto:Q", format=",.0f"),
                 alt.Tooltip("Acumulado:Q", format=",.0f")],
    )
    line = base.mark_line(point=True, color="#1565c0").encode(
        y="Acumulado:Q",
        tooltip=[alt.Tooltip("Año:O"), alt.Tooltip("Acumulado:Q", format=",.0f")],
    )
    st.altair_chart((bars + line).properties(height=380))

    st.markdown("**Ingresos vs. egresos (con IVA)**")
    long = cdf.melt(id_vars="Año", value_vars=["Ingresos", "Egresos"], var_name="Tipo", value_name="Monto")
    st.altair_chart(
        alt.Chart(long).mark_bar().encode(
            x=alt.X("Año:O", title=None), xOffset="Tipo:N",
            y=alt.Y("Monto:Q", title="$", axis=alt.Axis(format="~s")),
            color=alt.Color("Tipo:N", scale=alt.Scale(range=["#1565c0", "#ef6c00"])),
            tooltip=["Año", "Tipo", alt.Tooltip("Monto:Q", format=",.0f")],
        ).properties(height=320)
    )

    egr, ing = composition(V)
    l, r = st.columns(2)
    fmts = {"Monto (sin IVA)": fmt_money, "%": fmt_pct}
    with l:
        st.markdown("**Egresos totales (sin IVA)**")
        st.dataframe(egr.style.format(fmts), hide_index=True)
    with r:
        st.markdown("**Ingresos totales (sin IVA)**")
        st.dataframe(ing.style.format(fmts), hide_index=True)
        st.markdown("**Controles del modelo**")
        for lab, val in checks(V):
            ok = "error" not in val.lower()
            st.write(("✅ " if ok else "❌ ") + f"{lab}: {val}")

# --------------------------------------------------------------------------
# FLUJO DE FONDOS
# --------------------------------------------------------------------------
with tab_flujo:
    unidad = st.radio("Unidades", ["Millones de $", "Pesos"], horizontal=True, key="unidad")
    div = 1e6 if unidad.startswith("Millones") else 1
    fdf = flujo_frame(V)
    show = fdf / div
    bold_labels = {str(V.get(("FLUJO", r, 2))).strip() for r in FLUJO_BOLD}

    def _bold(row):
        css = "font-weight: bold; background-color: rgba(21, 101, 192, 0.10)"
        return [css if row.name in bold_labels else "" for _ in row]

    st.dataframe(show.style.format(lambda x: fmt_num(x) if pd.notna(x) else "").apply(_bold, axis=1),
                 height=(len(show) + 1) * 35 + 3)

    st.markdown("**Detalle de impuestos**")
    idf = flujo_frame(V, IMPUESTOS_ROWS) / div
    st.dataframe(idf.style.format(lambda x: fmt_num(x) if pd.notna(x) else ""),
                 height=(len(idf) + 1) * 35 + 3)

    st.download_button("⬇️ Descargar flujo (CSV)", data=fdf.to_csv(sep=";", decimal=",").encode("utf-8-sig"),
                       file_name=f"flujo_{proj}.csv", mime="text/csv")

# --------------------------------------------------------------------------
# COMPARAR PROYECTOS
# --------------------------------------------------------------------------
with tab_cmp:
    st.caption("Indicadores de cada proyecto con los cambios cargados en esta sesión (✏️ = tiene cambios).")
    rows = []
    for name, p in projects.items():
        try:
            mm = get_model(p)
            o = ss["ov"].get(name, {})
            kk = kpis(mm.calculate(o))
        except Exception as e:  # noqa: BLE001
            st.warning(f"{name}: no se pudo calcular ({e})")
            continue
        van = _f(kk["VAN"])
        rows.append({
            "Proyecto": ("✏️ " if o else "") + name,
            "TIR nominal": _f(kk["TIR nominal (con IVA)"]),
            "TIR modificada": _f(kk["TIR modificada"]),
            "VAN ($ M)": van / 1e6 if van is not None else None,
            "VAFF / VAE": _f(kk["VAFF / VAE"]),
            "Payback": fmt_payback(kk["Payback (años)"]),
            "Tarifa ($)": _f(kk["Tarifa"]),
        })
    cmp = pd.DataFrame(rows)
    if not cmp.empty:
        st.dataframe(
            cmp.style.format({"TIR nominal": fmt_pct, "TIR modificada": fmt_pct, "VAN ($ M)": fmt_num,
                              "VAFF / VAE": fmt_pct, "Tarifa ($)": lambda x: fmt_money(x, 2)}, na_rep="—"),
            hide_index=True,
        )
        metric = st.radio("Gráfico", ["TIR nominal", "VAN ($ M)", "Tarifa ($)"], horizontal=True, key="cmp_metric")
        st.altair_chart(
            alt.Chart(cmp.dropna(subset=[metric])).mark_bar(color="#1565c0").encode(
                x=alt.X("Proyecto:N", sort=None, title=None),
                y=alt.Y(field=metric, type="quantitative",
                        axis=alt.Axis(format="%" if metric == "TIR nominal" else "~s")),
                tooltip=[alt.Tooltip(field="Proyecto", type="nominal"),
                         alt.Tooltip(field=metric, type="quantitative",
                                     format=".2%" if metric == "TIR nominal" else ",.2f")],
            ).properties(height=320)
        )
