"""
Motor de cálculo para los modelos PEF (Excel).

Lee las fórmulas del propio archivo .xlsx y las recalcula en Python,
de modo que la app respeta exactamente la lógica del Excel.
Soporta las funciones que usan los modelos: IF, SUM, OR, AND, ISNUMBER,
PMT, EDATE, NPV, IRR, MIRR, ROUND, COUNTIF, MATCH, TRUE/FALSE y algunas más.
"""
from __future__ import annotations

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
