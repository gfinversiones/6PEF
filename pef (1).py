"""
Lógica específica de los modelos PEF (independiente de Streamlit).

- Estructura de la hoja INPUTS (qué filas se cargan a mano).
- Parámetros editables de CONTROL.
- Indicadores (TIR, VAN, VAFF/VAE, Payback...).
- Tabla de flujo de fondos.
- Búsqueda de tarifa objetivo.
- Exportación a Excel con los cambios.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd

from engine import Model, XLErr, key, col, _parse_cell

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
