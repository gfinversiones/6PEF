"""
App Streamlit para los modelos PEF.

Ejecutar:   streamlit run app.py

- Elegís el proyecto en la barra lateral (cada .xlsx de la carpeta `proyectos/`).
- La hoja INPUTS se completa a mano (también se puede pegar desde Excel).
- Los resultados se recalculan con las mismas fórmulas del Excel.
"""
from __future__ import annotations

from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from engine import Model, XLErr, key
import pef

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
    err = pef.validate_workbook(data)
    if err:
        ss["msg"] = ("error", err)
        return
    dest = PROJECTS_DIR / Path(up.name).name
    dest.write_bytes(data)
    ss["proyecto"] = dest.stem
    ss["msg"] = ("success", f"Proyecto **{dest.stem}** agregado.")


projects = pef.list_projects(PROJECTS_DIR, APP_DIR)  # busca en proyectos/ y en todo el repo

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
layout = pef.inputs_layout(m)
params = pef.available_params(m)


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
    group_keys = {(pef.INPUTS, r, c) for r, _ in g.rows for c in pef.YEAR_COLS}
    for k in list(ov):
        if k in group_keys:
            del ov[k]
    ov.update(pef.frame_to_overrides(m, g, df))


def _param_key(addr: str) -> str:
    return f"p_{proj}_{addr}_{ver}"


def _to_display(p: pef.Param, v):
    if p.kind == "pct":
        return float(v) * 100 if isinstance(v, (int, float)) else 0.0
    if p.kind == "int":
        return int(v) if isinstance(v, (int, float)) else 0
    if p.kind == "select":
        return v
    return float(v) if isinstance(v, (int, float)) else 0.0


def cb_param(p: pef.Param):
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
    x = pef.goal_seek(m, ov, target)
    if x is None:
        ss["msg"] = ("error", "No se encontró una tarifa que lleve VAFF/VAE a ese valor.")
        return
    ov[key("CONTROL", "C24")] = x
    ss[_param_key("C24")] = x
    ss["msg"] = ("success", f"Tarifa ajustada a **{fmt_money(x, 2)}** para VAFF/VAE = {fmt_pct(target)}.")


def cb_export(sig):
    ss.setdefault("export", {})[proj] = (sig, pef.export_workbook(path, ov))


def cb_reset():
    ss["ov"][proj] = {}
    ss["ver"][proj] = ver + 1
    ss["msg"] = ("info", "Se restablecieron los valores del archivo.")


def cb_save():
    data = pef.export_workbook(path, ov)
    path.write_bytes(data)
    ss["ov"][proj] = {}
    ss["ver"][proj] = ver + 1
    ss["msg"] = ("success", f"Cambios guardados en `{path.name}`.")


# --------------------------------------------------------------------------
# Cálculo
# --------------------------------------------------------------------------
V = m.calculate(ov)
V0 = m.calculate({})
K, K0 = pef.kpis(V), pef.kpis(V0)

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

bad = [(lab, val) for lab, val in pef.checks(V) if "error" in val.lower()]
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
        ss["snap"][ek] = pef.group_frame(m, layout, g, ov)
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
        res = pef.inputs_results_frame(V, layout)
        if g.name in res.index:
            serie = res.loc[g.name].drop("TOTAL")
            st.markdown(f"**{g.name.title()} – resultado por año**")
            st.bar_chart(pd.DataFrame({"$": serie.values}, index=serie.index), height=260)
            st.metric(f"Total {g.name.title()}", fmt_money(res.loc[g.name, "TOTAL"]))
        mod_group = [k for k in ov if k[0] == pef.INPUTS and k[1] in {r for r, _ in g.rows}]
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
    cdf = pef.chart_frame(V)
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

    egr, ing = pef.composition(V)
    l, r = st.columns(2)
    fmts = {"Monto (sin IVA)": fmt_money, "%": fmt_pct}
    with l:
        st.markdown("**Egresos totales (sin IVA)**")
        st.dataframe(egr.style.format(fmts), hide_index=True)
    with r:
        st.markdown("**Ingresos totales (sin IVA)**")
        st.dataframe(ing.style.format(fmts), hide_index=True)
        st.markdown("**Controles del modelo**")
        for lab, val in pef.checks(V):
            ok = "error" not in val.lower()
            st.write(("✅ " if ok else "❌ ") + f"{lab}: {val}")

# --------------------------------------------------------------------------
# FLUJO DE FONDOS
# --------------------------------------------------------------------------
with tab_flujo:
    unidad = st.radio("Unidades", ["Millones de $", "Pesos"], horizontal=True, key="unidad")
    div = 1e6 if unidad.startswith("Millones") else 1
    fdf = pef.flujo_frame(V)
    show = fdf / div
    bold_labels = {str(V.get(("FLUJO", r, 2))).strip() for r in pef.FLUJO_BOLD}

    def _bold(row):
        css = "font-weight: bold; background-color: rgba(21, 101, 192, 0.10)"
        return [css if row.name in bold_labels else "" for _ in row]

    st.dataframe(show.style.format(lambda x: fmt_num(x) if pd.notna(x) else "").apply(_bold, axis=1),
                 height=(len(show) + 1) * 35 + 3)

    st.markdown("**Detalle de impuestos**")
    idf = pef.flujo_frame(V, pef.IMPUESTOS_ROWS) / div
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
            kk = pef.kpis(mm.calculate(o))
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
