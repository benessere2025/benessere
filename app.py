
import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from datetime import datetime

APP_TITLE = "Açaí Financial Model – Web App"
DEFAULT_XLSX_PATH = "Financial_Model_Acai_Lite.xlsx"
EDITED_XLSX_PATH = "Financial_Model_Acai_Lite_EDITED.xlsx"

# ---------- Utilities
def load_excel(path_or_bytes):
    try:
        xls = pd.ExcelFile(path_or_bytes, engine="openpyxl")
        sheets = {name: xls.parse(name) for name in xls.sheet_names}
        return sheets, None
    except Exception as e:
        return {}, f"Error al leer el Excel: {e}"

def save_excel(sheets_dict, path):
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for name, df in sheets_dict.items():
                df.to_excel(writer, sheet_name=name, index=False)
        return None
    except Exception as e:
        return f"No se pudo guardar el Excel: {e}"

def normalize_key(s: str):
    return "".join(ch.lower() for ch in str(s) if ch.isalnum())

def kv_from_two_col_df(df):
    """
    Intenta interpretar una hoja de 'Assumptions' con 2 columnas tipo [Campo, Valor].
    Si hay más columnas, toma las dos primeras.
    """
    if df.shape[1] < 2:
        return {}
    keys = df.iloc[:, 0].astype(str).tolist()
    vals = df.iloc[:, 1].tolist()
    return {normalize_key(k): v for k, v in zip(keys, vals)}

def read_value(kv, label, default=None):
    return kv.get(normalize_key(label), default)

# ---------- Domain logic
def compute_unit_economics(assumptions_df):
    kv = kv_from_two_col_df(assumptions_df)
    price = read_value(kv, "Price per bowl", np.nan)
    acai = read_value(kv, "Açaí cost per bowl", 0) or read_value(kv, "Acai cost per bowl", 0)
    fruits = read_value(kv, "Fruits cost per bowl", 0)
    granola = read_value(kv, "Granola cost per bowl", 0)
    yogurt = read_value(kv, "Yogurt cost per bowl", 0)
    pack = read_value(kv, "Packaging/others cost per bowl", 0)
    fixed_rent = read_value(kv, "Fixed: Rent/month", 0)
    fixed_salaries = read_value(kv, "Fixed: Salaries/month", 0)
    fixed_util = read_value(kv, "Fixed: Utilities/month", 0)
    fixed_mkt = read_value(kv, "Fixed: Marketing/month", 0)

    v = sum([x if pd.notna(x) else 0 for x in [acai, fruits, granola, yogurt, pack]])
    gm = (price - v) if (pd.notna(price) and pd.notna(v)) else np.nan
    gm_pct = (gm / price) if (pd.notna(gm) and price not in (0, np.nan)) else np.nan

    fixed_total = sum([x if pd.notna(x) else 0 for x in [fixed_rent, fixed_salaries, fixed_util, fixed_mkt]])
    be_units_month = (fixed_total / gm) if (pd.notna(gm) and gm not in (0, np.nan)) else np.nan
    be_units_day = (be_units_month / read_value(kv, "Working days per month", 26)) if pd.notna(be_units_month) else np.nan

    df = pd.DataFrame({
        "Metric": ["Price (P)", "Variable cost per bowl (V)", "Gross margin per unit (P-V)",
                   "Gross margin %", "Fixed costs / month", "Break-even units / month", "Break-even units / day"],
        "Value": [price, v, gm, gm_pct, fixed_total, be_units_month, be_units_day]
    })
    return df

def compute_forecast(assumptions_df, unit_df):
    kv = kv_from_two_col_df(assumptions_df)
    months = list(range(1, 13))
    days = int(read_value(kv, "Working days per month", 26) or 26)
    price = float(read_value(kv, "Price per bowl", 0) or 0)
    start_units = float(read_value(kv, "Starting units per day (Month 1)", 30) or 30)
    growth = float(read_value(kv, "Monthly growth rate", 0.10) or 0.10)

    # V from unit_df
    try:
        v = float(unit_df.loc[unit_df["Metric"].str.contains("Variable cost per bowl", case=False), "Value"].iloc[0])
    except Exception:
        v = 0.0

    rows = []
    units_day = start_units
    for m in months:
        units_month = units_day * days
        revenue = units_month * price
        cogs = units_month * v
        gross_profit = revenue - cogs
        fixed = float(unit_df.loc[unit_df["Metric"].str.contains("Fixed costs", case=False), "Value"].iloc[0]) if "Fixed costs / month" in unit_df["Metric"].values else 0.0
        op_profit = gross_profit - fixed
        rows.append([m, round(units_day,2), days, int(units_month), price, revenue, v, cogs, gross_profit, fixed, op_profit])
        units_day *= (1 + growth)

    df = pd.DataFrame(rows, columns=["Month","Units/day","Working days","Units/month","Price (P)","Revenue","Var cost (V)","COGS","Gross Profit","Fixed Costs","Operating Profit"])
    df["Cumulative Profit"] = df["Operating Profit"].cumsum()
    return df

def to_excel_bytes(sheets):
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
    bio.seek(0)
    return bio

# ---------- App
st.set_page_config(page_title=APP_TITLE, page_icon="🫐", layout="wide")
st.title(APP_TITLE)
st.caption("Carga tu Excel, edita valores y recalcula resultados.")

# File load
uploaded = st.file_uploader("Sube tu Excel (xlsx) o usa el de ejemplo ya cargado en el servidor", type=["xlsx"])

if "sheets" not in st.session_state:
    if uploaded is not None:
        sheets, err = load_excel(uploaded)
    else:
        # intentar con el archivo por defecto
        if os.path.exists(DEFAULT_XLSX_PATH):
            sheets, err = load_excel(DEFAULT_XLSX_PATH)
        else:
            sheets, err = {}, "No se encontró un Excel por defecto. Por favor sube uno."
    st.session_state.sheets = sheets
    st.session_state.load_error = err
    st.session_state.last_saved = None

if st.session_state.load_error:
    st.error(st.session_state.load_error)

if not st.session_state.sheets:
    st.stop()

sheet_names = list(st.session_state.sheets.keys())
choice = st.sidebar.radio("Pestañas del Excel", sheet_names, index=0)

st.sidebar.markdown("### Acciones")
if st.sidebar.button("Recalcular (UnitEconomics & Forecast12M a partir de Assumptions)"):
    assump = st.session_state.sheets.get("Assumptions")
    if assump is None or assump.empty:
        st.warning("No se encontró la hoja 'Assumptions'.")
    else:
        unit = compute_unit_economics(assump)
        st.session_state.sheets["UnitEconomics"] = unit
        forecast = compute_forecast(assump, unit)
        st.session_state.sheets["Forecast12M"] = forecast
        st.success("Recalculado con éxito.")

if st.sidebar.button("Guardar como nuevo Excel"):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = f"Acaí_Model_EDITED_{ts}.xlsx".replace("í","i").replace("á","a")
    err = save_excel(st.session_state.sheets, out_path)
    if err:
        st.error(err)
    else:
        st.session_state.last_saved = out_path
        st.success(f"Guardado: {out_path}")
        with open(out_path, "rb") as f:
            st.download_button("Descargar Excel editado", f, file_name=os.path.basename(out_path), mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# Main view: editable grid
st.subheader(f"Hoja: {choice}")
df = st.session_state.sheets[choice].copy()

# Tip: Convert Index-like first column names to strings to avoid editor issues
df.columns = [str(c) for c in df.columns]

edited = st.data_editor(
    df,
    use_container_width=True,
    num_rows="dynamic",
    key=f"editor_{choice}"
)
# Persist on change
st.session_state.sheets[choice] = edited

# Quick analytics for known sheets
if choice == "UnitEconomics" and not edited.empty:
    try:
        gm_pct = edited.loc[edited["Metric"].str.contains("Gross margin %", case=False), "Value"].iloc[0]
        be_day = edited.loc[edited["Metric"].str.contains("day", case=False), "Value"].iloc[0]
        st.metric("Gross margin %", f"{gm_pct:.1%}" if gm_pct<=1 else f"{gm_pct:.1f}%")
        st.metric("Break-even (bowls/día)", f"{be_day:,.2f}")
    except Exception:
        pass

if choice == "Forecast12M" and not edited.empty:
    import matplotlib.pyplot as plt
    fig = plt.figure()
    plt.plot(edited["Month"], edited["Operating Profit"])
    plt.title("Operating Profit por Mes")
    plt.xlabel("Mes")
    plt.ylabel("Utilidad Operativa (Bs.)")
    st.pyplot(fig)

# Download current sheet as CSV
csv = edited.to_csv(index=False).encode("utf-8")
st.download_button("Descargar esta hoja como CSV", data=csv, file_name=f"{choice}.csv", mime="text/csv")

# Download all as Excel (in-memory)
xlsx_bytes = to_excel_bytes(st.session_state.sheets)
st.download_button("Descargar TODO como Excel", data=xlsx_bytes, file_name="Acaí_Model_CURRENT.xlsx".replace("í","i").replace("á","a"), mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
