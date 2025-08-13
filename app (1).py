
import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO

st.set_page_config(page_title="CAATs Auditor App", layout="wide")

st.title("CAATs Auditor App")
st.caption("Carga primero tus archivos Excel/CSV y luego ejecuta las 5 pruebas")

with st.expander("ℹ️ Instrucciones rápidas"):
    st.markdown(
        """
        **Formatos y campos mínimos (puedes elegir columnas distintas en la interfaz):**
        - **Facturas/Transacciones:** `invoice_id`, `supplier`, `date`, `amount`  
        - **Reportes contables A y B:** `txn_id`, `amount` (ideal: `date`, `account`)  
        - **Logs de actividad:** `timestamp`, `user`  
        - **Horas trabajadas:** `employee_id`, `date`, `overtime_hours` (ideal: `regular_hours`)  
        - **Aprobaciones:** `employee_id`, `date`, `approved_overtime_hours`, `approved`
        """
    )

# --------- Sidebar (parámetros) ---------
st.sidebar.header("Parámetros generales")
currency = st.sidebar.text_input("Moneda (texto)", "USD")
business_start = st.sidebar.time_input("Inicio horario laboral", value=pd.to_datetime("08:00").time())
business_end = st.sidebar.time_input("Fin horario laboral", value=pd.to_datetime("18:00").time())
weekend_days = st.sidebar.multiselect("Días fin de semana", options=list(range(7)), default=[5,6], help="0=Lunes ... 6=Domingo")
recon_tolerance = st.sidebar.number_input("Tolerancia conciliación", min_value=0.0, value=0.02, step=0.01)
zscore_threshold = st.sidebar.number_input("Umbral Z-score (inusuales)", min_value=1.0, value=3.0, step=0.5)
iqr_multiplier = st.sidebar.number_input("Multiplicador IQR", min_value=1.0, value=1.5, step=0.5)

# --------- Carga de datos ---------
st.markdown("## 1) Cargar datos")
col1, col2 = st.columns(2)
with col1:
    invoices_file = st.file_uploader("Facturas / transacciones (.csv / .xlsx)", type=["csv","xlsx"], key="invoices")
with col2:
    logs_file = st.file_uploader("Registros de actividad / logs (.csv / .xlsx)", type=["csv","xlsx"], key="logs")

col3, col4 = st.columns(2)
with col3:
    ledger_a_file = st.file_uploader("Reporte contable A (.csv / .xlsx)", type=["csv","xlsx"], key="ledger_a")
with col4:
    ledger_b_file = st.file_uploader("Reporte contable B (.csv / .xlsx)", type=["csv","xlsx"], key="ledger_b")

col5, col6 = st.columns(2)
with col5:
    timesheets_file = st.file_uploader("Horas trabajadas / nómina (.csv / .xlsx)", type=["csv","xlsx"], key="timesheets")
with col6:
    approvals_file = st.file_uploader("Aprobaciones de horas extra (.csv / .xlsx)", type=["csv","xlsx"], key="approvals")

def _read_csv(f):
    # Intenta con UTF-8 y fallback a latin-1
    try:
        return pd.read_csv(f, encoding="utf-8-sig")
    except Exception:
        f.seek(0)
        return pd.read_csv(f, encoding="latin-1")

def read_any(file):
    if file is None:
        return None
    name = file.name.lower()
    try:
        if name.endswith(".csv"):
            return _read_csv(file)
        elif name.endswith(".xlsx"):
            return pd.read_excel(file, engine="openpyxl")
        else:
            st.error(f"Formato no soportado: {name.split('.')[-1]}. Usa .csv o .xlsx")
            return None
    except Exception as e:
        st.error(f"Error leyendo {file.name}: {e}")
        return None

def to_excel_bytes(df_dict):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter", datetime_format="yyyy-mm-dd", date_format="yyyy-mm-dd") as writer:
        for name, df in df_dict.items():
            sheet = name[:31] if name else "Sheet1"
            df.to_excel(writer, index=False, sheet_name=sheet)
            # Formato básico
            wb = writer.book
            ws = writer.sheets[sheet]
            header_fmt = wb.add_format({"bold": True, "bg_color": "#F2F2F2", "border":1})
            for col_idx, col_name in enumerate(df.columns):
                ws.write(0, col_idx, col_name, header_fmt)
                try:
                    width = max(10, min(40, int(df[col_name].astype(str).str.len().quantile(0.9)) + 2))
                except Exception:
                    width = 15
                ws.set_column(col_idx, col_idx, width)
    return output.getvalue()

def try_parse_datetime(series):
    # Convierte a datetime en sitio seguro; conserva NaT si no se puede
    return pd.to_datetime(series, errors="coerce", utc=False)

st.markdown("---")

# ===================== 1. Duplicados =====================
st.header("🧾 Detección de facturas duplicadas")
df_inv = read_any(invoices_file)
if df_inv is not None:
    # Normaliza campos comunes
    if "date" in df_inv.columns:
        df_inv["date"] = try_parse_datetime(df_inv["date"]).dt.date

    st.dataframe(df_inv.head(50))
    st.subheader("Configurar claves de duplicidad")
    cols = list(df_inv.columns)
    default_keys = [c for c in ["invoice_id","supplier","date","amount"] if c in cols]
    key_cols = st.multiselect("Selecciona columnas clave", options=cols, default=default_keys)

    allow_near = st.checkbox("Permitir tolerancia en monto (± tolerancia de conciliación)", value=False)
    if st.button("Ejecutar detección de duplicados", use_container_width=True):
        df = df_inv.copy()
        keys = key_cols.copy()
        if allow_near and "amount" in df.columns and "amount" in keys:
            # Binning por tolerancia para agrupar montos cercanos
            tol = max(recon_tolerance, 0.01)
            df["_amt_bin"] = (pd.to_numeric(df["amount"], errors="coerce")/tol).round().astype("Int64")
            keys = [("_amt_bin" if k=="amount" else k) for k in keys]

        dup_mask = df.duplicated(subset=keys, keep=False) if len(keys)>0 else pd.Series(False, index=df.index)
        duplicates = df[dup_mask].sort_values(by=key_cols if key_cols else df.columns.tolist())

        st.success(f"Registros potencialmente duplicados: {len(duplicates)}")
        st.dataframe(duplicates)

        xls = to_excel_bytes({"duplicados": duplicates})
        st.download_button("Descargar duplicados (Excel)", data=xls, file_name="duplicados_facturas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube un archivo de facturas/transacciones para analizar duplicados.")

st.markdown("---")

# ===================== 2. Montos inusuales =====================
st.header("📈 Identificación de montos inusuales")
if df_inv is not None:
    cols = list(df_inv.columns)
    amount_candidates = [c for c in ["amount","importe","monto","total"] if c in cols]
    amount_col = st.selectbox("Columna de monto", options=cols, index=cols.index(amount_candidates[0]) if amount_candidates else 0)
    group_col = st.selectbox("Agrupar por (opcional)", options=["<sin agrupación>"] + cols, index=0)
    method = st.radio("Método", ["Z-score", "IQR (Tukey)"], index=0, horizontal=True)

    df_amounts = df_inv.copy()
    df_amounts[amount_col] = pd.to_numeric(df_amounts[amount_col], errors="coerce")

    def flag_outliers(group):
        x = group[amount_col].astype(float)
        if method == "Z-score":
            mu, sigma = x.mean(), x.std(ddof=0)
            if sigma == 0 or np.isnan(sigma):
                return pd.Series(False, index=group.index)
            z = (x - mu) / sigma
            return z.abs() > zscore_threshold
        else:
            q1, q3 = x.quantile(0.25), x.quantile(0.75)
            iqr = q3 - q1
            if iqr == 0 or np.isnan(iqr):
                return pd.Series(False, index=group.index)
            low, high = q1 - iqr_multiplier*iqr, q3 + iqr_multiplier*iqr
            return (x < low) | (x > high)

    if group_col != "<sin agrupación>":
        flags = df_amounts.groupby(group_col, group_keys=False).apply(flag_outliers)
    else:
        flags = flag_outliers(df_amounts)

    unusual = df_amounts[flags]
    st.success(f"Registros con montos inusuales: {len(unusual)}")
    st.dataframe(unusual)

    xls = to_excel_bytes({"montos_inusuales": unusual})
    st.download_button("Descargar montos inusuales (Excel)", data=xls, file_name="montos_inusuales.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube un archivo de facturas/transacciones para analizar montos inusuales.")

st.markdown("---")

# ===================== 3. Conciliación A vs B =====================
st.header("🔁 Conciliación de reportes contables (A vs B)")
df_a = read_any(ledger_a_file)
df_b = read_any(ledger_b_file)

if (df_a is not None) and (df_b is not None):
    st.write("**Vista previa A**"); st.dataframe(df_a.head(30))
    st.write("**Vista previa B**"); st.dataframe(df_b.head(30))

    cols_a, cols_b = list(df_a.columns), list(df_b.columns)
    id_a = st.selectbox("ID/transacción en A", options=cols_a, index=cols_a.index("txn_id") if "txn_id" in cols_a else 0, key="ida")
    id_b = st.selectbox("ID/transacción en B", options=cols_b, index=cols_b.index("txn_id") if "txn_id" in cols_b else 0, key="idb")
    amt_a = st.selectbox("Columna monto en A", options=cols_a, index=cols_a.index("amount") if "amount" in cols_a else 0, key="amta")
    amt_b = st.selectbox("Columna monto en B", options=cols_b, index=cols_b.index("amount") if "amount" in cols_b else 0, key="amtb")

    A = df_a.copy(); B = df_b.copy()
    A["_key"] = A[id_a].astype(str).str.strip()
    B["_key"] = B[id_b].astype(str).str.strip()
    A[amt_a] = pd.to_numeric(A[amt_a], errors="coerce").fillna(0.0)
    B[amt_b] = pd.to_numeric(B[amt_b], errors="coerce").fillna(0.0)

    merged = A.merge(B[["_key", amt_b]], on="_key", how="outer", suffixes=("_A", "_B"), indicator=True)
    merged["diff"] = merged[amt_a].astype(float) - merged[amt_b].astype(float)
    merged["status"] = np.where(merged["_merge"] == "both",
                                np.where(merged["diff"].abs() <= recon_tolerance, "Conciliado", "Diferencia"),
                                np.where(merged["_merge"] == "left_only", "Solo en A", "Solo en B"))
    st.dataframe(merged)

    st.success(f"Conciliados: {(merged['status']=='Conciliado').sum()} | Diferencias: {(merged['status']=='Diferencia').sum()} | Solo en A: {(merged['status']=='Solo en A').sum()} | Solo en B: {(merged['status']=='Solo en B').sum()}")
    xls = to_excel_bytes({
        "conciliacion": merged,
        "solo_en_A": merged[merged["status"]=="Solo en A"],
        "solo_en_B": merged[merged["status"]=="Solo en B"],
        "diferencias": merged[merged["status"]=="Diferencia"],
        "conciliados": merged[merged["status"]=="Conciliado"],
    })
    st.download_button("Descargar conciliación (Excel)", data=xls, file_name="conciliacion_A_vs_B.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube los dos reportes contables A y B para conciliar.")

st.markdown("---")

# ===================== 4. Horarios de registro =====================
st.header("🕒 Revisión de horarios de registro")
df_logs = read_any(logs_file)
if df_logs is not None:
    cols = list(df_logs.columns)
    ts_col = st.selectbox("Columna de timestamp", options=cols, index=cols.index("timestamp") if "timestamp" in cols else 0, key="ts")
    user_col = st.selectbox("Columna de usuario", options=cols, index=cols.index("user") if "user" in cols else 0, key="usr")

    logs = df_logs.copy()
    logs[ts_col] = pd.to_datetime(logs[ts_col], errors="coerce")
    logs = logs.dropna(subset=[ts_col]).copy()
    logs["hour"] = logs[ts_col].dt.time
    logs["weekday"] = logs[ts_col].dt.weekday

    outside_hours = (logs["hour"] < business_start) | (logs["hour"] > business_end) | (logs["weekday"].isin(weekend_days))
    flagged = logs[outside_hours]
    st.success(f"Registros fuera de horario o en fin de semana: {len(flagged)}")
    st.dataframe(flagged)

    xls = to_excel_bytes({"fuera_horario": flagged})
    st.download_button("Descargar registros fuera de horario (Excel)", data=xls, file_name="registros_fuera_horario.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube el archivo de logs para revisar horarios de registro.")

st.markdown("---")

# ===================== 5. Horas extras injustificadas =====================
st.header("⏱️ Revisión de horas extras injustificadas")
df_time = read_any(timesheets_file)
df_app = read_any(approvals_file)

if (df_time is not None) and (df_app is not None):
    cols_t = list(df_time.columns); cols_p = list(df_app.columns)
    emp_t = st.selectbox("Columna empleado (timesheet)", options=cols_t, index=cols_t.index("employee_id") if "employee_id" in cols_t else 0)
    emp_p = st.selectbox("Columna empleado (aprobaciones)", options=cols_p, index=cols_p.index("employee_id") if "employee_id" in cols_p else 0)
    date_t = st.selectbox("Columna fecha (timesheet)", options=cols_t, index=cols_t.index("date") if "date" in cols_t else 0)
    date_p = st.selectbox("Columna fecha (aprobaciones)", options=cols_p, index=cols_p.index("date") if "date" in cols_p else 0)
    ot_t = st.selectbox("Columna horas extra (timesheet)", options=cols_t, index=cols_t.index("overtime_hours") if "overtime_hours" in cols_t else 0)
    ot_p = st.selectbox("Columna horas extra aprobadas", options=cols_p, index=cols_p.index("approved_overtime_hours") if "approved_overtime_hours" in cols_p else 0)
    approved_col = st.selectbox("Columna estado aprobación", options=cols_p, index=cols_p.index("approved") if "approved" in cols_p else 0)

    T = df_time.copy(); P = df_app.copy()
    T[date_t] = pd.to_datetime(T[date_t], errors="coerce")
    P[date_p] = pd.to_datetime(P[date_p], errors="coerce")

    T["_key"] = T[emp_t].astype(str).str.strip() + "||" + T[date_t].dt.strftime("%Y-%m-%d")
    P["_key"] = P[emp_p].astype(str).str.strip() + "||" + P[date_p].dt.strftime("%Y-%m-%d")

    merged = T.merge(P[["_key", ot_p, approved_col]], on="_key", how="left")
    merged[ot_t] = pd.to_numeric(merged[ot_t], errors="coerce").fillna(0.0)
    merged[ot_p] = pd.to_numeric(merged[ot_p], errors="coerce").fillna(0.0)
    merged[approved_col] = merged[approved_col].astype(str).str.lower().isin(["true","1","yes","si","sí"])

    merged["unjustified"] = (merged[ot_t] > 0) & (~merged[approved_col] | (merged[ot_p] < merged[ot_t] - 1e-6))
    unjustified = merged[merged["unjustified"]].copy()

    st.success(f"Registros con horas extra potencialmente injustificadas: {len(unjustified)}")
    st.dataframe(unjustified)

    xls = to_excel_bytes({"horas_extra_injustificadas": unjustified})
    st.download_button("Descargar horas extra injustificadas (Excel)", data=xls, file_name="horas_extra_injustificadas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube timesheets y aprobaciones para revisar horas extra.")

st.markdown("---")
st.caption("© 2025 - CAATs Auditor App | Construido con Streamlit")
