# -*- coding: utf-8 -*-
"""
Dashboard de Compras — Reporteador con traza, filtros, tablas y gráficos
Stack: Streamlit + Pandas + Plotly
Autor: ChatGPT
Requisitos: pip install streamlit pandas plotly openpyxl
Ejecutar: streamlit run app_dashboard_compras.py
"""

import re
import io
import zipfile
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px

# ======================= Configuración de página =======================
st.set_page_config(page_title="Dashboard de Compras", page_icon="🛒", layout="wide")
st.title("🛒 Dashboard de Compras — Reporteador")

# ======================= Utilidades =======================
MONTHS_ES = {1:"Enero",2:"Febrero",3:"Marzo",4:"Abril",5:"Mayo",6:"Junio",7:"Julio",8:"Agosto",9:"Septiembre",10:"Octubre",11:"Noviembre",12:"Diciembre"}

def to_number(x):
    """Convierte strings con símbolos y separadores (.,,) a float de forma robusta."""
    if pd.isna(x):
        return np.nan
    if isinstance(x, (int, float, np.number)):
        return float(x)
    s = str(x).strip()
    # quitar símbolos de moneda y espacios
    s = re.sub(r"[^\d,.\-]", "", s)
    if "," in s and "." in s:
        # decidir decimal por último símbolo
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "")
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    else:
        if "," in s and "." not in s:
            s = s.replace(".", "")
            s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return np.nan

def pick_col(df, *names):
    """Devuelve el primer nombre de columna que exista en df (case-insensitive y normalizado)."""
    normalized = {str(c).strip().lower().replace(" ", "_"): c for c in df.columns}
    for nm in names:
        nm_norm = nm.lower().replace(" ", "_")
        if nm_norm in normalized:
            return normalized[nm_norm]
    return None

@st.cache_data(show_spinner=False)
def load_excel(path_or_bytes):
    """Lee Excel (todas las hojas), concatena y devuelve DF + lista de hojas."""
    xls = pd.ExcelFile(path_or_bytes)
    sheets = xls.sheet_names
    frames = []
    for sh in sheets:
        df = pd.read_excel(xls, sheet_name=sh)
        if isinstance(df, pd.DataFrame) and df.shape[1] >= 1 and len(df) > 0:
            df["__sheet__"] = sh
            frames.append(df)
    if not frames:
        raise ValueError("No se encontraron hojas con datos en el Excel.")
    base = pd.concat(frames, ignore_index=True)
    return base, sheets

def engineer(df):
    """Detecta columnas clave y crea campos derivados (_fecha, _total, _año/_mes)."""
    # Picks clave (usando variantes comunes)
    col_fecha = pick_col(df, "FECHA", "fecha", "FECHA_YYYYMMDD", "fecha_yyyymmdd")
    col_total = pick_col(df, "TOTAL", "valor_total", "total")
    col_unit  = pick_col(df, "VALOR_UNITARIO", "valor_unitario", "unitario")
    col_cant  = pick_col(df, "CANTIDAD", "cantidad", "cantidad_recibida")
    col_prov  = pick_col(df, "PROVEEDOR", "proveedor", "nit_proveedor", "razon_social")
    col_item  = pick_col(df, "DESCRIPCION_ARTICULO", "descripcion_articulo", "ITEM", "item", "CODIGO", "codigo")
    col_sede  = pick_col(df, "SEDE", "sede")
    col_clase = pick_col(df, "CLASE", "clase")
    col_cc    = pick_col(df, "CENTRO_COSTO", "centro_costo", "CC", "cc")
    col_estado_oc = pick_col(df, "ESTADO_OC", "estado_oc", "ESTADO", "estado")
    col_oc    = pick_col(df, "ORDEN_DE_COMPRA", "orden_de_compra", "OC", "oc", "NUMERO_OC", "numero_oc")
    col_bod   = pick_col(df, "BODEGA", "bodega", "NOMBRE_BODEGA", "nombre_bodega")

    work = df.copy()

    # Totales
    if col_total and col_total in work.columns:
        work["_total"] = work[col_total].apply(to_number)
    else:
        u = work[col_unit].apply(to_number) if col_unit in work.columns else np.nan
        q = work[col_cant].apply(to_number) if col_cant in work.columns else np.nan
        work["_total"] = u * q

    # Auxiliares numéricos para filtros (cantidad, unitario, subtotal, impuestos)
    col_subt  = pick_col(df, "SUBTOTAL", "subtotal")
    col_impu  = pick_col(df, "IMPUESTOS", "impuestos", "IVA", "iva")

    if col_cant and col_cant in work.columns:
        work["_cantidad_num"] = work[col_cant].apply(to_number)
    else:
        work["_cantidad_num"] = np.nan
    if col_unit and col_unit in work.columns:
        work["_unitario_num"] = work[col_unit].apply(to_number)
    else:
        work["_unitario_num"] = np.nan
    if col_subt and col_subt in work.columns:
        work["_subtotal_num"] = work[col_subt].apply(to_number)
    else:
        work["_subtotal_num"] = np.nan
    if col_impu and col_impu in work.columns:
        work["_impuestos_num"] = work[col_impu].apply(to_number)
    else:
        work["_impuestos_num"] = np.nan

    # Fechas
    if "FECHA_YYYYMMDD" in work.columns:
        dser = pd.to_numeric(work["FECHA_YYYYMMDD"], errors="coerce")
        work["_fecha"] = pd.to_datetime(dser.astype("Int64").astype(str), format="%Y%m%d", errors="coerce")
    elif col_fecha:
        f1 = pd.to_datetime(work[col_fecha], errors="coerce", dayfirst=True)
        f2 = pd.to_datetime(work[col_fecha], errors="coerce")
        work["_fecha"] = f1.fillna(f2)
    else:
        work["_fecha"] = pd.NaT

    work["_año"] = work["_fecha"].dt.year
    work["_mes"] = work["_fecha"].dt.month
    work["_mes_nombre"] = work["_mes"].map(MONTHS_ES)

    cols = {
        "fecha": col_fecha,
        "total": col_total,
        "unitario": col_unit,
        "cantidad": col_cant,
        "proveedor": col_prov,
        "item": col_item,
        "sede": col_sede,
        "clase": col_clase,
        "centro_costo": col_cc,
        "estado_oc": col_estado_oc,
        "orden_compra": col_oc,
        "bodega": col_bod,
        "subtotal": col_subt,
        "impuestos": col_impu
    }
    return work, cols

def apply_filters(df, cols):
    """Sidebar filters según columnas disponibles."""
    st.sidebar.header("🔎 Filtros")
    filtered = df.copy()

    # Rango de fechas
    if df["_fecha"].notna().any():
        min_d = pd.to_datetime(df["_fecha"].min()).date()
        max_d = pd.to_datetime(df["_fecha"].max()).date()
        d_from, d_to = st.sidebar.date_input("Rango de fechas", value=(min_d, max_d))
        if hasattr(d_from, "date"):
            d_from = d_from.date()
        if hasattr(d_to, "date"):
            d_to = d_to.date()
        mask_date = (df["_fecha"].dt.date >= d_from) & (df["_fecha"].dt.date <= d_to)
        filtered = filtered[mask_date]

    # Filtro por Orden de Compra (multiselección)
    col_oc = cols.get("orden_compra")
    if col_oc and col_oc in filtered.columns:
        all_ocs = filtered[col_oc].dropna().astype(str).unique().tolist()
        all_ocs_sorted = sorted(all_ocs, key=lambda x: (len(x), x))[:5000]  # cap de seguridad
        sel_ocs = st.sidebar.multiselect("Orden de Compra (OC)", options=all_ocs_sorted, key="oc_multi")
        if sel_ocs:
            filtered = filtered[filtered[col_oc].astype(str).isin(sel_ocs)]

    # Select filters dinámicos (con keys únicas)
    for key, label in [
        ("bodega", "Bodega"),
        ("sede", "Sede"),
        ("clase", "Clase"),
        ("centro_costo", "Centro de Costo"),
        ("estado_oc", "Estado OC"),
        ("proveedor", "Proveedor"),
    ]:
        col = cols.get(key)
        if col and col in filtered.columns:
            opts = ["(Todos)"] + sorted([str(x) for x in filtered[col].dropna().unique().tolist()])
            val = st.sidebar.selectbox(label, opts, index=0, key=f"sb_{label.replace(' ', '_').lower()}")
            if val != "(Todos)":
                filtered = filtered[filtered[col].astype(str) == val]

    # Texto contiene (Artículo)
    col_item = cols.get("item")
    if col_item and col_item in filtered.columns:
        q = st.sidebar.text_input("Buscar texto en Artículo/Código", "", key="sb_buscar_item")
        if q.strip():
            filtered = filtered[filtered[col_item].astype(str).str.contains(q.strip(), case=False, na=False)]

    # Sliders numéricos
    if filtered["_total"].notna().any():
        min_v, max_v = float(np.nanmin(filtered["_total"])), float(np.nanmax(filtered["_total"]))
        v_from, v_to = st.sidebar.slider("Rango de Total ($)", min_value=0.0, max_value=max_v if max_v>0 else 1.0,
                                         value=(0.0, max_v if max_v>0 else 1.0), key="rng_total")
        filtered = filtered[(filtered["_total"] >= v_from) & (filtered["_total"] <= v_to)]

    if filtered["_cantidad_num"].notna().any():
        q_min, q_max = float(np.nanmin(filtered["_cantidad_num"])), float(np.nanmax(filtered["_cantidad_num"]))
        q_from, q_to = st.sidebar.slider("Rango Cantidad", min_value=0.0, max_value=q_max if q_max>0 else 1.0,
                                         value=(0.0, q_max if q_max>0 else 1.0), key="rng_qty")
        filtered = filtered[(filtered["_cantidad_num"] >= q_from) & (filtered["_cantidad_num"] <= q_to)]

    if filtered["_unitario_num"].notna().any():
        u_min, u_max = float(np.nanmin(filtered["_unitario_num"])), float(np.nanmax(filtered["_unitario_num"]))
        u_from, u_to = st.sidebar.slider("Rango Valor Unitario", min_value=0.0, max_value=u_max if u_max>0 else 1.0,
                                         value=(0.0, u_max if u_max>0 else 1.0), key="rng_unit")
        filtered = filtered[(filtered["_unitario_num"] >= u_from) & (filtered["_unitario_num"] <= u_to)]

    if filtered["_subtotal_num"].notna().any():
        s_min, s_max = float(np.nanmin(filtered["_subtotal_num"])), float(np.nanmax(filtered["_subtotal_num"]))
        s_from, s_to = st.sidebar.slider("Rango Subtotal", min_value=0.0, max_value=s_max if s_max>0 else 1.0,
                                         value=(0.0, s_max if s_max>0 else 1.0), key="rng_subtotal")
        filtered = filtered[(filtered["_subtotal_num"] >= s_from) & (filtered["_subtotal_num"] <= s_to)]

    if filtered["_impuestos_num"].notna().any():
        t_min, t_max = float(np.nanmin(filtered["_impuestos_num"])), float(np.nanmax(filtered["_impuestos_num"]))
        t_from, t_to = st.sidebar.slider("Rango Impuestos", min_value=0.0, max_value=t_max if t_max>0 else 1.0,
                                         value=(0.0, t_max if t_max>0 else 1.0), key="rng_tax")
        filtered = filtered[(filtered["_impuestos_num"] >= t_from) & (filtered["_impuestos_num"] <= t_to)]

    return filtered

def kpi_cards(df):
    """KPIs principales: total compras, #OC, ticket promedio y #proveedores."""
    total = float(np.nansum(df["_total"])) if len(df) else 0.0
    # intentar documento/orden de compra
    doc_col = pick_col(df, "ORDEN_DE_COMPRA", "orden_de_compra", "FACTURA", "documento", "consecutivo")
    n_docs = df[doc_col].nunique() if (doc_col and doc_col in df.columns) else len(df)
    ticket = total / n_docs if n_docs else 0.0
    prov_col = pick_col(df, "PROVEEDOR", "proveedor")
    n_prov = df[prov_col].nunique() if (prov_col and prov_col in df.columns) else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Compras", f"${total:,.0f}")
    c2.metric("# Documentos/OC", f"{n_docs:,}")
    c3.metric("Ticket Promedio", f"${ticket:,.0f}")
    c4.metric("# Proveedores", f"{n_prov:,}")

def bar_with_labels(df, x, y, title, x_title, y_title, topn=None):
    """Barra con etiquetas de datos (texto encima)."""
    data = df.copy()
    if topn:
        data = data.head(topn)
    fig = px.bar(data, x=x, y=y, title=title, text=y)
    fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside", cliponaxis=False)
    fig.update_layout(xaxis_title=x_title, yaxis_title=y_title, uniformtext_minsize=8, uniformtext_mode="show",
                      margin=dict(l=20,r=20,t=60,b=20), height=420)
    st.plotly_chart(fig, use_container_width=True)

def build_summaries(df, cols):
    """Cálculos: por mes (con MoM), top proveedores/productos/bodegas con % participación, PUP."""
    tablas = {}
    total_global = float(np.nansum(df["_total"])) if len(df) else 0.0

    # por mes + variación MoM
    if df["_año"].notna().any() and df["_mes"].notna().any():
        g = (df.groupby(["_año","_mes"], dropna=False)["_total"]
               .sum().reset_index().sort_values(["_año","_mes"]))
        g["Mes"] = g.apply(lambda r: f"{int(r['_año'])}-{int(r['_mes']):02d} ({MONTHS_ES.get(int(r['_mes']), int(r['_mes']))})", axis=1)
        g.rename(columns={"_total":"Total_Compras"}, inplace=True)
        # índice continuo AAAA*12+mes
        g["idx"] = g["_año"]*12 + g["_mes"]
        g = g.sort_values("idx")
        g["Total_Previous"] = g["Total_Compras"].shift(1)
        g["Var_MoM_Abs"] = g["Total_Compras"] - g["Total_Previous"]
        g["Var_MoM_%"] = np.where(g["Total_Previous"].fillna(0) == 0, np.nan, (g["Var_MoM_Abs"] / g["Total_Previous"]) * 100)
        tablas["total_por_mes"] = g[["Mes","Total_Compras","Var_MoM_Abs","Var_MoM_%"]]

    # top proveedores + % participación
    col_prov = cols.get("proveedor")
    if col_prov and col_prov in df.columns:
        gp = (df.groupby(col_prov)["_total"].sum().reset_index().sort_values("_total", ascending=False))
        gp.rename(columns={col_prov:"Proveedor","_total":"Total_Compras"}, inplace=True)
        if total_global > 0:
            gp["%_Participacion"] = (gp["Total_Compras"] / total_global) * 100
        tablas["top_proveedores"] = gp

    # top productos + % participación
    col_item = cols.get("item")
    if col_item and col_item in df.columns:
        gi = (df.groupby(col_item)["_total"].sum().reset_index().sort_values("_total", ascending=False))
        gi.rename(columns={col_item:"Artículo","_total":"Total_Compras"}, inplace=True)
        if total_global > 0:
            gi["%_Participacion"] = (gi["Total_Compras"] / total_global) * 100
        tablas["top_productos"] = gi

    # top bodegas + % participación
    col_bod = cols.get("bodega")
    if col_bod and col_bod in df.columns:
        gb = (df.groupby(col_bod)["_total"].sum().reset_index().sort_values("_total", ascending=False))
        gb.rename(columns={col_bod:"Bodega","_total":"Total_Compras"}, inplace=True)
        if total_global > 0:
            gb["%_Participacion"] = (gb["Total_Compras"] / total_global) * 100
        tablas["top_bodegas"] = gb

    # precio unitario promedio si hay cantidad y unitario
    col_cant = cols.get("cantidad")
    col_unit = cols.get("unitario")
    if col_item and col_cant and col_unit and all([c in df.columns for c in [col_item, col_cant, col_unit]]):
        gi2 = (df.assign(_cant=df[col_cant].apply(to_number),
                         _unit=df[col_unit].apply(to_number))
                 .groupby(col_item)
                 .agg(Total_Compras=("_total","sum"),
                      Unidades=("_cant","sum"),
                      Precio_Unitario_Prom=("_unit","mean"))
                 .reset_index()
               )
        gi2.rename(columns={col_item:"Artículo"}, inplace=True)
        tablas["precio_unitario_promedio"] = gi2.sort_values("Total_Compras", ascending=False)

    return tablas

def export_excel_and_zip(original_df, df, tablas, meta_cols):
    """Exporta un Excel con Resumen + Traza + tablas, y ZIP con Excel + CSV de tablas."""
    # Excel
    out_xlsx = io.BytesIO()
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        meta = {
            "fecha_export": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "filas_totales": len(original_df),
            "filas_filtradas": len(df),
            **meta_cols
        }
        pd.DataFrame([meta]).to_excel(writer, sheet_name="Resumen", index=False)
        # Traza (máx 10k filas)
        original_df.head(10000).to_excel(writer, sheet_name="Traza_Base", index=False)
        for name, t in tablas.items():
            t.to_excel(writer, sheet_name=name[:31], index=False)
    out_xlsx.seek(0)

    # ZIP (Excel + CSV de tablas)
    out_zip = io.BytesIO()
    with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Reporte_Compras_Dashboard.xlsx", out_xlsx.getvalue())
        for name, t in tablas.items():
            zf.writestr(f"{name}.csv", t.to_csv(index=False).encode("utf-8"))
    out_zip.seek(0)
    return out_xlsx, out_zip

# ======================= UI: carga =======================
st.sidebar.subheader("📂 Fuente de datos")
up = st.sidebar.file_uploader("Cargar Excel de compras (.xlsx)", type=["xlsx"])
default_path = Path("Informes de compras semestre_19-06-2025.xlsx")
source = up if up else (default_path if default_path.exists() else None)

if source is None:
    st.info("Carga un Excel de compras (.xlsx) en la barra lateral para iniciar.")
    st.stop()

# ======================= Pipeline =======================
base, sheets = load_excel(source)
df, cols = engineer(base)

# ======================= Filtros =======================
flt = apply_filters(df, cols)

# ======================= KPIs =======================
kpi_cards(flt)

# ======================= Gráficos y tablas =======================
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📅 Compras por mes",
    "🏢 Proveedores",
    "📦 Artículos",
    "🏬 Bodegas",
    "🏭 Desglose Sede → Proveedor → Artículo",
    "🧾 Traza / Datos"
])

with tab1:
    tablas = build_summaries(flt, cols)
    if "total_por_mes" in tablas and len(tablas["total_por_mes"]):
        bar_with_labels(tablas["total_por_mes"], "Mes", "Total_Compras",
                        "Compras por Mes", "Mes", "Total")
        st.dataframe(tablas["total_por_mes"], use_container_width=True)
    else:
        st.warning("No hay datos suficientes para 'Compras por Mes'.")

with tab2:
    tablas = build_summaries(flt, cols)
    if "top_proveedores" in tablas and len(tablas["top_proveedores"]):
        view = tablas["top_proveedores"].copy()
        if "%_Participacion" in view.columns:
            view["%_Participacion"] = view["%_Participacion"].round(2)
        bar_with_labels(view.head(15), "Proveedor", "Total_Compras",
                        "Top Proveedores (por total de compra)", "Proveedor", "Total")
        st.dataframe(view, use_container_width=True)
    else:
        st.warning("No hay datos suficientes para 'Top Proveedores'.")

with tab3:
    tablas = build_summaries(flt, cols)
    if "top_productos" in tablas and len(tablas["top_productos"]):
        view = tablas["top_productos"].copy()
        if "%_Participacion" in view.columns:
            view["%_Participacion"] = view["%_Participacion"].round(2)
        bar_with_labels(view.head(15), "Artículo", "Total_Compras",
                        "Top Artículos (por total de compra)", "Artículo", "Total")
        st.dataframe(view, use_container_width=True)
    else:
        st.warning("No hay datos suficientes para 'Top Artículos'.")

with tab4:
    tablas = build_summaries(flt, cols)
    if "top_bodegas" in tablas and len(tablas["top_bodegas"]):
        view = tablas["top_bodegas"].copy()
        if "%_Participacion" in view.columns:
            view["%_Participacion"] = view["%_Participacion"].round(2)
        bar_with_labels(view.head(15), "Bodega", "Total_Compras",
                        "Top Bodegas (por total de compra)", "Bodega", "Total")
        st.dataframe(view, use_container_width=True)
    else:
        st.warning("No hay datos suficientes para 'Top Bodegas'.")

with tab5:
    st.subheader("Desglose jerárquico")
    col_sede = cols.get("sede")
    col_prov = cols.get("proveedor")
    col_item = cols.get("item")
    if not all([col_sede, col_prov, col_item]):
        st.info("Se requieren columnas de **Sede**, **Proveedor** y **Artículo** para el desglose.")
    else:
        sel_sede = st.selectbox("Sede", ["(Todas)"] + sorted([str(x) for x in flt[col_sede].dropna().unique().tolist()]), key="desg_sede")
        sub = flt if sel_sede == "(Todas)" else flt[flt[col_sede].astype(str) == sel_sede]
        proveedores = ["(Todos)"] + sorted([str(x) for x in sub[col_prov].dropna().unique().tolist()])
        sel_prov = st.selectbox("Proveedor", proveedores, key="desg_proveedor")
        sub2 = sub if sel_prov == "(Todos)" else sub[sub[col_prov].astype(str) == sel_prov]

        # Top artículos en el contexto actual
        grp = (sub2.groupby(col_item)["_total"].sum().reset_index().sort_values("_total", ascending=False))
        grp.rename(columns={col_item:"Artículo", "_total":"Total_Compras"}, inplace=True)
        if len(grp):
            bar_with_labels(grp.head(20), "Artículo", "Total_Compras",
                            "Artículos por Total (contexto actual)", "Artículo", "Total")
            st.dataframe(grp, use_container_width=True)
        else:
            st.warning("No hay datos para el contexto seleccionado.")

        with st.expander("Ver detalle de movimientos del contexto"):
            show_cols = [c for c in flt.columns if not str(c).startswith("_")]
            st.dataframe(sub2[show_cols].head(1000), use_container_width=True)

with tab6:
    st.caption("Muestra de la **traza** (primeras 1.000 filas del archivo original).")
    st.dataframe(base.head(1000), use_container_width=True)
    st.caption(f"Hojas detectadas: {', '.join(sheets)}")
    st.json({k: (v if v is None else str(v)) for k,v in cols.items()})

# ======================= Exportación =======================
st.subheader("⬇️ Exportar")
tables_now = build_summaries(flt, cols)
meta = {"cols_detectadas": {k: (str(v) if v else None) for k,v in cols.items()}}

def export_excel_and_zip_with_mom_and_share(original_df, df, tablas, meta_cols):
    return export_excel_and_zip(original_df, df, tablas, meta_cols)

excel_bytes, zip_bytes = export_excel_and_zip_with_mom_and_share(base, flt, tables_now, meta_cols=meta)

colA, colB = st.columns(2)
with colA:
    st.download_button("📘 Descargar Excel (Dashboard)",
                       data=excel_bytes,
                       file_name="Reporte_Compras_Dashboard.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
with colB:
    st.download_button("🗜️ Descargar ZIP (Excel + CSV tablas)",
                       data=zip_bytes,
                       file_name="Reporte_Compras_Dashboard.zip",
                       mime="application/zip")

st.caption("Consejo: usa los filtros para ajustar el contexto antes de exportar (las tablas exportadas respetan los filtros).")
