"""
Customer Cases Dashboard (PQRS) - Requests, Complaints, Claims and Suggestions
------------------------------------------------------------------------------
How to use it:
1. Put the most recent Excel file (.xls or .xlsx) in ../data/
2. Install dependencies:
        pip install streamlit pandas plotly openpyxl xlrd
3. Run the app:
        streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from datetime import datetime

# ---------- CONFIGURATION ----------
CARPETA_DATOS = Path(__file__).parent.parent / "data"
REFRESH_MINUTOS = 15

# Exports from the original (Spanish-language) system are renamed to the English column names on load
SPANISH_HEADERS = {
    'Código': 'Code',
    'Estado': 'Status',
    'Fecha creación': 'Created date',
    'Tipo de Solicitud': 'Request type',
    'Tipo de Solicitante': 'Requester type',
    'Fecha cierre': 'Closed date',
    'Origen': 'Channel',
    'Usuario': 'User',
    'Tipo de identificacion': 'ID type',
    'Documento de identificación': 'ID number',
    'Medio de contacto preferido': 'Preferred contact method',
    'Dirección': 'Address',
    'E-mail': 'Email',
    'Teléfono': 'Phone',
    'Celular': 'Mobile',
    'País': 'Country',
    'Ciudad': 'City',
    'Producto/Servicio': 'Product/Service',
    'Estándar incumplido': 'Failed standard',
    'Detalle del efecto': 'Effect detail',
    'Asunto': 'Subject',
    'Descripción': 'Description',
    '¿Aceptó tratamiento de datos?': 'Data processing consent',
    'Proceso Responsable': 'Responsible process',
    'Responsable del Proceso': 'Process owner',
    'Responsable del Trámite': 'Case handler',
    'Acción': 'Action',
    'Responsable(s)': 'Action owner(s)',
    'Costo de la acción': 'Action cost',
    'Seguimiento': 'Follow-up',
    'Fecha acción': 'Action date',
    'Respuesta': 'Response',
    'Fecha límite de trámite': 'Handling deadline',
    'Dió respuesta': 'Responded by',
    'Creador': 'Created by',
    'Encuesta': 'Survey',
    'Días clasificación': 'Classification days',
    'Días de gestión': 'Handling days',
    'Días vencida': 'Days overdue',
    'Fecha de Vencimiento': 'Expiration date',
    'Lote': 'Lot',
    'Fecha de Vencimiento.1': 'Expiration date.1',
    'Cantidad de unidades': 'Units',
    'Sede': 'Site',
    'Cómo califica el seguimiento respectivo a sus quejas y reclamos?': 'How do you rate the follow-up on your complaints and claims?',
    'Su queja y reclamo fue solucionado?': 'Was your complaint or claim resolved?',
    'Si su respuesta fue "SI", considera que la solución a su queja se realizó en el tiempo apropiado?': 'If you answered "YES", was it resolved in an appropriate time?',
    'Por qué?': 'Why?',
}

st.set_page_config(page_title="Customer Cases Dashboard (PQRS)", layout="wide", page_icon="📋")


# ---------- DATA LOADING ----------
@st.cache_data(ttl=REFRESH_MINUTOS * 60)
def cargar_datos():
    archivos = list(CARPETA_DATOS.glob("*.xls")) + list(CARPETA_DATOS.glob("*.xlsx"))
    if not archivos:
        return pd.DataFrame(), None

    archivo_mas_nuevo = max(archivos, key=lambda f: f.stat().st_mtime)
    df = pd.read_excel(archivo_mas_nuevo)
    df = df.rename(columns=SPANISH_HEADERS)

    # Convert "Units" to numeric
    if "Units" in df.columns:
        df["Units"] = pd.to_numeric(df["Units"], errors="coerce").fillna(0)

    # Normalize dates
    for col in ["Created date", "Closed date", "Handling deadline",
                "Expiration date", "Expiration date.1", "Action date"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    # Helper columns to group by time
    if "Created date" in df.columns:
        df["Year-Month"] = df["Created date"].dt.to_period("M").astype(str)
        df["Week"] = df["Created date"].dt.to_period("W").astype(str)
        df["Month"] = df["Created date"].dt.strftime("%b")
        df["Year"] = df["Created date"].dt.year

    return df, archivo_mas_nuevo.name


df, nombre_archivo = cargar_datos()

# ---------- HEADER ----------
st.title("📋 Customer Cases Dashboard (PQRS)")

col_info, col_btn = st.columns([4, 1])
with col_info:
    if nombre_archivo:
        st.caption(
            f"Current file: **{nombre_archivo}** · "
            f"Last loaded: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
            f"(refreshes every {REFRESH_MINUTOS} min)"
        )
with col_btn:
    if st.button("🔄 Refresh now"):
        st.cache_data.clear()
        st.rerun()

if df.empty:
    st.warning(f"No Excel file was found in `{CARPETA_DATOS}`. Put one there and reload.")
    st.stop()

# ---------- FILTERS (sidebar) ----------
st.sidebar.header("Filters")

def filtro_multiselect(col_nombre, etiqueta):
    if col_nombre in df.columns:
        valores = sorted(df[col_nombre].dropna().unique().tolist())
        seleccion = st.sidebar.multiselect(etiqueta, valores, default=valores)
        return seleccion
    return None

f_sede = filtro_multiselect("Site", "Site")
f_estado = filtro_multiselect("Status", "Status")
f_tipo = filtro_multiselect("Request type", "Request type")
f_proceso = filtro_multiselect("Responsible process", "Responsible process")

# Date filter
st.sidebar.markdown("---")
st.sidebar.subheader("📅 Analysis period")

if "Created date" in df.columns and not df["Created date"].dropna().empty:
    fecha_min = df["Created date"].min().date()
    fecha_max = df["Created date"].max().date()
    
    opcion_fecha = st.sidebar.radio(
        "Select range:",
        ["Full history", "Last 3 months", "Last 6 months", "Year 2026", "Year 2025", "Custom"],
        index=0
    )
    
    hoy = fecha_max
    if opcion_fecha == "Last 3 months":
        rango = (hoy - pd.DateOffset(months=3)).date(), hoy
    elif opcion_fecha == "Last 6 months":
        rango = (hoy - pd.DateOffset(months=6)).date(), hoy
    elif opcion_fecha == "Year 2026":
        rango = pd.to_datetime("2026-01-01").date(), pd.to_datetime("2026-12-31").date()
    elif opcion_fecha == "Year 2025":
        rango = pd.to_datetime("2025-01-01").date(), pd.to_datetime("2025-12-31").date()
    elif opcion_fecha == "Custom":
        rango = st.sidebar.date_input(
            "Exact range",
            value=(fecha_min, fecha_max),
            min_value=fecha_min,
            max_value=fecha_max
        )
    else:
        rango = (fecha_min, fecha_max)
else:
    rango = None

# Apply filters
df_f = df.copy()
if f_sede:
    df_f = df_f[df_f["Site"].isin(f_sede)]
if f_estado:
    df_f = df_f[df_f["Status"].isin(f_estado)]
if f_tipo:
    df_f = df_f[df_f["Request type"].isin(f_tipo)]
if f_proceso:
    df_f = df_f[df_f["Responsible process"].isin(f_proceso)]
if rango is not None and isinstance(rango, tuple) and len(rango) == 2:
    df_f = df_f[
        (df_f["Created date"].dt.date >= rango[0]) &
        (df_f["Created date"].dt.date <= rango[1])
    ]

st.sidebar.markdown(f"**{len(df_f):,}** cases with the current filters (out of {len(df):,} total)")

# ---------- TABS ----------
tab_resumen, tab_tiempos, tab_flujo, tab_calidad, tab_solicitante, tab_ubicacion, tab_datos = st.tabs(
    [
        "📊 Overview",
        "⏱️ Statuses and times",
        "🔄 Case flow (timeline)",
        "🏭 Product quality",
        "🎯 By requester",
        "📍 Channel and location",
        "🗂️ Data"
    ]
)

# ===== TAB 1: OVERVIEW =====
with tab_resumen:
    # Helper DataFrame with every filter EXCEPT the date range
    # (used so the 12-month and year-over-year trends stay complete/static)
    df_sin_fecha = df.copy()
    if f_sede:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Site"].isin(f_sede)]
    if f_estado:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Status"].isin(f_estado)]
    if f_tipo:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Request type"].isin(f_tipo)]
    if f_proceso:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Responsible process"].isin(f_proceso)]

    total = len(df_f)
    cerrados = df_f["Status"].astype(str).str.startswith("04-").sum() if "Status" in df_f.columns else 0
    abiertos = total - cerrados
    vencidos = df_f["Days overdue"].notna().sum() if "Days overdue" in df_f.columns else 0
    total_unidades = int(df_f["Units"].sum()) if "Units" in df_f.columns else 0

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total cases", f"{total:,}")
    c2.metric("Closed", f"{cerrados:,}", f"{cerrados/total*100:.0f}%" if total else None)
    c3.metric("Open / in progress", f"{abiertos:,}")
    c4.metric("Overdue", f"{vencidos:,}")
    c5.metric("Affected units", f"{total_unidades:,}")

    col1, col2 = st.columns(2)

    with col1:
        if "Status" in df_f.columns:
            conteo = df_f["Status"].value_counts().reset_index()
            conteo.columns = ["Status", "Cases"]
            fig = px.bar(conteo, x="Status", y="Cases", title="Cases by status", text="Cases")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig, width="stretch")

    with col2:
        if "Request type" in df_f.columns:
            conteo = df_f["Request type"].value_counts().reset_index()
            conteo.columns = ["Type", "Cases"]
            fig = px.pie(conteo, names="Type", values="Cases", title="Distribution by request type", hole=0.4)
            st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("📈 Rolling 12-month trend")
    st.caption("Computed automatically over the last 12 recorded months (independent of the date range filter).")

    if "Created date" in df_sin_fecha.columns and not df_sin_fecha.empty:
        max_fecha = df_sin_fecha["Created date"].max()
        if pd.notna(max_fecha):
            fin_periodo = max_fecha.to_period("M")
            inicio_periodo = fin_periodo - 11
            
            df_12m = df_sin_fecha[
                (df_sin_fecha["Created date"].dt.to_period("M") >= inicio_periodo) &
                (df_sin_fecha["Created date"].dt.to_period("M") <= fin_periodo)
            ].copy()
            
            tendencia_12m = df_12m.groupby("Year-Month").size().reset_index(name="Cases").sort_values("Year-Month")
            fig_12m = px.line(
                tendencia_12m, x="Year-Month", y="Cases", markers=True,
                title=f"Cases in a rolling 12-month window ({inicio_periodo} to {fin_periodo})"
            )
            fig_12m.update_layout(xaxis_tickangle=-45)
            st.plotly_chart(fig_12m, width="stretch")

    st.divider()
    st.subheader("📊 Year-over-year comparison by month")
    st.caption("Static month-by-year structure (independent of the date range filter).")
    
    if "Created date" in df_sin_fecha.columns and not df_sin_fecha.empty:
        df_comp = df_sin_fecha.copy()
        df_comp["Month_Num"] = df_comp["Created date"].dt.month
        df_comp["Month"] = df_comp["Created date"].dt.strftime("%b")
        df_comp["Year"] = df_comp["Created date"].dt.year.astype(str)
        
        # Group data by month and year
        df_group = df_comp.groupby(["Month_Num", "Month", "Year"]).size().reset_index(name="Cases")
        df_group = df_group.sort_values("Month_Num")

        # Static comparison table by month
        comp_tabla = df_comp.groupby(["Month_Num", "Month", "Year"]).size().unstack(fill_value=0).reset_index()
        comp_tabla = comp_tabla.sort_values("Month_Num").drop(columns=["Month_Num"])
        
        st.write("**Cases by month and year:**")
        st.dataframe(comp_tabla, width="stretch")
        
        # Year order for the grouped bar chart
        anios_ordenados = sorted(df_group["Year"].unique(), reverse=True)
        
        fig_comp = px.bar(
            df_group, x="Month", y="Cases", color="Year", barmode="group",
            text="Cases",
            title="Monthly cases compared across years",
            labels={"Month": "Month", "Cases": "Number of cases", "Year": "Year"},
            category_orders={"Year": anios_ordenados}
        )
        fig_comp.update_traces(textposition="outside", cliponaxis=False)
        fig_comp.update_layout(margin=dict(t=50), xaxis_tickangle=0)
        st.plotly_chart(fig_comp, width="stretch")

    col3, col4 = st.columns(2)
    with col3:
        if "Site" in df_f.columns:
            conteo = df_f["Site"].value_counts().reset_index()
            conteo.columns = ["Site", "Cases"]
            fig = px.bar(conteo, x="Site", y="Cases", title="Cases by site", text="Cases")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig, width="stretch")
    with col4:
        if "Requester type" in df_f.columns:
            conteo = df_f["Requester type"].value_counts().reset_index()
            conteo.columns = ["Requester type", "Cases"]
            fig = px.bar(conteo, x="Cases", y="Requester type", orientation="h", title="Cases by requester type", text="Cases")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(l=50))
            st.plotly_chart(fig, width="stretch")
# ===== TAB 2: STATUSES AND TIMES =====
with tab_tiempos:
    st.subheader("Handling times")

    col1, col2, col3 = st.columns(3)
    if "Handling days" in df_f.columns:
        col1.metric("Average handling days", f"{df_f['Handling days'].mean():.1f}")
    if "Classification days" in df_f.columns:
        col2.metric("Average classification days", f"{df_f['Classification days'].mean():.1f}")
    if "Days overdue" in df_f.columns:
        col3.metric("Average days overdue (overdue cases only)", f"{df_f['Days overdue'].mean():.1f}")

    col1, col2 = st.columns(2)
    with col1:
        if "Handling days" in df_f.columns:
            fig = px.histogram(df_f, x="Handling days", nbins=30, title="Distribution of handling days")
            st.plotly_chart(fig, width="stretch")
    with col2:
        if "Responsible process" in df_f.columns and "Handling days" in df_f.columns:
            prom = df_f.groupby("Responsible process")["Handling days"].mean().reset_index().sort_values("Handling days", ascending=False)
            fig = px.bar(prom, x="Handling days", y="Responsible process", orientation="h",
                         title="Average handling days by responsible process", text_auto=".1f")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(r=50))
            st.plotly_chart(fig, width="stretch")

    if "Responsible process" in df_f.columns:
        st.subheader("Case load by responsible process")
        conteo = df_f["Responsible process"].value_counts().reset_index()
        conteo.columns = ["Responsible process", "Cases"]
        fig = px.bar(conteo, x="Cases", y="Responsible process", orientation="h", text="Cases")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_layout(margin=dict(r=50))
        st.plotly_chart(fig, width="stretch")

# ===== TAB 3: CASE FLOW AND TIMELINE =====
with tab_flujo:
    st.subheader("🔄 Case lifecycle: registration, assignment, response and closing")
    st.caption("Analysis of the case stages and the people involved.")

    c_resp1, c_resp2, c_resp3 = st.columns(3)
    with c_resp1:
        if "Created by" in df_f.columns:
            st.metric("Unique creators / registrars", f"{df_f['Created by'].nunique():,}")
    with c_resp2:
        if "Case handler" in df_f.columns:
            st.metric("Case handlers", f"{df_f['Case handler'].nunique():,}")
    with c_resp3:
        if "Action owner" in df_f.columns:
            st.metric("Action owners", f"{df_f['Action owner'].nunique():,}")
        elif "Action owner(s)" in df_f.columns:
            st.metric("Action owners", f"{df_f['Action owner(s)'].nunique():,}")

    st.markdown("---")
    col_f1, col_f2 = st.columns(2)

    with col_f1:
        st.markdown("### 1. Assignment (case handler)")
        if "Case handler" in df_f.columns:
            resp_tramite = df_f["Case handler"].value_counts().reset_index().head(10)
            resp_tramite.columns = ["Case handler", "Assigned cases"]
            fig_tramite = px.bar(
                resp_tramite, x="Assigned cases", y="Case handler",
                orientation="h", title="Top 10 case handlers (assignment)",
                text="Assigned cases"
            )
            fig_tramite.update_traces(textposition="outside", cliponaxis=False)
            fig_tramite.update_yaxes(categoryorder="total ascending")
            fig_tramite.update_layout(margin=dict(r=50))
            st.plotly_chart(fig_tramite, width="stretch")

    with col_f2:
        st.markdown("### 2. Execution and response (responsible process)")
        if "Responsible process" in df_f.columns:
            proc_resp = df_f["Responsible process"].value_counts().reset_index().head(10)
            proc_resp.columns = ["Responsible process", "Handled cases"]
            fig_proc = px.bar(
                proc_resp, x="Handled cases", y="Responsible process",
                orientation="h", title="Cases handled by area / responsible process",
                text="Handled cases"
            )
            fig_proc.update_traces(textposition="outside", cliponaxis=False)
            fig_proc.update_yaxes(categoryorder="total ascending")
            fig_proc.update_layout(margin=dict(r=50))
            st.plotly_chart(fig_proc, width="stretch")

    st.markdown("---")
    st.markdown("### ⏱️ Time distribution by case stage")
    st.caption("Number of cases by day range in each stage, with its exact average time.")

    def clasificar_rangos_dias(dias):
        if pd.isna(dias) or dias < 0:
            return "No data"
        elif dias == 0:
            return "Same day (0 days)"
        elif dias <= 3:
            return "1 to 3 days"
        elif dias <= 7:
            return "4 to 7 days"
        elif dias <= 15:
            return "8 to 15 days"
        else:
            return "More than 15 days"

    orden_rangos = ["Same day (0 days)", "1 to 3 days", "4 to 7 days", "8 to 15 days", "More than 15 days", "No data"]
    df_tiempos = df_f.copy()

    col_asig = "Classification days" if "Classification days" in df_tiempos.columns else None
    col_resp = "Handling days" if "Handling days" in df_tiempos.columns else None
    
    if "Closed date" in df_tiempos.columns and "Created date" in df_tiempos.columns:
        df_tiempos["Closing days"] = (df_tiempos["Closed date"] - df_tiempos["Created date"]).dt.days
    else:
        df_tiempos["Closing days"] = None

    col_t1, col_t2, col_t3 = st.columns(3)

    # 1. DAYS TO ASSIGN
    with col_t1:
        if col_asig:
            prom = df_tiempos[col_asig].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Average assignment", f"{prom_str} days")

            df_tiempos["Assignment range"] = df_tiempos[col_asig].apply(clasificar_rangos_dias)
            c_asig = df_tiempos["Assignment range"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_asig.columns = ["Days", "Cases"]

            fig_asig = px.bar(
                c_asig, x="Days", y="Cases", text="Cases",
                title=f"1. Assignment (average: {prom_str} days)",
                color="Days"
            )
            fig_asig.update_traces(textposition="outside", cliponaxis=False)
            fig_asig.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_asig, width="stretch")

    # 2. DAYS TO RESPOND
    with col_t2:
        if col_resp:
            prom = df_tiempos[col_resp].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Average response", f"{prom_str} days")

            df_tiempos["Response range"] = df_tiempos[col_resp].apply(clasificar_rangos_dias)
            c_resp = df_tiempos["Response range"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_resp.columns = ["Days", "Cases"]

            fig_resp = px.bar(
                c_resp, x="Days", y="Cases", text="Cases",
                title=f"2. Response (average: {prom_str} days)",
                color="Days"
            )
            fig_resp.update_traces(textposition="outside", cliponaxis=False)
            fig_resp.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_resp, width="stretch")

    # 3. DAYS TO CLOSE
    with col_t3:
        if "Closing days" in df_tiempos.columns:
            prom = df_tiempos["Closing days"].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Average closing", f"{prom_str} days")

            df_tiempos["Closing range"] = df_tiempos["Closing days"].apply(clasificar_rangos_dias)
            c_cierre = df_tiempos["Closing range"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_cierre.columns = ["Days", "Cases"]

            fig_cierre = px.bar(
                c_cierre, x="Days", y="Cases", text="Cases",
                title=f"3. Closing (average: {prom_str} days)",
                color="Days"
            )
            fig_cierre.update_traces(textposition="outside", cliponaxis=False)
            fig_cierre.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_cierre, width="stretch")

# ===== TAB 4: PRODUCT QUALITY =====
with tab_calidad:
    st.subheader("Failed standards and products with the most cases")

    col1, col2 = st.columns(2)
    with col1:
        if "Failed standard" in df_f.columns:
            conteo = df_f["Failed standard"].value_counts().reset_index().head(10)
            conteo.columns = ["Failed standard", "Cases"]
            fig = px.bar(
                conteo, x="Cases", y="Failed standard", orientation="h",
                title="Top 10 failed standards", text="Cases"
            )
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(r=50))
            st.plotly_chart(fig, width="stretch")

    with col2:
        if "Failed standard" in df_f.columns and "Units" in df_f.columns:
            unidades_falla = df_f.groupby("Failed standard")["Units"].sum().reset_index()
            unidades_falla = unidades_falla.sort_values("Units", ascending=False).head(10)
            fig_unid = px.bar(
                unidades_falla, x="Units", y="Failed standard", orientation="h",
                title="Top 10 affected units by failure type / failed standard", text="Units",
                color="Failed standard"
            )
            fig_unid.update_traces(textposition="outside", cliponaxis=False)
            fig_unid.update_yaxes(categoryorder="total ascending")
            fig_unid.update_layout(showlegend=False, margin=dict(r=50))
            st.plotly_chart(fig_unid, width="stretch")

    if "Failed standard" in df_f.columns and "Product/Service" in df_f.columns:
        st.subheader("Cross-tab: product vs. failed standard (top 10 of each)")
        top_prod = df_f["Product/Service"].value_counts().head(10).index
        top_est = df_f["Failed standard"].value_counts().head(10).index
        cruce = df_f[df_f["Product/Service"].isin(top_prod) & df_f["Failed standard"].isin(top_est)]
        tabla = pd.crosstab(cruce["Product/Service"], cruce["Failed standard"])
        fig = px.imshow(tabla, text_auto=True, aspect="auto", title="Heat map: product × failed standard")
        st.plotly_chart(fig, width="stretch")

    st.divider()

    # ===== MIDDLE SECTION: FAILURE LOOKUP FOR THE SELECTED PRODUCT =====
    st.subheader("🔍 Look up by product or by failure type")
    st.caption(
        "Choose a product to see right away which failures it has (mold, vacuum loss, "
        "air bubbles, etc.), or choose a failure type to see which products show it most."
    )

    FALLAS_PRODUCTO = [
        "Mold", "Vacuum loss", "Swelling", "Air bubbles", "Whey separation",
        "Texture", "Color", "Flavor", "Lumps", "Foreign object",
        "High temperature", "Nitrogen loss", "Dirty product", "Odor",
    ]

    modo = st.radio(
        "How do you want to look it up?",
        ["By product", "By failure type"],
        horizontal=True,
        key="modo_consulta_calidad",
    )

    if "Product/Service" in df_f.columns and "Failed standard" in df_f.columns:
        if modo == "By product":
            productos_disponibles = sorted(df_f["Product/Service"].dropna().unique().tolist())
            producto_sel = st.selectbox("Select a product", productos_disponibles)

            datos_prod = df_f[df_f["Product/Service"] == producto_sel]
            conteo_fallas = datos_prod["Failed standard"].value_counts().reset_index()
            conteo_fallas.columns = ["Failure", "Cases"]

            if conteo_fallas.empty:
                st.info(f"No failures recorded for **{producto_sel}** with the current filters.")
            else:
                falla_top = conteo_fallas.iloc[0]
                unidades_tot = int(datos_prod["Units"].sum()) if "Units" in datos_prod.columns else 0
                c1, c2, c3 = st.columns(3)
                c1.metric("Total cases for this product", f"{len(datos_prod):,}")
                c2.metric("Affected units", f"{unidades_tot:,}")
                c3.metric("Most frequent failure", falla_top["Failure"], f"{falla_top['Cases']} cases")

                fig = px.bar(
                    conteo_fallas, x="Cases", y="Failure", orientation="h",
                    title=f"Failures recorded for: {producto_sel}",
                )
                fig.update_yaxes(categoryorder="total ascending")
                st.plotly_chart(fig, width="stretch")

        else:  # By failure type
            fallas_en_datos = [f for f in FALLAS_PRODUCTO if f in df_f["Failed standard"].unique()]
            otras_fallas = sorted(
                set(df_f["Failed standard"].dropna().unique()) - set(FALLAS_PRODUCTO)
            )
            opciones_falla = fallas_en_datos + otras_fallas
            falla_sel = st.selectbox("Select a failure type", opciones_falla)

            datos_falla = df_f[df_f["Failed standard"] == falla_sel]
            conteo_prod = datos_falla["Product/Service"].value_counts().reset_index()
            conteo_prod.columns = ["Product/Service", "Cases"]

            if conteo_prod.empty:
                st.info(f"No products with the failure **{falla_sel}** with the current filters.")
            else:
                prod_top = conteo_prod.iloc[0]
                unidades_falla = int(datos_falla["Units"].sum()) if "Units" in datos_falla.columns else 0
                c1, c2, c3 = st.columns(3)
                c1.metric(f"Total cases for '{falla_sel}'", f"{len(datos_falla):,}")
                c2.metric("Affected units", f"{unidades_falla:,}")
                c3.metric("Most affected product", prod_top["Product/Service"], f"{prod_top['Cases']} cases")

                fig = px.bar(
                    conteo_prod.head(15), x="Cases", y="Product/Service", orientation="h",
                    title=f"Products with failure: {falla_sel} (top 15)",
                )
                fig.update_yaxes(categoryorder="total ascending")
                st.plotly_chart(fig, width="stretch")
        st.divider()

    # ===== BOTTOM SECTION: AFFECTED UNITS BY FAILURE TYPE AND PRODUCT =====
    st.subheader("🚨 Affected units by failure type / case and product")
    if "Failed standard" in df_f.columns and "Units" in df_f.columns:
        col_u1, col_u2 = st.columns(2)
        with col_u1:
            df_unidades_falla = df_f.groupby("Failed standard")["Units"].sum().reset_index()
            df_unidades_falla = df_unidades_falla.sort_values(by="Units", ascending=False).head(10)
            fig_uf = px.bar(
                df_unidades_falla,
                x="Failed standard",
                y="Units",
                text="Units",
                color="Failed standard",
                title="Total affected units by failure",
                labels={"Units": "Affected units", "Failed standard": "Failure type"}
            )
            fig_uf.update_traces(textposition="outside", cliponaxis=False)
            fig_uf.update_layout(showlegend=False, xaxis_tickangle=-45, margin=dict(t=50))
            st.plotly_chart(fig_uf, width="stretch")

        with col_u2:
            if "Product/Service" in df_f.columns:
                st.markdown("**Affected units breakdown by product**")
                prods_disponibles = sorted(df_f["Product/Service"].dropna().unique().tolist())
                prod_desglose_sel = st.selectbox(
                    "🔍 Select a product to filter its affected units:",
                    prods_disponibles,
                    key="sb_desglose_unidades_producto"
                )
                
                df_desg_prod = df_f[df_f["Product/Service"] == prod_desglose_sel]
                df_unid_prod = df_desg_prod.groupby("Failed standard")["Units"].sum().reset_index()
                df_unid_prod = df_unid_prod[df_unid_prod["Units"] > 0].sort_values("Units", ascending=False)
                
                if df_unid_prod.empty:
                    st.info(f"The product **{prod_desglose_sel}** has no affected units recorded.")
                else:
                    fig_up = px.bar(
                        df_unid_prod,
                        x="Failed standard",
                        y="Units",
                        color="Failed standard",
                        title=f"Affected units by failure for: {prod_desglose_sel}",
                        text="Units",
                        labels={"Units": "Affected units", "Failed standard": "Failure type"}
                    )
                    fig_up.update_traces(textposition="outside", cliponaxis=False)
                    fig_up.update_layout(showlegend=False, xaxis_tickangle=-45, margin=dict(t=50))
                    st.plotly_chart(fig_up, width="stretch")

# ===== TAB 5: BY REQUESTER =====
with tab_solicitante:
    st.subheader("🎯 Failed standard by requester type")
    st.caption(
        "Same format as the weekly report: first the failed standard by requester "
        "type, then which specific products had each main failure."
    )

    if "Requester type" not in df_f.columns or "Failed standard" not in df_f.columns:
        st.info("Missing required columns ('Requester type' or 'Failed standard') for this view.")
    else:
        solicitantes_disponibles = (
            df_f["Requester type"].value_counts().index.tolist()
        )
        solicitante_sel = st.selectbox("Select the requester type", solicitantes_disponibles)

        datos_sol = df_f[df_f["Requester type"] == solicitante_sel]
        conteo_estandar = datos_sol["Failed standard"].value_counts().reset_index()
        conteo_estandar.columns = ["Failed standard", "Cases"]

        if conteo_estandar.empty:
            st.info(f"No cases with a recorded failure for **{solicitante_sel}** with the current filters.")
        else:
            st.metric(f"Total cases — {solicitante_sel}", f"{len(datos_sol):,}")

            fig = px.bar(
                conteo_estandar, x="Failed standard", y="Cases",
                title=f"Failed standard — {solicitante_sel}",
                text="Cases", color="Failed standard",
            )
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-35)
            fig.update_xaxes(categoryorder="total descending")
            st.plotly_chart(fig, width="stretch")

            st.subheader(f"Products affected by each main failure — {solicitante_sel}")

            top_fallas = conteo_estandar.head(4)["Failed standard"].tolist()
            cols = st.columns(2)

            for i, falla in enumerate(top_fallas):
                datos_falla_prod = datos_sol[datos_sol["Failed standard"] == falla]
                if "Product/Service" not in datos_falla_prod.columns:
                    continue
                conteo_prod = datos_falla_prod["Product/Service"].value_counts().reset_index()
                conteo_prod.columns = ["Product/Service", "Cases"]
                conteo_prod = conteo_prod.head(12)

                conteo_prod["Prod_Label"] = conteo_prod["Product/Service"].apply(
                    lambda x: str(x)[:22] + "..." if len(str(x)) > 22 else str(x)
                )

                with cols[i % 2]:
                    fig = px.bar(
                        conteo_prod, x="Prod_Label", y="Cases",
                        title=f"{solicitante_sel} — {falla} (top 12 products)",
                        text="Cases", color="Product/Service",
                        hover_name="Product/Service"
                    )
                    fig.update_traces(textposition="outside", cliponaxis=False)
                    fig.update_layout(showlegend=False, xaxis_title=None, margin=dict(t=50), xaxis_tickangle=-40)
                    fig.update_xaxes(categoryorder="total descending")
                    st.plotly_chart(fig, width="stretch")

# ===== TAB 6: CHANNEL AND LOCATION =====
with tab_ubicacion:
    col1, col2 = st.columns(2)
    with col1:
        if "Channel" in df_f.columns:
            conteo = df_f["Channel"].value_counts().reset_index()
            conteo.columns = ["Channel", "Cases"]
            fig = px.pie(conteo, names="Channel", values="Cases", title="Cases by reporting channel", hole=0.4)
            st.plotly_chart(fig, width="stretch")
    with col2:
        if "Country" in df_f.columns:
            conteo = df_f["Country"].value_counts().reset_index()
            conteo.columns = ["Country", "Cases"]
            fig = px.bar(conteo, x="Country", y="Cases", title="Cases by country", text="Cases")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50))
            st.plotly_chart(fig, width="stretch")

    if "City" in df_f.columns:
        st.subheader("Top 15 cities by number of cases")
        conteo = df_f["City"].value_counts().reset_index().head(15)
        conteo.columns = ["City", "Cases"]
        fig = px.bar(conteo, x="Cases", y="City", orientation="h", text="Cases")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_layout(margin=dict(r=50))
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

# ===== TAB 7: RAW DATA =====
with tab_datos:
    st.subheader("Filtered data")
    st.dataframe(df_f, width="stretch")
    st.download_button(
        "⬇️ Download filtered data (CSV)",
        df_f.to_csv(index=False).encode("utf-8-sig"),
        file_name="pqrs_filtered.csv",
        mime="text/csv",
    )