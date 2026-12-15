"""
Tablero de Gestión de PQRS - Peticiones, Quejas, Reclamos y Sugerencias
---------------------------------------------------------------------
Cómo usarlo:
1. Coloca el archivo Excel (.xls o .xlsx) más reciente en ../data/
2. Instala dependencias:
        pip install streamlit pandas plotly openpyxl xlrd
3. Corre la app:
        streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from datetime import datetime

# ---------- CONFIGURACIÓN ----------
CARPETA_DATOS = Path(__file__).parent.parent / "data"
REFRESH_MINUTOS = 15

st.set_page_config(page_title="Tablero de Gestión de PQRS", layout="wide", page_icon="📋")


# ---------- CARGA DE DATOS ----------
@st.cache_data(ttl=REFRESH_MINUTOS * 60)
def cargar_datos():
    archivos = list(CARPETA_DATOS.glob("*.xls")) + list(CARPETA_DATOS.glob("*.xlsx"))
    if not archivos:
        return pd.DataFrame(), None

    archivo_mas_nuevo = max(archivos, key=lambda f: f.stat().st_mtime)
    df = pd.read_excel(archivo_mas_nuevo)

    # Convertir "Cantidad de unidades" a numérico
    if "Cantidad de unidades" in df.columns:
        df["Cantidad de unidades"] = pd.to_numeric(df["Cantidad de unidades"], errors="coerce").fillna(0)

    # Normalizar fechas
    for col in ["Fecha creación", "Fecha cierre", "Fecha límite de trámite",
                "Fecha de Vencimiento", "Fecha de Vencimiento.1", "Fecha acción"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    # Columnas auxiliares para agrupar por tiempo
    if "Fecha creación" in df.columns:
        df["Año-Mes"] = df["Fecha creación"].dt.to_period("M").astype(str)
        df["Semana"] = df["Fecha creación"].dt.to_period("W").astype(str)
        df["Mes_Nombre"] = df["Fecha creación"].dt.strftime("%b")
        df["Año"] = df["Fecha creación"].dt.year

    return df, archivo_mas_nuevo.name


df, nombre_archivo = cargar_datos()

# ---------- ENCABEZADO ----------
st.title("📋 Tablero de Gestión de PQRS")

col_info, col_btn = st.columns([4, 1])
with col_info:
    if nombre_archivo:
        st.caption(
            f"Archivo actual: **{nombre_archivo}** · "
            f"Última carga: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
            f"(se refresca cada {REFRESH_MINUTOS} min)"
        )
with col_btn:
    if st.button("🔄 Actualizar ahora"):
        st.cache_data.clear()
        st.rerun()

if df.empty:
    st.warning(f"No se encontró ningún archivo Excel en `{CARPETA_DATOS}`. Coloca uno ahí y recarga.")
    st.stop()

# ---------- FILTROS (barra lateral) ----------
st.sidebar.header("Filtros")

def filtro_multiselect(col_nombre, etiqueta):
    if col_nombre in df.columns:
        valores = sorted(df[col_nombre].dropna().unique().tolist())
        seleccion = st.sidebar.multiselect(etiqueta, valores, default=valores)
        return seleccion
    return None

f_sede = filtro_multiselect("Sede", "Sede")
f_estado = filtro_multiselect("Estado", "Estado")
f_tipo = filtro_multiselect("Tipo de Solicitud", "Tipo de Solicitud")
f_proceso = filtro_multiselect("Proceso Responsable", "Proceso Responsable")

# Filtro de fechas
st.sidebar.markdown("---")
st.sidebar.subheader("📅 Período de Análisis")

if "Fecha creación" in df.columns and not df["Fecha creación"].dropna().empty:
    fecha_min = df["Fecha creación"].min().date()
    fecha_max = df["Fecha creación"].max().date()
    
    opcion_fecha = st.sidebar.radio(
        "Seleccionar rango:",
        ["Todo el historial", "Últimos 3 meses", "Últimos 6 meses", "Año 2026", "Año 2025", "Personalizado"],
        index=0
    )
    
    hoy = fecha_max
    if opcion_fecha == "Últimos 3 meses":
        rango = (hoy - pd.DateOffset(months=3)).date(), hoy
    elif opcion_fecha == "Últimos 6 meses":
        rango = (hoy - pd.DateOffset(months=6)).date(), hoy
    elif opcion_fecha == "Año 2026":
        rango = pd.to_datetime("2026-01-01").date(), pd.to_datetime("2026-12-31").date()
    elif opcion_fecha == "Año 2025":
        rango = pd.to_datetime("2025-01-01").date(), pd.to_datetime("2025-12-31").date()
    elif opcion_fecha == "Personalizado":
        rango = st.sidebar.date_input(
            "Rango exacto",
            value=(fecha_min, fecha_max),
            min_value=fecha_min,
            max_value=fecha_max
        )
    else:
        rango = (fecha_min, fecha_max)
else:
    rango = None

# Aplicar filtros
df_f = df.copy()
if f_sede:
    df_f = df_f[df_f["Sede"].isin(f_sede)]
if f_estado:
    df_f = df_f[df_f["Estado"].isin(f_estado)]
if f_tipo:
    df_f = df_f[df_f["Tipo de Solicitud"].isin(f_tipo)]
if f_proceso:
    df_f = df_f[df_f["Proceso Responsable"].isin(f_proceso)]
if rango is not None and isinstance(rango, tuple) and len(rango) == 2:
    df_f = df_f[
        (df_f["Fecha creación"].dt.date >= rango[0]) &
        (df_f["Fecha creación"].dt.date <= rango[1])
    ]

st.sidebar.markdown(f"**{len(df_f):,}** casos con los filtros aplicados (de {len(df):,} totales)")

# ---------- PESTAÑAS ----------
tab_resumen, tab_tiempos, tab_flujo, tab_calidad, tab_solicitante, tab_ubicacion, tab_datos = st.tabs(
    [
        "📊 Resumen general",
        "⏱️ Estados y tiempos",
        "🔄 Flujo del Caso (Línea de Tiempo)",
        "🏭 Calidad de producto",
        "🎯 Por Solicitante",
        "📍 Origen y ubicación",
        "🗂️ Datos"
    ]
)

# ===== TAB 1: RESUMEN GENERAL =====
with tab_resumen:
    # DataFrame auxiliar con todos los filtros EXCEPTUANDO el rango de fechas
    # (se usa para que las tendencias de 12M e interanual se mantengan completas/estáticas)
    df_sin_fecha = df.copy()
    if f_sede:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Sede"].isin(f_sede)]
    if f_estado:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Estado"].isin(f_estado)]
    if f_tipo:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Tipo de Solicitud"].isin(f_tipo)]
    if f_proceso:
        df_sin_fecha = df_sin_fecha[df_sin_fecha["Proceso Responsable"].isin(f_proceso)]

    total = len(df_f)
    cerrados = (df_f["Estado"] == "04-Cerrada").sum() if "Estado" in df_f.columns else 0
    abiertos = total - cerrados
    vencidos = df_f["Días vencida"].notna().sum() if "Días vencida" in df_f.columns else 0
    total_unidades = int(df_f["Cantidad de unidades"].sum()) if "Cantidad de unidades" in df_f.columns else 0

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total de casos", f"{total:,}")
    c2.metric("Cerrados", f"{cerrados:,}", f"{cerrados/total*100:.0f}%" if total else None)
    c3.metric("Abiertos / en proceso", f"{abiertos:,}")
    c4.metric("Con días vencidos", f"{vencidos:,}")
    c5.metric("Unidades Afectadas", f"{total_unidades:,}")

    col1, col2 = st.columns(2)

    with col1:
        if "Estado" in df_f.columns:
            conteo = df_f["Estado"].value_counts().reset_index()
            conteo.columns = ["Estado", "Casos"]
            fig = px.bar(conteo, x="Estado", y="Casos", title="Casos por Estado", text="Casos")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig, width="stretch")

    with col2:
        if "Tipo de Solicitud" in df_f.columns:
            conteo = df_f["Tipo de Solicitud"].value_counts().reset_index()
            conteo.columns = ["Tipo", "Casos"]
            fig = px.pie(conteo, names="Tipo", values="Casos", title="Distribución por Tipo de Solicitud", hole=0.4)
            st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("📈 Tendencia Móvil de 12 Meses")
    st.caption("Calculada automáticamente sobre los últimos 12 meses registrados (independiente del filtro de rango de fechas).")

    if "Fecha creación" in df_sin_fecha.columns and not df_sin_fecha.empty:
        max_fecha = df_sin_fecha["Fecha creación"].max()
        if pd.notna(max_fecha):
            fin_periodo = max_fecha.to_period("M")
            inicio_periodo = fin_periodo - 11
            
            df_12m = df_sin_fecha[
                (df_sin_fecha["Fecha creación"].dt.to_period("M") >= inicio_periodo) &
                (df_sin_fecha["Fecha creación"].dt.to_period("M") <= fin_periodo)
            ].copy()
            
            tendencia_12m = df_12m.groupby("Año-Mes").size().reset_index(name="Casos").sort_values("Año-Mes")
            fig_12m = px.line(
                tendencia_12m, x="Año-Mes", y="Casos", markers=True,
                title=f"Casos en Ventana Móvil de 12 Meses ({inicio_periodo} a {fin_periodo})"
            )
            fig_12m.update_layout(xaxis_tickangle=-45)
            st.plotly_chart(fig_12m, width="stretch")

    st.divider()
    st.subheader("📊 Comparativa Interanual por Mes")
    st.caption("Estructura estática de meses por año (independiente del filtro de rango de fechas).")
    
    if "Fecha creación" in df_sin_fecha.columns and not df_sin_fecha.empty:
        df_comp = df_sin_fecha.copy()
        df_comp["Mes_Num"] = df_comp["Fecha creación"].dt.month
        df_comp["Mes_Nombre"] = df_comp["Fecha creación"].dt.strftime("%b")
        df_comp["Año"] = df_comp["Fecha creación"].dt.year.astype(str)
        
        # Agrupar datos por mes y año
        df_group = df_comp.groupby(["Mes_Num", "Mes_Nombre", "Año"]).size().reset_index(name="Casos")
        df_group = df_group.sort_values("Mes_Num")

        # Tabla comparativa estática por mes
        comp_tabla = df_comp.groupby(["Mes_Num", "Mes_Nombre", "Año"]).size().unstack(fill_value=0).reset_index()
        comp_tabla = comp_tabla.sort_values("Mes_Num").drop(columns=["Mes_Num"])
        
        st.write("**Tabla Comparativa de Casos por Mes y Año:**")
        st.dataframe(comp_tabla, width="stretch")
        
        # Orden de años para la gráfica bar group
        anios_ordenados = sorted(df_group["Año"].unique(), reverse=True)
        
        fig_comp = px.bar(
            df_group, x="Mes_Nombre", y="Casos", color="Año", barmode="group",
            text="Casos",
            title="Comparación de Casos Mensuales entre Años",
            labels={"Mes_Nombre": "Mes", "Casos": "Cantidad de Casos", "Año": "Año"},
            category_orders={"Año": anios_ordenados}
        )
        fig_comp.update_traces(textposition="outside", cliponaxis=False)
        fig_comp.update_layout(margin=dict(t=50), xaxis_tickangle=0)
        st.plotly_chart(fig_comp, width="stretch")

    col3, col4 = st.columns(2)
    with col3:
        if "Sede" in df_f.columns:
            conteo = df_f["Sede"].value_counts().reset_index()
            conteo.columns = ["Sede", "Casos"]
            fig = px.bar(conteo, x="Sede", y="Casos", title="Casos por Sede", text="Casos")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig, width="stretch")
    with col4:
        if "Tipo de Solicitante" in df_f.columns:
            conteo = df_f["Tipo de Solicitante"].value_counts().reset_index()
            conteo.columns = ["Tipo de Solicitante", "Casos"]
            fig = px.bar(conteo, x="Casos", y="Tipo de Solicitante", orientation="h", title="Casos por Tipo de Solicitante", text="Casos")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(l=50))
            st.plotly_chart(fig, width="stretch")
# ===== TAB 2: ESTADOS Y TIEMPOS =====
with tab_tiempos:
    st.subheader("Tiempos de gestión")

    col1, col2, col3 = st.columns(3)
    if "Días de gestión" in df_f.columns:
        col1.metric("Promedio días de gestión", f"{df_f['Días de gestión'].mean():.1f}")
    if "Días clasificación" in df_f.columns:
        col2.metric("Promedio días de clasificación", f"{df_f['Días clasificación'].mean():.1f}")
    if "Días vencida" in df_f.columns:
        col3.metric("Promedio días vencida (solo vencidos)", f"{df_f['Días vencida'].mean():.1f}")

    col1, col2 = st.columns(2)
    with col1:
        if "Días de gestión" in df_f.columns:
            fig = px.histogram(df_f, x="Días de gestión", nbins=30, title="Distribución de días de gestión")
            st.plotly_chart(fig, width="stretch")
    with col2:
        if "Proceso Responsable" in df_f.columns and "Días de gestión" in df_f.columns:
            prom = df_f.groupby("Proceso Responsable")["Días de gestión"].mean().reset_index().sort_values("Días de gestión", ascending=False)
            fig = px.bar(prom, x="Días de gestión", y="Proceso Responsable", orientation="h",
                         title="Promedio de días de gestión por Proceso Responsable", text_auto=".1f")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(r=50))
            st.plotly_chart(fig, width="stretch")

    if "Proceso Responsable" in df_f.columns:
        st.subheader("Carga de casos por Proceso Responsable")
        conteo = df_f["Proceso Responsable"].value_counts().reset_index()
        conteo.columns = ["Proceso Responsable", "Casos"]
        fig = px.bar(conteo, x="Casos", y="Proceso Responsable", orientation="h", text="Casos")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_layout(margin=dict(r=50))
        st.plotly_chart(fig, width="stretch")

# ===== TAB 3: FLUJO Y LÍNEA DE TIEMPO DEL CASO =====
with tab_flujo:
    st.subheader("🔄 Ciclo de Vida del Caso: Registro, Asignación, Respuesta y Cierre")
    st.caption("Análisis de las etapas del caso y los responsables involucrados.")

    c_resp1, c_resp2, c_resp3 = st.columns(3)
    with c_resp1:
        if "Creador" in df_f.columns:
            st.metric("Creadores / Registradores únicos", f"{df_f['Creador'].nunique():,}")
    with c_resp2:
        if "Responsable del Trámite" in df_f.columns:
            st.metric("Responsables de Trámite", f"{df_f['Responsable del Trámite'].nunique():,}")
    with c_resp3:
        if "Responsable de la Acción" in df_f.columns:
            st.metric("Responsables de Acción", f"{df_f['Responsable de la Acción'].nunique():,}")
        elif "Responsable(s)" in df_f.columns:
            st.metric("Responsables de Acción", f"{df_f['Responsable(s)'].nunique():,}")

    st.markdown("---")
    col_f1, col_f2 = st.columns(2)

    with col_f1:
        st.markdown("### 1. Cargo / Asignación (Responsable del Trámite)")
        if "Responsable del Trámite" in df_f.columns:
            resp_tramite = df_f["Responsable del Trámite"].value_counts().reset_index().head(10)
            resp_tramite.columns = ["Responsable del Trámite", "Casos Asignados"]
            fig_tramite = px.bar(
                resp_tramite, x="Casos Asignados", y="Responsable del Trámite",
                orientation="h", title="Top 10 Responsables del Trámite (Asignación)",
                text="Casos Asignados"
            )
            fig_tramite.update_traces(textposition="outside", cliponaxis=False)
            fig_tramite.update_yaxes(categoryorder="total ascending")
            fig_tramite.update_layout(margin=dict(r=50))
            st.plotly_chart(fig_tramite, width="stretch")

    with col_f2:
        st.markdown("### 2. Ejecución y Respuesta (Responsable del Proceso)")
        if "Proceso Responsable" in df_f.columns:
            proc_resp = df_f["Proceso Responsable"].value_counts().reset_index().head(10)
            proc_resp.columns = ["Proceso Responsable", "Casos Atendidos"]
            fig_proc = px.bar(
                proc_resp, x="Casos Atendidos", y="Proceso Responsable",
                orientation="h", title="Casos Atendidos por Área/Proceso Responsable",
                text="Casos Atendidos"
            )
            fig_proc.update_traces(textposition="outside", cliponaxis=False)
            fig_proc.update_yaxes(categoryorder="total ascending")
            fig_proc.update_layout(margin=dict(r=50))
            st.plotly_chart(fig_proc, width="stretch")

    st.markdown("---")
    st.markdown("### ⏱️ Distribución de Tiempos por Etapas del Caso")
    st.caption("Cantidad de casos según el rango de días en cada fase, con su tiempo promedio exacto.")

    def clasificar_rangos_dias(dias):
        if pd.isna(dias) or dias < 0:
            return "Sin dato"
        elif dias == 0:
            return "Mismo día (0 días)"
        elif dias <= 3:
            return "1 a 3 días"
        elif dias <= 7:
            return "4 a 7 días"
        elif dias <= 15:
            return "8 a 15 días"
        else:
            return "Más de 15 días"

    orden_rangos = ["Mismo día (0 días)", "1 a 3 días", "4 a 7 días", "8 a 15 días", "Más de 15 días", "Sin dato"]
    df_tiempos = df_f.copy()

    col_asig = "Días clasificación" if "Días clasificación" in df_tiempos.columns else None
    col_resp = "Días de gestión" if "Días de gestión" in df_tiempos.columns else None
    
    if "Fecha cierre" in df_tiempos.columns and "Fecha creación" in df_tiempos.columns:
        df_tiempos["Días cierre"] = (df_tiempos["Fecha cierre"] - df_tiempos["Fecha creación"]).dt.days
    else:
        df_tiempos["Días cierre"] = None

    col_t1, col_t2, col_t3 = st.columns(3)

    # 1. DÍAS PARA ASIGNAR
    with col_t1:
        if col_asig:
            prom = df_tiempos[col_asig].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Promedio asignación", f"{prom_str} días")

            df_tiempos["Rango Asignacion"] = df_tiempos[col_asig].apply(clasificar_rangos_dias)
            c_asig = df_tiempos["Rango Asignacion"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_asig.columns = ["Días", "Casos"]

            fig_asig = px.bar(
                c_asig, x="Días", y="Casos", text="Casos",
                title=f"1. Asignación (Promedio: {prom_str} días)",
                color="Días"
            )
            fig_asig.update_traces(textposition="outside", cliponaxis=False)
            fig_asig.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_asig, width="stretch")

    # 2. DÍAS PARA RESPONDER
    with col_t2:
        if col_resp:
            prom = df_tiempos[col_resp].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Promedio respuesta", f"{prom_str} días")

            df_tiempos["Rango Respuesta"] = df_tiempos[col_resp].apply(clasificar_rangos_dias)
            c_resp = df_tiempos["Rango Respuesta"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_resp.columns = ["Días", "Casos"]

            fig_resp = px.bar(
                c_resp, x="Días", y="Casos", text="Casos",
                title=f"2. Respuesta (Promedio: {prom_str} días)",
                color="Días"
            )
            fig_resp.update_traces(textposition="outside", cliponaxis=False)
            fig_resp.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_resp, width="stretch")

    # 3. DÍAS PARA CIERRE
    with col_t3:
        if "Días cierre" in df_tiempos.columns:
            prom = df_tiempos["Días cierre"].mean()
            prom_str = f"{prom:.1f}" if pd.notna(prom) else "N/A"
            st.metric("Promedio cierre", f"{prom_str} días")

            df_tiempos["Rango Cierre"] = df_tiempos["Días cierre"].apply(clasificar_rangos_dias)
            c_cierre = df_tiempos["Rango Cierre"].value_counts().reindex(orden_rangos).dropna().reset_index()
            c_cierre.columns = ["Días", "Casos"]

            fig_cierre = px.bar(
                c_cierre, x="Días", y="Casos", text="Casos",
                title=f"3. Cierre (Promedio: {prom_str} días)",
                color="Días"
            )
            fig_cierre.update_traces(textposition="outside", cliponaxis=False)
            fig_cierre.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-30)
            st.plotly_chart(fig_cierre, width="stretch")

# ===== TAB 4: CALIDAD DE PRODUCTO =====
with tab_calidad:
    st.subheader("Estándares incumplidos y productos con más casos")

    col1, col2 = st.columns(2)
    with col1:
        if "Estándar incumplido" in df_f.columns:
            conteo = df_f["Estándar incumplido"].value_counts().reset_index().head(10)
            conteo.columns = ["Estándar incumplido", "Casos"]
            fig = px.bar(
                conteo, x="Casos", y="Estándar incumplido", orientation="h",
                title="Top 10 estándares incumplidos", text="Casos"
            )
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(r=50))
            st.plotly_chart(fig, width="stretch")

    with col2:
        if "Estándar incumplido" in df_f.columns and "Cantidad de unidades" in df_f.columns:
            unidades_falla = df_f.groupby("Estándar incumplido")["Cantidad de unidades"].sum().reset_index()
            unidades_falla = unidades_falla.sort_values("Cantidad de unidades", ascending=False).head(10)
            fig_unid = px.bar(
                unidades_falla, x="Cantidad de unidades", y="Estándar incumplido", orientation="h",
                title="Top 10 Unidades Afectadas por Tipo de Falla / Estándar Incumplido", text="Cantidad de unidades",
                color="Estándar incumplido"
            )
            fig_unid.update_traces(textposition="outside", cliponaxis=False)
            fig_unid.update_yaxes(categoryorder="total ascending")
            fig_unid.update_layout(showlegend=False, margin=dict(r=50))
            st.plotly_chart(fig_unid, width="stretch")

    if "Estándar incumplido" in df_f.columns and "Producto/Servicio" in df_f.columns:
        st.subheader("Cruce: Producto vs. Estándar incumplido (Top 10 de cada uno)")
        top_prod = df_f["Producto/Servicio"].value_counts().head(10).index
        top_est = df_f["Estándar incumplido"].value_counts().head(10).index
        cruce = df_f[df_f["Producto/Servicio"].isin(top_prod) & df_f["Estándar incumplido"].isin(top_est)]
        tabla = pd.crosstab(cruce["Producto/Servicio"], cruce["Estándar incumplido"])
        fig = px.imshow(tabla, text_auto=True, aspect="auto", title="Mapa de calor: Producto x Estándar incumplido")
        st.plotly_chart(fig, width="stretch")

    st.divider()

    # ===== SECCIÓN INTERMEDIA: CONSULTA DE FALLAS POR PRODUCTO SELECCIONADO =====
    st.subheader("🔍 Consulta por producto o por tipo de falla")
    st.caption(
        "Elige un producto para ver de inmediato qué fallas tiene (hongo, pérdida de vacío, "
        "burbuja, etc.), o elige un tipo de falla para ver qué productos la presentan más."
    )

    FALLAS_PRODUCTO = [
        "Hongo", "Perdida de vacío", "Inflado", "Burbuja", "Sueroso",
        "Textura", "Color", "Sabor", "Grumos", "Objeto extraño",
        "Temperatura alta", "Perdida de nitrógeno", "Producto sucio", "Olor",
    ]

    modo = st.radio(
        "¿Cómo quieres consultar?",
        ["Por producto", "Por tipo de falla"],
        horizontal=True,
        key="modo_consulta_calidad",
    )

    if "Producto/Servicio" in df_f.columns and "Estándar incumplido" in df_f.columns:
        if modo == "Por producto":
            productos_disponibles = sorted(df_f["Producto/Servicio"].dropna().unique().tolist())
            producto_sel = st.selectbox("Selecciona un producto", productos_disponibles)

            datos_prod = df_f[df_f["Producto/Servicio"] == producto_sel]
            conteo_fallas = datos_prod["Estándar incumplido"].value_counts().reset_index()
            conteo_fallas.columns = ["Falla", "Casos"]

            if conteo_fallas.empty:
                st.info(f"No hay fallas registradas para **{producto_sel}** con los filtros actuales.")
            else:
                falla_top = conteo_fallas.iloc[0]
                unidades_tot = int(datos_prod["Cantidad de unidades"].sum()) if "Cantidad de unidades" in datos_prod.columns else 0
                c1, c2, c3 = st.columns(3)
                c1.metric("Total de casos de este producto", f"{len(datos_prod):,}")
                c2.metric("Unidades Afectadas", f"{unidades_tot:,}")
                c3.metric("Falla más frecuente", falla_top["Falla"], f"{falla_top['Casos']} casos")

                fig = px.bar(
                    conteo_fallas, x="Casos", y="Falla", orientation="h",
                    title=f"Fallas registradas en: {producto_sel}",
                )
                fig.update_yaxes(categoryorder="total ascending")
                st.plotly_chart(fig, width="stretch")

        else:  # Por tipo de falla
            fallas_en_datos = [f for f in FALLAS_PRODUCTO if f in df_f["Estándar incumplido"].unique()]
            otras_fallas = sorted(
                set(df_f["Estándar incumplido"].dropna().unique()) - set(FALLAS_PRODUCTO)
            )
            opciones_falla = fallas_en_datos + otras_fallas
            falla_sel = st.selectbox("Selecciona un tipo de falla", opciones_falla)

            datos_falla = df_f[df_f["Estándar incumplido"] == falla_sel]
            conteo_prod = datos_falla["Producto/Servicio"].value_counts().reset_index()
            conteo_prod.columns = ["Producto/Servicio", "Casos"]

            if conteo_prod.empty:
                st.info(f"No hay productos con la falla **{falla_sel}** en los filtros actuales.")
            else:
                prod_top = conteo_prod.iloc[0]
                unidades_falla = int(datos_falla["Cantidad de unidades"].sum()) if "Cantidad de unidades" in datos_falla.columns else 0
                c1, c2, c3 = st.columns(3)
                c1.metric(f"Total de casos por '{falla_sel}'", f"{len(datos_falla):,}")
                c2.metric("Unidades Afectadas", f"{unidades_falla:,}")
                c3.metric("Producto más afectado", prod_top["Producto/Servicio"], f"{prod_top['Casos']} casos")

                fig = px.bar(
                    conteo_prod.head(15), x="Casos", y="Producto/Servicio", orientation="h",
                    title=f"Productos con falla: {falla_sel} (top 15)",
                )
                fig.update_yaxes(categoryorder="total ascending")
                st.plotly_chart(fig, width="stretch")
        st.divider()

    # ===== SECCIÓN INFERIOR: UNIDADES AFECTADAS POR TIPO DE FALLA Y PRODUCTO =====
    st.subheader("🚨 Unidades Afectadas por Tipo de Falla / Caso y Producto")
    if "Estándar incumplido" in df_f.columns and "Cantidad de unidades" in df_f.columns:
        col_u1, col_u2 = st.columns(2)
        with col_u1:
            df_unidades_falla = df_f.groupby("Estándar incumplido")["Cantidad de unidades"].sum().reset_index()
            df_unidades_falla = df_unidades_falla.sort_values(by="Cantidad de unidades", ascending=False).head(10)
            fig_uf = px.bar(
                df_unidades_falla,
                x="Estándar incumplido",
                y="Cantidad de unidades",
                text="Cantidad de unidades",
                color="Estándar incumplido",
                title="Total de Unidades Afectadas por Falla",
                labels={"Cantidad de unidades": "Unidades Afectadas", "Estándar incumplido": "Tipo de Falla"}
            )
            fig_uf.update_traces(textposition="outside", cliponaxis=False)
            fig_uf.update_layout(showlegend=False, xaxis_tickangle=-45, margin=dict(t=50))
            st.plotly_chart(fig_uf, width="stretch")

        with col_u2:
            if "Producto/Servicio" in df_f.columns:
                st.markdown("**Desglose de Unidades Afectadas por Producto**")
                prods_disponibles = sorted(df_f["Producto/Servicio"].dropna().unique().tolist())
                prod_desglose_sel = st.selectbox(
                    "🔍 Selecciona un producto para filtrar sus unidades afectadas:",
                    prods_disponibles,
                    key="sb_desglose_unidades_producto"
                )
                
                df_desg_prod = df_f[df_f["Producto/Servicio"] == prod_desglose_sel]
                df_unid_prod = df_desg_prod.groupby("Estándar incumplido")["Cantidad de unidades"].sum().reset_index()
                df_unid_prod = df_unid_prod[df_unid_prod["Cantidad de unidades"] > 0].sort_values("Cantidad de unidades", ascending=False)
                
                if df_unid_prod.empty:
                    st.info(f"El producto **{prod_desglose_sel}** no registra unidades afectadas.")
                else:
                    fig_up = px.bar(
                        df_unid_prod,
                        x="Estándar incumplido",
                        y="Cantidad de unidades",
                        color="Estándar incumplido",
                        title=f"Unidades Afectadas por Falla en: {prod_desglose_sel}",
                        text="Cantidad de unidades",
                        labels={"Cantidad de unidades": "Unidades Afectadas", "Estándar incumplido": "Tipo de Falla"}
                    )
                    fig_up.update_traces(textposition="outside", cliponaxis=False)
                    fig_up.update_layout(showlegend=False, xaxis_tickangle=-45, margin=dict(t=50))
                    st.plotly_chart(fig_up, width="stretch")

# ===== TAB 5: POR SOLICITANTE =====
with tab_solicitante:
    st.subheader("🎯 Estándar incumplido por Tipo de Solicitante")
    st.caption(
        "Mismo formato del reporte semanal: primero el estándar incumplido por tipo de "
        "solicitante, y luego qué productos específicos tuvieron cada falla principal."
    )

    if "Tipo de Solicitante" not in df_f.columns or "Estándar incumplido" not in df_f.columns:
        st.info("Faltan columnas necesarias ('Tipo de Solicitante' o 'Estándar incumplido') para esta vista.")
    else:
        solicitantes_disponibles = (
            df_f["Tipo de Solicitante"].value_counts().index.tolist()
        )
        solicitante_sel = st.selectbox("Selecciona el tipo de solicitante", solicitantes_disponibles)

        datos_sol = df_f[df_f["Tipo de Solicitante"] == solicitante_sel]
        conteo_estandar = datos_sol["Estándar incumplido"].value_counts().reset_index()
        conteo_estandar.columns = ["Estándar incumplido", "Casos"]

        if conteo_estandar.empty:
            st.info(f"No hay casos con falla registrada para **{solicitante_sel}** con los filtros actuales.")
        else:
            st.metric(f"Total de casos — {solicitante_sel}", f"{len(datos_sol):,}")

            fig = px.bar(
                conteo_estandar, x="Estándar incumplido", y="Casos",
                title=f"Estándar Incumplido — {solicitante_sel}",
                text="Casos", color="Estándar incumplido",
            )
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(showlegend=False, margin=dict(t=50), xaxis_tickangle=-35)
            fig.update_xaxes(categoryorder="total descending")
            st.plotly_chart(fig, width="stretch")

            st.subheader(f"Productos afectados por cada falla principal — {solicitante_sel}")

            top_fallas = conteo_estandar.head(4)["Estándar incumplido"].tolist()
            cols = st.columns(2)

            for i, falla in enumerate(top_fallas):
                datos_falla_prod = datos_sol[datos_sol["Estándar incumplido"] == falla]
                if "Producto/Servicio" not in datos_falla_prod.columns:
                    continue
                conteo_prod = datos_falla_prod["Producto/Servicio"].value_counts().reset_index()
                conteo_prod.columns = ["Producto/Servicio", "Casos"]
                conteo_prod = conteo_prod.head(12)

                conteo_prod["Prod_Label"] = conteo_prod["Producto/Servicio"].apply(
                    lambda x: str(x)[:22] + "..." if len(str(x)) > 22 else str(x)
                )

                with cols[i % 2]:
                    fig = px.bar(
                        conteo_prod, x="Prod_Label", y="Casos",
                        title=f"{solicitante_sel} — {falla} (top 12 productos)",
                        text="Casos", color="Producto/Servicio",
                        hover_name="Producto/Servicio"
                    )
                    fig.update_traces(textposition="outside", cliponaxis=False)
                    fig.update_layout(showlegend=False, xaxis_title=None, margin=dict(t=50), xaxis_tickangle=-40)
                    fig.update_xaxes(categoryorder="total descending")
                    st.plotly_chart(fig, width="stretch")

# ===== TAB 6: ORIGEN Y UBICACIÓN =====
with tab_ubicacion:
    col1, col2 = st.columns(2)
    with col1:
        if "Origen" in df_f.columns:
            conteo = df_f["Origen"].value_counts().reset_index()
            conteo.columns = ["Origen", "Casos"]
            fig = px.pie(conteo, names="Origen", values="Casos", title="Casos por Origen del reporte", hole=0.4)
            st.plotly_chart(fig, width="stretch")
    with col2:
        if "País" in df_f.columns:
            conteo = df_f["País"].value_counts().reset_index()
            conteo.columns = ["País", "Casos"]
            fig = px.bar(conteo, x="País", y="Casos", title="Casos por País", text="Casos")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(margin=dict(t=50))
            st.plotly_chart(fig, width="stretch")

    if "Ciudad" in df_f.columns:
        st.subheader("Top 15 ciudades con más casos")
        conteo = df_f["Ciudad"].value_counts().reset_index().head(15)
        conteo.columns = ["Ciudad", "Casos"]
        fig = px.bar(conteo, x="Casos", y="Ciudad", orientation="h", text="Casos")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_layout(margin=dict(r=50))
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

# ===== TAB 7: DATOS CRUDOS =====
with tab_datos:
    st.subheader("Datos filtrados")
    st.dataframe(df_f, width="stretch")
    st.download_button(
        "⬇️ Descargar datos filtrados (CSV)",
        df_f.to_csv(index=False).encode("utf-8-sig"),
        file_name="pqrs_filtrado.csv",
        mime="text/csv",
    )