import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import io
import re

st.set_page_config(
    page_title="Monitor Deuda de Gas",
    page_icon="🔥",
    layout="centered",
    initial_sidebar_state="collapsed"
)

st.markdown("""
    <style>
    .block-container { padding-top: 1rem; padding-bottom: 2.5rem; max-width: 720px; }
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 14px;
        padding: 14px 16px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.04);
        margin-bottom: 10px;
    }
    .kpi-title { font-size: 0.82rem; color: #6b7280; font-weight: 600; margin-bottom: 4px; }
    .kpi-value { font-size: 1.45rem; font-weight: 800; color: #111827; }
    .kpi-sub { font-size: 0.78rem; margin-top: 4px; font-weight: 600; }
    .resumen-box {
        background: linear-gradient(135deg, #eff6ff 0%, #f8fafc 100%);
        border-left: 4px solid #2563eb;
        padding: 14px 16px;
        border-radius: 10px;
        font-size: 0.95rem;
        color: #1e293b;
        margin: 12px 0 18px 0;
    }
    </style>
""", unsafe_allow_html=True)

def limpiar_numero(val):
    if pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s.count(",") > 1 and "." not in s:
        partes = s.split(",")
        s = "".join(partes[:-1]) + "." + partes[-1]
    else:
        s = s.replace(".", "").replace(",", ".") if ("," in s and "." in s) else s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0

def normalizar_licenciataria(nombre):
    if pd.isna(nombre):
        return "Sin especificar"
    n = str(nombre).strip().upper()
    mapa = {
        "CAMUZZI GAS DEL SUR": "Camuzzi Gas del Sur",
        "CAMUZZI GAS PAMPEANA": "Camuzzi Gas Pampeana",
        "METROGAS": "Metrogas",
        "NATURGY": "NaturgyBan",
        "GAS NATURAL BAN": "NaturgyBan",
        "GAS DEL CENTRO": "Gas del Centro",
        "GAS CUYANA": "Gas Cuyana",
        "LITORAL GAS": "Litoral Gas",
        "GASNOR": "Gasnor",
        "GASNEA": "Gasnea",
    }
    for clave, limpio in mapa.items():
        if clave in n:
            return limpio
    return str(nombre).strip()

def normalizar_productor(nombre):
    if pd.isna(nombre):
        return "Sin especificar"
    n = re.sub(r'\s+', ' ', str(nombre).strip().upper())
    reglas = (
        (("ENARSA", "ENERGIA ARGENTINA", "INTEGRACION ENERGETICA", "IEASA"), "IEASA (Ex ENARSA)"),
        (("YPF",), "YPF S.A."),
        (("TECPETROL",), "Tecpetrol S.A."),
        (("TOTAL AUSTRAL",), "Total Austral S.A."),
        (("PAMPA", "PETROBRAS"), "Pampa Energía S.A."),
        (("PAN AMERICAN SUR",), "Pan American Sur S.A."),
        (("PAN AMERICAN ENERGY", "PAE"), "Pan American Energy"),
        (("PLUSPETROL",), "Pluspetrol S.A."),
        (("WINTERSHALL",), "Wintershall DEA"),
        (("VISTA",), "Vista Energy"),
        (("SHELL", "O&G"), "Shell Argentina"),
        (("CGC", "COMPAÑIA GENERAL DE COMBUSTIBLES"), "CGC S.A."),
    )
    for claves, limpio in reglas:
        if any(c in n for c in claves):
            return limpio
    return str(nombre).strip()

@st.cache_data(ttl=60)
def cargar_datos(archivo):
    xls = pd.ExcelFile(archivo)
    if "Datos" in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name="Datos")
        df["Licenciataria"] = df["Licenciataria"].apply(normalizar_licenciataria)
        df["Productor"] = df["Productor"].apply(normalizar_productor)
        df["Periodo"] = pd.to_datetime(df["Periodo"]).dt.strftime("%Y-%m-%d")
        return df

    hoja_base = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
    df_raw = pd.read_excel(xls, sheet_name=hoja_base).dropna(how="all").copy()
    cols = [str(c).strip() for c in df_raw.columns]
    df_raw.columns = cols

    col_lic = next((c for c in cols if "licenciataria" in c.lower() or "distribuidora" in c.lower()), cols[0])
    col_prod = next((c for c in cols if "productor" in c.lower()), cols[1])
    col_per = next((c for c in cols if "periodo" in c.lower() or "fecha" in c.lower()), cols[2])
    col_stock = next((c for c in cols if "stock" in c.lower() or "total" in c.lower()), cols[3])
    col_venc = next((c for c in cols if "vencida" in c.lower() and "no" not in c.lower()), cols[4])
    col_novenc = next((c for c in cols if "no vencida" in c.lower()), cols[5])

    df = pd.DataFrame()
    df["Licenciataria"] = df_raw[col_lic].apply(normalizar_licenciataria)
    df["Productor"] = df_raw[col_prod].apply(normalizar_productor)
    df["Periodo"] = pd.to_datetime(df_raw[col_per], errors="coerce").dt.strftime("%Y-%m-%d")
    df = df.dropna(subset=["Periodo"])

    df["Stock final deuda"] = df_raw[col_stock].apply(limpiar_numero)
    df["Vencida"] = df_raw[col_venc].apply(limpiar_numero)
    df["No Vencida"] = df_raw[col_novenc].apply(limpiar_numero)

    df = df.groupby(["Licenciataria", "Productor", "Periodo"], as_index=False).sum()
    df["Diferencia"] = df["Stock final deuda"] - (df["Vencida"] + df["No Vencida"])
    df["Alerta"] = df.apply(
        lambda r: "Stock negativo" if r["Stock final deuda"] < -1
        else ("Componente negativo" if (r["Vencida"] < -1 or r["No Vencida"] < -1)
        else ("No cuadra" if abs(r["Diferencia"]) > 10 else "OK")),
        axis=1
    )
    return df

def formatear_pesos(valor):
    abs_v = abs(valor)
    if abs_v >= 1e9:
        return f"${valor/1e9:,.1f} mil M"
    return f"${valor/1e6:,.1f} M"

st.markdown("## 🔥 Deuda de Deuda con Productores")
st.caption("Visualizador interactivo · Actualizable desde tu Excel")

with st.expander("📂 Cargar o actualizar archivo Excel (.xlsx)"):
    archivo_subido = st.file_uploader("Seleccioná tu archivo Excel", type=("xlsx",))

try:
    fuente = archivo_subido if archivo_subido is not None else "Deuda productores.xlsx"
    df = cargar_datos(fuente)
except Exception:
    st.info("👆 Tocá arriba en **Cargar o actualizar archivo Excel** y subí tu archivo `.xlsx` para ver los gráficos.")
    st.stop()

periodos = sorted(df["Periodo"].unique(), reverse=True)
periodo_sel = st.selectbox("📅 Mes de consulta", periodos, index=0)

col_f1, col_f2 = st.columns(2)
with col_f1:
    lista_lics = ["Todas las distribuidoras", "Grupo Camuzzi (Sur + Pampeana)"] + sorted(df["Licenciataria"].unique().tolist())
    lic_sel = st.selectbox("🏢 ¿Quién debe? (Distribuidora)", lista_lics, index=0)

with col_f2:
    lista_prods = ["Todos los productores"] + sorted(df["Productor"].unique().tolist())
    prod_sel = st.selectbox("⛽ ¿A quién le debe? (Productor)", lista_prods, index=0)

df_filtrado = df.copy()
if lic_sel == "Grupo Camuzzi (Sur + Pampeana)":
    df_filtrado = df_filtrado[df_filtrado["Licenciataria"].str.contains("Camuzzi", case=False)]
elif lic_sel != "Todas las distribuidoras":
    df_filtrado = df_filtrado[df_filtrado["Licenciataria"] == lic_sel]

if prod_sel != "Todos los productores":
    df_filtrado = df_filtrado[df_filtrado["Productor"] == prod_sel]

df_mes = df_filtrado[df_filtrado["Periodo"] == periodo_sel]

total_deuda = df_mes["Stock final deuda"].sum()
total_vencida = df_mes["Vencida"].sum()
total_al_dia = df_mes["No Vencida"].sum()
pct_atraso = (total_vencida / total_deuda * 100) if total_deuda > 0 else 0.0

if pct_atraso < 20:
    semaforo = "🟢 Nivel bajo"
    color_mora = "#16a34a"
elif pct_atraso < 40:
    semaforo = "🟡 Nivel moderado"
    color_mora = "#d97706"
else:
    semaforo = "🔴 Nivel alto"
    color_mora = "#dc2626"

st.markdown(f"""
<div class="resumen-box">
    💡 <b>En resumen ({periodo_sel}):</b> <b>{lic_sel}</b> registra una deuda total de 
    <b>{formatear_pesos(total_deuda)}</b> con <b>{prod_sel}</b>. 
    El <b>{pct_atraso:.1f}%</b> está atrasado ({semaforo}).
</div>
""", unsafe_allow_html=True)

c1, c2 = st.columns(2)
with c1:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-title">💰 DEUDA TOTAL</div>
        <div class="kpi-value">{formatear_pesos(total_deuda)}</div>
        <div class="kpi-sub" style="color:#4b5563;">Saldo acumulado al cierre</div>
    </div>
    """, unsafe_allow_html=True)
with c2:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-title">⏱️ NIVEL DE ATRASO</div>
        <div class="kpi-value" style="color:{color_mora};">{pct_atraso:.1f}%</div>
        <div class="kpi-sub" style="color:{color_mora};">{semaforo}</div>
    </div>
    """, unsafe_allow_html=True)

c3, c4 = st.columns(2)
with c3:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-title">🚨 ATRASADA (VENCIDA)</div>
        <div class="kpi-value" style="color:#dc2626;">{formatear_pesos(total_vencida)}</div>
        <div class="kpi-sub" style="color:#dc2626;">Plazo de pago cumplido</div>
    </div>
    """, unsafe_allow_html=True)
with c4:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-title">✅ AL DÍA (POR VENCER)</div>
        <div class="kpi-value" style="color:#2563eb;">{formatear_pesos(total_al_dia)}</div>
        <div class="kpi-sub" style="color:#2563eb;">Dentro de plazo normal</div>
    </div>
    """, unsafe_allow_html=True)

st.divider()

st.subheader("📈 Evolución en el tiempo")
evol = df_filtrado.groupby("Periodo")[["Stock final deuda", "Vencida", "No Vencida"]].sum().reset_index().tail(14)
evol["Atraso %"] = evol.apply(lambda r: (r["Vencida"] / r["Stock final deuda"] * 100) if r["Stock final deuda"] > 0 else 0, axis=1)

fig_evol = go.Figure()
fig_evol.add_trace(go.Bar(
    x=evol["Periodo"], y=evol["No Vencida"]/1e9,
    name="Al día (Por vencer)", marker_color="#3b82f6"
))
fig_evol.add_trace(go.Bar(
    x=evol["Periodo"], y=evol["Vencida"]/1e9,
    name="Atrasada (Vencida)", marker_color="#ef4444"
))
fig_evol.add_trace(go.Scatter(
    x=evol["Periodo"], y=evol["Atraso %"],
    name="% Atraso", yaxis="y2", mode="lines+markers",
    line=dict(color="#111827", width=2.5)
))

fig_evol.update_layout(

    barmode="stack",
    yaxis=dict(title="Miles de Millones $"),
    yaxis2=dict(title="% Atraso", overlaying="y", side="right", range=(0, 100), showgrid=False),
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
    margin=dict(l=0, r=0, t=30, b=0),
    height=330
)
st.plotly_chart(fig_evol, use_container_width=True, config={"displayModeBar": False, "staticPlot": True})

st.subheader("🍩 ¿Cómo se reparte esta deuda?")
if lic_sel in ("Todas las distribuidoras", "Grupo Camuzzi (Sur + Pampeana)"):
    grupo_col = "Licenciataria"
else:
    grupo_col = "Productor"

df_pie = df_mes[df_mes["Stock final deuda"] > 0].groupby(grupo_col)["Stock final deuda"].sum().reset_index()
df_pie = df_pie.sort_values("Stock final deuda", ascending=False)

if len(df_pie) > 6:
    top6 = df_pie.head(6)
    otros = pd.DataFrame({grupo_col: ["Otros"], "Stock final deuda": [df_pie.iloc[6:]["Stock final deuda"].sum()]})
    df_pie = pd.concat([top6, otros], ignore_index=True)

fig_donut = px.pie(
    df_pie, values="Stock final deuda", names=grupo_col,
    hole=0.52, color_discrete_sequence=px.colors.qualitative.Set2
)
fig_donut.update_traces(textposition="inside", textinfo="percent+label")
fig_donut.update_layout(showlegend=False, margin=dict(l=0, r=0, t=10, b=10), height=320)
st.plotly_chart(fig_donut, use_container_width=True, config={"displayModeBar": False, "staticPlot": True})

st.subheader("🏆 Ranking detallado (Top 10)")
col_rank = "Productor" if lic_sel != "Todas las distribuidoras" else "Licenciataria"
if prod_sel != "Todos los productores":
    col_rank = "Licenciataria"

df_rank = df_mes.groupby(col_rank)[["Stock final deuda", "Vencida"]].sum().reset_index()
df_rank = df_rank[df_rank["Stock final deuda"] > 0].sort_values("Stock final deuda", ascending=True).tail(10)
df_rank["% Atraso"] = (df_rank["Vencida"] / df_rank["Stock final deuda"] * 100).clip(0, 100)
df_rank["Monto_MM"] = df_rank["Stock final deuda"] / 1e9

fig_bar = px.bar(
    df_rank, x="Monto_MM", y=col_rank, orientation="h",
    color="% Atraso", color_continuous_scale=("#3b82f6", "#f59e0b", "#dc2626"),
    range_color=(0, 100), text_auto=".1f",
    labels={"Monto_MM": "Miles de Millones $", col_rank: ""}
)
fig_bar.update_layout(margin=dict(l=0, r=10, t=10, b=0), height=360)
st.plotly_chart(fig_bar, use_container_width=True, config={"displayModeBar": False, "staticPlot": True})

with st.expander("🔍 Control de calidad de datos y descarga de Excel limpio"):
    alertas = df_mes[df_mes["Alerta"] != "OK"]
    if alertas.empty:
        st.success("✅ Todos los números de esta selección cuadran sin inconsistencias.")
    else:
        st.warning(f"Se encontraron **{len(alertas)} registros** con observaciones contables en este filtro:")
        st.dataframe(
            alertas[["Licenciataria", "Productor", "Stock final deuda", "Vencida", "Alerta"]],
            use_container_width=True, hide_index=True
        )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Datos", index=False)
    st.download_button(
        label="⬇️ Descargar Excel limpio y unificado (.xlsx)",
        data=buffer.getvalue(),
        file_name=f"Deuda_Gas_Limpia_{periodo_sel}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    
