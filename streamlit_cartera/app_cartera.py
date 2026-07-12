from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Dict, Iterable, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from sklearn.metrics import roc_auc_score, roc_curve


# =============================================================================
# CONFIGURACIÓN
# =============================================================================

st.set_page_config(
    page_title="Financiera Andina | Diagnóstico de cartera",
    page_icon="◼",
    layout="wide",
    initial_sidebar_state="expanded",
)

RUTA_PROYECTO = Path(r"C:\Users\mmerchan\Desktop\MODELO CARTERA")
NOMBRE_ARCHIVO = "Base_Cartera_Simulada.xlsx"

ORDEN_TRAMOS = {
    "AL_DIA": 0,
    "M1_1_30": 1,
    "M2_31_60": 2,
    "M3_61_90": 3,
    "M4_91_120": 4,
    "M5_121_150": 5,
    "CASTIGO": 6,
}

ETIQUETAS_TRAMOS = {
    "AL_DIA": "Al día",
    "M1_1_30": "M1 · 1–30",
    "M2_31_60": "M2 · 31–60",
    "M3_61_90": "M3 · 61–90",
    "M4_91_120": "M4 · 91–120",
    "M5_121_150": "M5 · 121–150",
    "CASTIGO": "Castigo",
}

# Paleta única azul–grafito
C = {
    "ink": "#0B132B",
    "navy": "#132238",
    "blue_900": "#173B57",
    "blue_800": "#1F4E6D",
    "blue_700": "#2D6485",
    "blue_600": "#3E7A9D",
    "blue_500": "#5C91AE",
    "blue_400": "#7AA8BF",
    "blue_300": "#A8C5D4",
    "blue_200": "#CFDFE8",
    "blue_100": "#E9F1F5",
    "blue_050": "#F5F8FA",
    "white": "#FFFFFF",
    "muted": "#64748B",
    "border": "#DCE6EC",
}

# Paleta ejecutiva para gráficos.
# La interfaz permanece azul–grafito; los gráficos usan colores diferenciados.
CHART_PALETTE = [
    "#2F6690",  # azul
    "#2A9D8F",  # verde petróleo
    "#6D597A",  # púrpura
    "#E9C46A",  # dorado
    "#F4A261",  # naranja suave
    "#E76F51",  # coral
    "#588157",  # verde sobrio
    "#7D8597",  # gris azulado
    "#A06CD5",  # violeta
    "#457B9D",  # azul medio
    "#BC6C25",  # ocre
    "#4C956C",  # verde medio
]

TRAMO_COLOR = {
    "Al día": "#2A9D8F",
    "M1 · 1–30": "#E9C46A",
    "M2 · 31–60": "#F4A261",
    "M3 · 61–90": "#E76F51",
    "M4 · 91–120": "#A06CD5",
    "M5 · 121–150": "#6D597A",
    "Castigo": "#3D405B",
}

PRIORIDAD_COLOR = {
    1: "#3D405B",
    2: "#6D597A",
    3: "#E76F51",
    4: "#F4A261",
    5: "#E9C46A",
    6: "#2A9D8F",
    7: "#7D8597",
    9: "#B8C4CE",
}


# =============================================================================
# ESTILO
# =============================================================================

st.markdown(
    f"""
    <style>
        html, body, [class*="css"] {{
            font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
        }}

        .stApp {{
            background:
                radial-gradient(circle at top right, rgba(92,145,174,0.09), transparent 28%),
                {C["blue_050"]};
        }}

        .main .block-container {{
            max-width: 1480px;
            padding-top: 1.1rem;
            padding-bottom: 2.5rem;
        }}

        [data-testid="stSidebar"] {{
            background: {C["blue_050"]};
            border-right: 1px solid {C["border"]};
        }}

        [data-testid="stSidebar"] > div:first-child {{
            padding-top: 1.1rem;
        }}

        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] h1,
        [data-testid="stSidebar"] h2,
        [data-testid="stSidebar"] h3 {{
            color: {C["navy"]} !important;
        }}

        [data-testid="stSidebar"] .stCaption {{
            color: {C["muted"]} !important;
        }}

        [data-testid="stSidebar"] [data-baseweb="select"] > div,
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section {{
            background: {C["white"]};
            border: 1px solid {C["border"]};
            border-radius: 12px;
        }}

        [data-testid="stSidebar"] [data-baseweb="tag"] {{
            background: {C["blue_700"]};
            color: white !important;
            border-radius: 8px;
        }}

        [data-testid="stSidebar"] [data-testid="stFileUploader"] section button {{
            background: {C["blue_700"]} !important;
            color: white !important;
            border: 1px solid {C["blue_700"]} !important;
            border-radius: 9px !important;
            font-weight: 700 !important;
            opacity: 1 !important;
        }}

        [data-testid="stSidebar"] [data-testid="stFileUploader"] section button:hover {{
            background: {C["blue_800"]} !important;
            border-color: {C["blue_800"]} !important;
            color: white !important;
        }}

        [data-testid="stSidebar"] [data-testid="stFileUploader"] section small,
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section span,
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section div {{
            color: {C["muted"]} !important;
        }}

        [data-testid="stSidebar"] [data-testid="stFileUploader"] section button span,
        [data-testid="stSidebar"] [data-testid="stFileUploader"] section button div {{
            color: white !important;
        }}

        [data-testid="stSidebar"] .stMultiSelect [data-baseweb="select"] {{
            background: {C["white"]};
        }}

        .hero {{
            background: linear-gradient(135deg, {C["navy"]} 0%, {C["blue_800"]} 100%);
            color: white;
            border-radius: 20px;
            padding: 30px 34px;
            margin-bottom: 18px;
            box-shadow: 0 18px 44px rgba(11,19,43,0.14);
            position: relative;
            overflow: hidden;
        }}

        .hero::after {{
            content: "";
            position: absolute;
            width: 260px;
            height: 260px;
            border-radius: 50%;
            right: -90px;
            top: -110px;
            background: rgba(255,255,255,0.06);
        }}

        .hero-kicker {{
            text-transform: uppercase;
            letter-spacing: 0.12em;
            font-size: 0.74rem;
            opacity: 0.78;
            font-weight: 700;
            margin-bottom: 10px;
        }}

        .hero h1 {{
            margin: 0;
            font-size: 2.15rem;
            line-height: 1.14;
            letter-spacing: -0.02em;
        }}

        .hero p {{
            margin: 10px 0 0 0;
            color: #DDEAF0;
            font-size: 1rem;
        }}

        .section-kicker {{
            text-transform: uppercase;
            color: {C["blue_700"]};
            letter-spacing: 0.12em;
            font-size: 0.72rem;
            font-weight: 800;
            margin-top: 0.6rem;
        }}

        .section-title {{
            color: {C["navy"]};
            font-size: 1.42rem;
            font-weight: 800;
            margin: 0.15rem 0 0.9rem 0;
            letter-spacing: -0.01em;
        }}

        .metric-card {{
            background: rgba(255,255,255,0.96);
            border: 1px solid {C["border"]};
            border-radius: 16px;
            padding: 18px 19px;
            min-height: 126px;
            box-shadow: 0 8px 24px rgba(19,34,56,0.06);
            transition: transform 0.16s ease, box-shadow 0.16s ease;
        }}

        .metric-card:hover {{
            transform: translateY(-2px);
            box-shadow: 0 12px 30px rgba(19,34,56,0.09);
        }}

        .metric-label {{
            color: {C["muted"]};
            font-size: 0.76rem;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: 0.06em;
        }}

        .metric-value {{
            color: {C["navy"]};
            font-size: 1.95rem;
            line-height: 1;
            font-weight: 850;
            margin-top: 10px;
        }}

        .metric-note {{
            color: #78909C;
            font-size: 0.80rem;
            margin-top: 11px;
            line-height: 1.25;
        }}

        .chip-row {{
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin: 4px 0 24px 0;
        }}

        .chip {{
            display: inline-flex;
            align-items: center;
            padding: 7px 11px;
            border-radius: 999px;
            background: {C["blue_100"]};
            border: 1px solid {C["blue_200"]};
            color: {C["blue_800"]};
            font-size: 0.77rem;
            font-weight: 700;
        }}

        .insight {{
            background: rgba(255,255,255,0.98);
            border: 1px solid {C["border"]};
            border-left: 5px solid {C["blue_700"]};
            border-radius: 14px;
            padding: 16px 18px;
            color: {C["navy"]};
            box-shadow: 0 8px 22px rgba(19,34,56,0.05);
            margin: 10px 0 16px 0;
        }}

        .insight strong {{
            color: {C["blue_800"]};
        }}

        .stTabs [data-baseweb="tab-list"] {{
            gap: 8px;
            background: transparent;
            border-bottom: 1px solid {C["border"]};
        }}

        .stTabs [data-baseweb="tab"] {{
            height: 44px;
            border-radius: 10px 10px 0 0;
            padding: 0 16px;
            color: {C["muted"]};
            font-weight: 700;
        }}

        .stTabs [aria-selected="true"] {{
            background: {C["blue_100"]};
            color: {C["blue_800"]} !important;
        }}

        div[data-testid="stDataFrame"] {{
            border-radius: 14px;
            overflow: hidden;
            border: 1px solid {C["border"]};
            background: white;
        }}

        div[data-testid="stExpander"] {{
            border: 1px solid {C["border"]};
            background: rgba(255,255,255,0.96);
            border-radius: 12px;
        }}

        .decision-card {{
            background: white;
            border: 1px solid {C["border"]};
            border-radius: 14px;
            padding: 16px 18px;
            min-height: 130px;
        }}

        .decision-number {{
            color: {C["blue_700"]};
            font-weight: 900;
            font-size: 0.82rem;
            letter-spacing: 0.06em;
            text-transform: uppercase;
        }}

        .decision-title {{
            color: {C["navy"]};
            font-size: 1rem;
            font-weight: 800;
            margin-top: 5px;
        }}

        .decision-text {{
            color: {C["muted"]};
            font-size: 0.83rem;
            margin-top: 8px;
            line-height: 1.35;
        }}

        .footer {{
            text-align: center;
            color: #8AA0AD;
            font-size: 0.76rem;
            padding-top: 1.8rem;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


# =============================================================================
# FUNCIONES
# =============================================================================

def localizar_archivo() -> Path | None:
    candidatos = [
        RUTA_PROYECTO / NOMBRE_ARCHIVO,
        Path.cwd() / NOMBRE_ARCHIVO,
        Path(__file__).resolve().parent / NOMBRE_ARCHIVO,
    ]
    return next((ruta for ruta in candidatos if ruta.exists()), None)


@st.cache_data(show_spinner=False)
def leer_excel_ruta(ruta: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    cartera = pd.read_excel(ruta, sheet_name="Cartera_Base")
    panel = pd.read_excel(ruta, sheet_name="Panel_Mora")
    return cartera, panel


@st.cache_data(show_spinner=False)
def leer_excel_bytes(contenido: bytes) -> Tuple[pd.DataFrame, pd.DataFrame]:
    buffer = BytesIO(contenido)
    cartera = pd.read_excel(buffer, sheet_name="Cartera_Base")
    buffer.seek(0)
    panel = pd.read_excel(buffer, sheet_name="Panel_Mora")
    return cartera, panel


def preparar_datos(
    cartera: pd.DataFrame,
    panel: pd.DataFrame,
) -> Dict[str, object]:
    cartera = cartera.copy()
    panel = panel.copy()

    for col in ["id_credito", "cosecha", "producto", "zona"]:
        cartera[col] = cartera[col].astype("string").str.strip()

    for col in ["id_credito", "cosecha", "mes_calendario", "tramo_mora"]:
        panel[col] = panel[col].astype("string").str.strip()

    for col in ["monto_desembolsado", "plazo_meses", "score_originacion"]:
        cartera[col] = pd.to_numeric(cartera[col], errors="coerce")

    for col in ["mob", "dias_mora", "saldo_capital"]:
        panel[col] = pd.to_numeric(panel[col], errors="coerce")

    cartera["fecha_cosecha"] = pd.to_datetime(
        cartera["cosecha"] + "-01",
        errors="coerce",
    )
    cartera["anio_cosecha"] = cartera["cosecha"].str[:4]

    panel["fecha_mes"] = pd.to_datetime(
        panel["mes_calendario"] + "-01",
        errors="coerce",
    )
    panel["tramo_orden"] = panel["tramo_mora"].map(ORDEN_TRAMOS)

    panel = (
        panel.merge(
            cartera[
                [
                    "id_credito",
                    "producto",
                    "zona",
                    "monto_desembolsado",
                    "plazo_meses",
                    "score_originacion",
                ]
            ],
            on="id_credito",
            how="left",
            validate="many_to_one",
        )
        .sort_values(["id_credito", "mob"])
        .reset_index(drop=True)
    )

    max_mob = panel.groupby("id_credito")["mob"].max()

    peor_mora_mob3 = (
        panel.loc[panel["mob"].le(3)]
        .groupby("id_credito")["dias_mora"]
        .max()
        .gt(30)
        .astype("boolean")
    )

    tabla_creditos = cartera.copy()
    tabla_creditos["bad30_mob3"] = (
        tabla_creditos["id_credito"]
        .map(peor_mora_mob3)
        .astype("boolean")
    )

    elegible = (
        tabla_creditos["id_credito"]
        .map(max_mob)
        .ge(3)
        .fillna(False)
    )
    tabla_creditos.loc[~elegible, "bad30_mob3"] = pd.NA

    fecha_corte = panel["fecha_mes"].max()
    foto_cierre = panel.loc[panel["fecha_mes"].eq(fecha_corte)].copy()

    panel["en_mora"] = panel["tramo_orden"].gt(0)
    mora_anterior = panel.groupby("id_credito")["en_mora"].shift(fill_value=False)
    panel["inicio_episodio"] = panel["en_mora"] & ~mora_anterior

    episodios = (
        panel.groupby("id_credito", as_index=False)
        .agg(
            episodios_mora=("inicio_episodio", "sum"),
            max_dias_mora=("dias_mora", "max"),
        )
    )

    foto_cierre = foto_cierre.merge(
        episodios,
        on="id_credito",
        how="left",
        validate="one_to_one",
    )
    foto_cierre["reincidente"] = foto_cierre["episodios_mora"].ge(2)

    umbral_saldo_alto = foto_cierre["saldo_capital"].quantile(0.75)
    foto_cierre["saldo_alto"] = foto_cierre["saldo_capital"].ge(umbral_saldo_alto)

    panel["tramo_siguiente"] = panel.groupby("id_credito")["tramo_mora"].shift(-1)
    panel["mob_siguiente"] = panel.groupby("id_credito")["mob"].shift(-1)

    transiciones = panel.loc[
        panel["tramo_siguiente"].notna()
        & panel["mob_siguiente"].eq(panel["mob"] + 1)
    ].copy()

    return {
        "cartera": cartera,
        "panel": panel,
        "tabla_creditos": tabla_creditos,
        "foto_cierre": foto_cierre,
        "transiciones": transiciones,
        "fecha_corte": fecha_corte,
    }


def filtrar_creditos(
    tabla: pd.DataFrame,
    productos: Iterable[str],
    zonas: Iterable[str],
    cosechas: Iterable[str],
) -> pd.DataFrame:
    return tabla.loc[
        tabla["producto"].isin(productos)
        & tabla["zona"].isin(zonas)
        & tabla["cosecha"].isin(cosechas)
    ].copy()


def tasa_transicion(
    data: pd.DataFrame,
    origen: str,
    destino: str,
) -> Tuple[float, int]:
    base = data.loc[data["tramo_mora"].eq(origen)]
    if len(base) == 0:
        return np.nan, 0
    return base["tramo_siguiente"].eq(destino).mean(), len(base)


def asignar_segmento(fila: pd.Series) -> str:
    tramo = fila["tramo_mora"]
    score = fila["score_originacion"]
    reincidente = fila["reincidente"]
    saldo_alto = fila["saldo_alto"]

    if tramo == "AL_DIA":
        return "Preventivo riesgo" if score < 550 or reincidente else "Monitoreo"

    if tramo == "M1_1_30":
        if score < 550 or reincidente or saldo_alto:
            return "M1 intensivo"
        if score >= 650 and not reincidente:
            return "M1 digital"
        return "M1 llamada"

    if tramo == "M2_31_60":
        return "M2 prioritario" if saldo_alto or score < 550 or reincidente else "M2 estándar"

    if tramo in ["M3_61_90", "M4_91_120"]:
        return "Campo alta exposición" if saldo_alto else "Campo negociación"

    if tramo == "M5_121_150":
        return "Prelegal"

    if tramo == "CASTIGO":
        return "Recuperación castigo"

    return "Revisar"


def card(etiqueta: str, valor: str, nota: str) -> None:
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="metric-label">{etiqueta}</div>
            <div class="metric-value">{valor}</div>
            <div class="metric-note">{nota}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def ayuda(titulo: str, texto: str) -> None:
    if mostrar_explicaciones:
        with st.expander(f"Guía de lectura · {titulo}", expanded=False):
            st.markdown(texto)


def formato_figura(fig: go.Figure, altura: int = 420) -> go.Figure:
    fig.update_layout(
        height=altura,
        margin=dict(l=20, r=20, t=58, b=20),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor=C["white"],
        font=dict(color=C["navy"], family="Inter, Arial"),
        title_font=dict(color=C["navy"], size=18),
        hoverlabel=dict(bgcolor=C["white"]),
        colorway=CHART_PALETTE,
        legend_title_text="",
    )
    fig.update_xaxes(showgrid=False, linecolor=C["border"])
    fig.update_yaxes(gridcolor=C["blue_100"], zeroline=False)
    return fig


def decision(numero: str, titulo: str, texto: str) -> None:
    st.markdown(
        f"""
        <div class="decision-card">
            <div class="decision-number">{numero}</div>
            <div class="decision-title">{titulo}</div>
            <div class="decision-text">{texto}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# =============================================================================
# CARGA
# =============================================================================

st.sidebar.markdown("## Fuente de datos")
archivo_subido = st.sidebar.file_uploader(
    "Seleccionar archivo Excel",
    type=["xlsx"],
    help="Debe contener las hojas Cartera_Base y Panel_Mora.",
)

try:
    if archivo_subido is not None:
        cartera_raw, panel_raw = leer_excel_bytes(archivo_subido.getvalue())
        fuente = "Archivo cargado"
    else:
        archivo_local = localizar_archivo()
        if archivo_local is None:
            st.error(
                "No se encontró Base_Cartera_Simulada.xlsx. "
                "Carga el archivo desde la barra lateral."
            )
            st.stop()

        cartera_raw, panel_raw = leer_excel_ruta(str(archivo_local))
        fuente = str(archivo_local)

    datos = preparar_datos(cartera_raw, panel_raw)

except Exception as exc:
    st.error(f"No fue posible procesar el archivo: {exc}")
    st.stop()

cartera = datos["cartera"]
panel = datos["panel"]
tabla_creditos = datos["tabla_creditos"]
foto_cierre = datos["foto_cierre"]
transiciones = datos["transiciones"]
fecha_corte = datos["fecha_corte"]


# =============================================================================
# FILTROS
# =============================================================================

# Las explicaciones se muestran siempre.
mostrar_explicaciones = True

st.sidebar.markdown("---")
st.sidebar.markdown("## Filtros")

productos_disp = sorted(tabla_creditos["producto"].dropna().unique())
zonas_disp = sorted(tabla_creditos["zona"].dropna().unique())
cosechas_disp = sorted(tabla_creditos["cosecha"].dropna().unique())

productos = st.sidebar.multiselect(
    "Producto",
    productos_disp,
    default=productos_disp,
)

zonas = st.sidebar.multiselect(
    "Zona",
    zonas_disp,
    default=zonas_disp,
)

cosechas = st.sidebar.multiselect(
    "Cosecha",
    cosechas_disp,
    default=cosechas_disp,
)

if not productos or not zonas or not cosechas:
    st.warning("Selecciona al menos un producto, una zona y una cosecha.")
    st.stop()

creditos_filtrados = filtrar_creditos(
    tabla_creditos,
    productos,
    zonas,
    cosechas,
)

ids = creditos_filtrados["id_credito"].unique()

panel_filtrado = panel.loc[panel["id_credito"].isin(ids)].copy()
foto_filtrada = foto_cierre.loc[foto_cierre["id_credito"].isin(ids)].copy()
trans_filtradas = transiciones.loc[transiciones["id_credito"].isin(ids)].copy()

st.sidebar.markdown("---")
st.sidebar.caption(f"Fuente: {fuente}")
st.sidebar.caption(f"Corte: {fecha_corte:%Y-%m}")


# =============================================================================
# ENCABEZADO Y KPIs
# =============================================================================

st.markdown(
    f"""
    <div class="hero">
        <div class="hero-kicker">Financiera Andina · Comité de Riesgos</div>
        <h1>Diagnóstico de cartera y plan de acción</h1>
        <p>Cartera de consumo · Corte {fecha_corte:%B %Y}</p>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="chip-row">
        <div class="chip">Cosechas recientes sin deterioro general</div>
        <div class="chip">Score con discriminación moderada</div>
        <div class="chip">M1 concentra la principal oportunidad</div>
    </div>
    """,
    unsafe_allow_html=True,
)

creditos_totales = foto_filtrada["id_credito"].nunique()
creditos_mora = int(foto_filtrada["tramo_orden"].gt(0).sum())
porc_mora = creditos_mora / creditos_totales if creditos_totales else np.nan

saldo_total = foto_filtrada["saldo_capital"].sum()
saldo_mora = foto_filtrada.loc[
    foto_filtrada["tramo_orden"].gt(0),
    "saldo_capital",
].sum()
porc_saldo_mora = saldo_mora / saldo_total if saldo_total else np.nan

base_mob3 = creditos_filtrados.loc[
    creditos_filtrados["bad30_mob3"].notna()
].copy()

bad30 = (
    base_mob3["bad30_mob3"].astype("Float64").mean()
    if len(base_mob3)
    else np.nan
)

cura_m1, n_m1 = tasa_transicion(
    trans_filtradas,
    "M1_1_30",
    "AL_DIA",
)
roll_m1_m2, _ = tasa_transicion(
    trans_filtradas,
    "M1_1_30",
    "M2_31_60",
)

if len(base_mob3) and base_mob3["bad30_mob3"].astype(int).nunique() == 2:
    auc = roc_auc_score(
        base_mob3["bad30_mob3"].astype(int),
        -base_mob3["score_originacion"],
    )
else:
    auc = np.nan

st.markdown('<div class="section-kicker">Vista general</div>', unsafe_allow_html=True)
st.markdown('<div class="section-title">Resumen ejecutivo</div>', unsafe_allow_html=True)

r1 = st.columns(4)
with r1[0]:
    card(
        "Créditos en mora",
        f"{creditos_mora:,}",
        f"{porc_mora:.1%} de {creditos_totales:,} créditos",
    )
with r1[1]:
    card(
        "Saldo en mora",
        f"${saldo_mora:,.0f}",
        f"{porc_saldo_mora:.1%} del saldo vigente",
    )
with r1[2]:
    card(
        "Bad30 a MOB 3",
        f"{bad30:.1%}" if pd.notna(bad30) else "N/D",
        f"{len(base_mob3):,} créditos comparables",
    )
with r1[3]:
    card(
        "AUC del score",
        f"{auc:.3f}" if pd.notna(auc) else "N/D",
        "Capacidad actual de discriminación",
    )

r2 = st.columns(4)
with r2[0]:
    card(
        "Cura M1",
        f"{cura_m1:.1%}" if pd.notna(cura_m1) else "N/D",
        f"{n_m1:,} transiciones observadas",
    )
with r2[1]:
    card(
        "Roll M1 → M2",
        f"{roll_m1_m2:.1%}" if pd.notna(roll_m1_m2) else "N/D",
        "Principal punto de contención",
    )
with r2[2]:
    stock_m1 = int(foto_filtrada["tramo_mora"].eq("M1_1_30").sum())
    card(
        "Stock actual M1",
        f"{stock_m1:,}",
        "Casos para intervención temprana",
    )
with r2[3]:
    score_bajo = int(foto_filtrada["score_originacion"].lt(550).sum())
    card(
        "Score < 550",
        f"{score_bajo:,}",
        "Universo de revisión reforzada",
    )

ayuda(
    "Indicadores principales",
    """
- **Bad30 a MOB 3:** porcentaje que alcanzó más de 30 días de mora en sus primeros tres meses.
- **Cura M1:** proporción de casos M1 que volvió a estar al día al mes siguiente.
- **Roll M1 → M2:** proporción de casos que avanzó de 1–30 a 31–60 días de mora.
- **AUC:** 0,50 equivale a azar; valores entre 0,60 y 0,70 suelen interpretarse como discriminación moderada.
- **Saldo en mora:** exposición vigente, no pérdida definitiva.
    """,
)


# =============================================================================
# NAVEGACIÓN
# =============================================================================

tabs = st.tabs(
    [
        "Resumen",
        "Cosechas",
        "Cobranza",
        "Score",
        "Política e impacto",
        "Cartera priorizada",
    ]
)


# =============================================================================
# RESUMEN
# =============================================================================

with tabs[0]:
    ayuda(
        "Resumen de cartera",
        """
- El porcentaje de créditos en mora mide frecuencia.
- El porcentaje del saldo en mora mide exposición monetaria.
- Las tasas por producto y zona son descriptivas y deben leerse junto al tamaño de muestra.
        """,
    )

    stock = (
        foto_filtrada.groupby("tramo_mora", as_index=False)
        .agg(
            creditos=("id_credito", "nunique"),
            saldo=("saldo_capital", "sum"),
        )
    )
    stock["orden"] = stock["tramo_mora"].map(ORDEN_TRAMOS)
    stock = stock.sort_values("orden")
    stock["tramo"] = stock["tramo_mora"].map(ETIQUETAS_TRAMOS)

    c1, c2 = st.columns([1.15, 1])

    with c1:
        fig = px.bar(
            stock,
            x="tramo",
            y="saldo",
            color="tramo",
            color_discrete_map=TRAMO_COLOR,
            text_auto=".2s",
            title="Saldo vigente por tramo",
        )
        fig.update_layout(showlegend=False)
        fig.update_xaxes(title="")
        fig.update_yaxes(title="Saldo de capital")
        st.plotly_chart(formato_figura(fig), use_container_width=True)

    with c2:
        fig = px.pie(
            stock,
            names="tramo",
            values="creditos",
            hole=0.68,
            color="tramo",
            color_discrete_map=TRAMO_COLOR,
            title="Composición de créditos",
        )
        fig.update_traces(textinfo="percent", textposition="inside")
        fig.add_annotation(
            text=f"<b>{creditos_totales:,}</b><br>créditos",
            x=0.5,
            y=0.5,
            showarrow=False,
            font=dict(size=18, color=C["navy"]),
        )
        st.plotly_chart(formato_figura(fig), use_container_width=True)

    st.markdown(
        f"""
        <div class="insight">
            <strong>Lectura ejecutiva.</strong>
            El {porc_mora:.1%} de los créditos concentra {porc_saldo_mora:.1%}
            del saldo. La exposición está más concentrada que la frecuencia,
            por lo que la priorización debe incorporar saldo además de número de casos.
        </div>
        """,
        unsafe_allow_html=True,
    )

    c3, c4 = st.columns(2)

    with c3:
        por_producto = (
            foto_filtrada.groupby("producto", as_index=False)
            .agg(
                creditos=("id_credito", "nunique"),
                en_mora=("tramo_orden", lambda s: int(s.gt(0).sum())),
            )
        )
        por_producto["tasa_mora"] = por_producto["en_mora"] / por_producto["creditos"]

        fig = px.bar(
            por_producto.sort_values("tasa_mora"),
            x="tasa_mora",
            y="producto",
            orientation="h",
            text_auto=".1%",
            title="Tasa de mora por producto",
            color_discrete_sequence=["#2A9D8F"],
        )
        fig.update_xaxes(tickformat=".0%", title="")
        fig.update_yaxes(title="")
        st.plotly_chart(formato_figura(fig, 360), use_container_width=True)

    with c4:
        por_zona = (
            foto_filtrada.groupby("zona", as_index=False)
            .agg(
                creditos=("id_credito", "nunique"),
                en_mora=("tramo_orden", lambda s: int(s.gt(0).sum())),
            )
        )
        por_zona["tasa_mora"] = por_zona["en_mora"] / por_zona["creditos"]

        fig = px.bar(
            por_zona.sort_values("tasa_mora"),
            x="tasa_mora",
            y="zona",
            orientation="h",
            text_auto=".1%",
            title="Tasa de mora por zona",
            color_discrete_sequence=["#6D597A"],
        )
        fig.update_xaxes(tickformat=".0%", title="")
        fig.update_yaxes(title="")
        st.plotly_chart(formato_figura(fig, 360), use_container_width=True)


# =============================================================================
# COSECHAS
# =============================================================================

with tabs[1]:
    ayuda(
        "Cosechas y MOB",
        """
- **Cosecha:** créditos originados en el mismo mes.
- **MOB:** mes de vida del crédito.
- Las cosechas deben compararse al mismo MOB.
- **Mora 30+ acumulada:** porcentaje que ya alcanzó más de 30 días de mora hasta ese MOB.
        """,
    )

    curva = panel_filtrado.sort_values(["id_credito", "mob"]).copy()
    curva["bad30_mes"] = curva["dias_mora"].gt(30)
    curva["bad30_acum"] = curva.groupby("id_credito")["bad30_mes"].cummax()

    curva = (
        curva.groupby(["cosecha", "mob"], as_index=False)
        .agg(
            creditos=("id_credito", "nunique"),
            tasa=("bad30_acum", "mean"),
        )
    )

    fig = px.line(
        curva,
        x="mob",
        y="tasa",
        color="cosecha",
        markers=True,
        title="Mora 30+ acumulada por cosecha",
        color_discrete_sequence=CHART_PALETTE * 3,
    )
    fig.update_xaxes(title="MOB", dtick=1)
    fig.update_yaxes(title="Tasa acumulada", tickformat=".0%")
    st.plotly_chart(formato_figura(fig, 500), use_container_width=True)

    mob3 = (
        creditos_filtrados.loc[creditos_filtrados["bad30_mob3"].notna()]
        .groupby("cosecha", as_index=False)
        .agg(
            elegibles=("id_credito", "nunique"),
            eventos=("bad30_mob3", "sum"),
            tasa=("bad30_mob3", "mean"),
            score_promedio=("score_originacion", "mean"),
        )
        .sort_values("cosecha")
    )

    fig = px.bar(
        mob3,
        x="cosecha",
        y="tasa",
        text_auto=".1%",
        title="Bad30 a MOB 3 por cosecha",
        color_discrete_sequence=["#E76F51"],
    )
    fig.update_xaxes(title="")
    fig.update_yaxes(title="", tickformat=".0%")
    st.plotly_chart(formato_figura(fig), use_container_width=True)

    st.dataframe(
        mob3.style.format(
            {
                "tasa": "{:.1%}",
                "score_promedio": "{:.1f}",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# COBRANZA
# =============================================================================

with tabs[2]:
    ayuda(
        "Matriz de transición",
        """
- Cada fila representa el tramo actual.
- Cada columna representa el tramo del mes siguiente.
- **Cura:** mejora hacia un tramo menor.
- **Permanencia:** continúa en el mismo tramo.
- **Roll forward:** avance hacia un tramo peor.
        """,
    )

    orden = list(ORDEN_TRAMOS.keys())

    matriz = pd.crosstab(
        trans_filtradas["tramo_mora"],
        trans_filtradas["tramo_siguiente"],
    ).reindex(index=orden, columns=orden, fill_value=0)

    matriz_pct = matriz.div(
        matriz.sum(axis=1).replace(0, np.nan),
        axis=0,
    )

    matriz_pct.index = [ETIQUETAS_TRAMOS[x] for x in matriz_pct.index]
    matriz_pct.columns = [ETIQUETAS_TRAMOS[x] for x in matriz_pct.columns]

    fig = go.Figure(
        data=go.Heatmap(
            z=matriz_pct.values,
            x=matriz_pct.columns,
            y=matriz_pct.index,
            colorscale=[
                [0.00, "#F5F8FA"],
                [0.20, "#D9E8EF"],
                [0.45, "#8CB8CA"],
                [0.70, "#3E7A9D"],
                [1.00, "#173B57"],
            ],
            text=np.where(
                pd.isna(matriz_pct.values),
                "",
                np.vectorize(lambda x: f"{x:.1%}")(
                    matriz_pct.fillna(0).values
                ),
            ),
            texttemplate="%{text}",
            colorbar=dict(title="Tasa"),
            hovertemplate=(
                "Origen: %{y}<br>Destino: %{x}<br>Tasa: %{z:.1%}<extra></extra>"
            ),
        )
    )
    fig.update_layout(title="Matriz de transición mensual")
    st.plotly_chart(formato_figura(fig, 520), use_container_width=True)

    roll_table = pd.DataFrame(
        [
            {
                "Indicador": "Entrada Al día → M1",
                "Tasa": tasa_transicion(trans_filtradas, "AL_DIA", "M1_1_30")[0],
            },
            {
                "Indicador": "Cura M1 → Al día",
                "Tasa": cura_m1,
            },
            {
                "Indicador": "Permanencia M1",
                "Tasa": tasa_transicion(trans_filtradas, "M1_1_30", "M1_1_30")[0],
            },
            {
                "Indicador": "Roll M1 → M2",
                "Tasa": roll_m1_m2,
            },
            {
                "Indicador": "Roll M2 → M3",
                "Tasa": tasa_transicion(trans_filtradas, "M2_31_60", "M3_61_90")[0],
            },
        ]
    )

    fig = px.bar(
        roll_table,
        x="Indicador",
        y="Tasa",
        color="Indicador",
        text_auto=".1%",
        title="Indicadores de cobranza",
        color_discrete_sequence=[
            "#2F6690",
            "#2A9D8F",
            "#E9C46A",
            "#E76F51",
            "#6D597A",
        ],
    )
    fig.update_layout(showlegend=False)
    fig.update_xaxes(title="")
    fig.update_yaxes(title="", tickformat=".0%")
    st.plotly_chart(formato_figura(fig, 390), use_container_width=True)

    st.markdown(
        f"""
        <div class="insight">
            <strong>Lectura operativa.</strong>
            M1 es la mejor ventana para intervenir: {cura_m1:.1%} cura,
            mientras {roll_m1_m2:.1%} avanza a M2.
        </div>
        """,
        unsafe_allow_html=True,
    )


# =============================================================================
# SCORE
# =============================================================================

with tabs[3]:
    ayuda(
        "Desempeño del score",
        """
- En esta base, un score alto representa menor riesgo.
- **Tasa de malos:** porcentaje bad30 a MOB 3 dentro de cada banda.
- **Lift:** compara la tasa de la banda con la tasa promedio.
- **AUC:** mide separación entre buenos y malos.
        """,
    )

    score_bandas = (
        base_mob3.assign(
            banda=pd.cut(
                base_mob3["score_originacion"],
                bins=[-np.inf, 549, 599, 649, 699, np.inf],
                labels=["≤549", "550–599", "600–649", "650–699", "≥700"],
                ordered=True,
            )
        )
        .groupby("banda", observed=False, as_index=False)
        .agg(
            creditos=("id_credito", "nunique"),
            eventos=("bad30_mob3", "sum"),
            tasa_bad=("bad30_mob3", "mean"),
            score_promedio=("score_originacion", "mean"),
        )
    )

    tasa_general = base_mob3["bad30_mob3"].astype("Float64").mean()
    score_bandas["lift"] = score_bandas["tasa_bad"] / tasa_general

    c1, c2 = st.columns([1.15, 1])

    with c1:
        fig = px.bar(
            score_bandas,
            x="banda",
            y="tasa_bad",
            color="banda",
            text_auto=".1%",
            title="Bad30 a MOB 3 por banda de score",
            color_discrete_map={
                "≤549": "#E76F51",
                "550–599": "#F4A261",
                "600–649": "#E9C46A",
                "650–699": "#457B9D",
                "≥700": "#2A9D8F",
            },
        )
        fig.update_layout(showlegend=False)
        fig.add_hline(
            y=tasa_general,
            line_dash="dash",
            line_color=C["blue_400"],
            annotation_text=f"Promedio {tasa_general:.1%}",
        )
        fig.update_xaxes(title="")
        fig.update_yaxes(title="", tickformat=".0%")
        st.plotly_chart(formato_figura(fig), use_container_width=True)

    with c2:
        if len(base_mob3) and base_mob3["bad30_mob3"].astype(int).nunique() == 2:
            y = base_mob3["bad30_mob3"].astype(int)
            riesgo = -base_mob3["score_originacion"]
            fpr, tpr, _ = roc_curve(y, riesgo)

            fig = go.Figure()
            fig.add_trace(
                go.Scatter(
                    x=fpr,
                    y=tpr,
                    mode="lines",
                    name=f"Score · AUC {auc:.3f}",
                    line=dict(width=4, color="#2F6690"),
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=[0, 1],
                    y=[0, 1],
                    mode="lines",
                    name="Aleatorio",
                    line=dict(width=2, dash="dash", color=C["blue_300"]),
                )
            )
            fig.update_layout(title="Curva ROC")
            fig.update_xaxes(title="Falsos positivos")
            fig.update_yaxes(title="Verdaderos positivos")
            st.plotly_chart(formato_figura(fig), use_container_width=True)

    st.dataframe(
        score_bandas.style.format(
            {
                "tasa_bad": "{:.1%}",
                "score_promedio": "{:.1f}",
                "lift": "{:.2f}x",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# POLÍTICA E IMPACTO
# =============================================================================

with tabs[4]:
    ayuda(
        "Escenarios de política",
        """
- Un corte más alto reduce riesgo, pero rechaza más clientes buenos.
- **Eventos contenidos:** porcentaje de malos históricos debajo del corte.
- **Saldo contenido:** exposición que evitaría avanzar de M1 a M2 bajo un escenario.
- No equivale a ahorro, utilidad ni pérdida evitada.
        """,
    )

    cortes = [475, 500, 525, 550, 575, 600, 625, 650]
    eventos_total = int(base_mob3["bad30_mob3"].astype(int).sum())
    filas = []

    for corte in cortes:
        rechazados = base_mob3["score_originacion"].lt(corte)
        eventos = int(
            base_mob3.loc[rechazados, "bad30_mob3"].astype(int).sum()
        )

        filas.append(
            {
                "corte": corte,
                "porcentaje_rechazado": rechazados.mean(),
                "eventos_contenidos": eventos / eventos_total if eventos_total else np.nan,
                "bad_rate_restante": (
                    base_mob3.loc[~rechazados, "bad30_mob3"]
                    .astype("Float64")
                    .mean()
                ),
            }
        )

    escenarios = pd.DataFrame(filas)

    fig = px.line(
        escenarios,
        x="porcentaje_rechazado",
        y="eventos_contenidos",
        text="corte",
        markers=True,
        title="Trade-off entre volumen y riesgo",
        color_discrete_sequence=["#6D597A"],
    )
    fig.update_traces(textposition="top center")
    fig.update_xaxes(title="Créditos rechazados", tickformat=".0%")
    fig.update_yaxes(title="Eventos contenidos", tickformat=".0%")
    st.plotly_chart(formato_figura(fig), use_container_width=True)

    p1, p2, p3 = st.columns(3)
    with p1:
        decision(
            "Política 01",
            "Score < 500",
            "Revisión manual o rechazo cuando no existan mitigantes.",
        )
    with p2:
        decision(
            "Política 02",
            "Score 500–549",
            "Aprobación condicionada con menor monto o plazo.",
        )
    with p3:
        decision(
            "Política 03",
            "Score ≥ 550",
            "Política estándar con monitoreo por producto.",
        )

    saldo_m1 = foto_filtrada.loc[
        foto_filtrada["tramo_mora"].eq("M1_1_30"),
        "saldo_capital",
    ].sum()

    creditos_m1 = int(foto_filtrada["tramo_mora"].eq("M1_1_30").sum())

    base_m1 = trans_filtradas.loc[
        trans_filtradas["tramo_mora"].eq("M1_1_30")
    ].copy()

    if len(base_m1):
        roll_creditos = base_m1["tramo_siguiente"].eq("M2_31_60").mean()
        saldo_base = base_m1["saldo_capital"].sum()
        saldo_roll = base_m1.loc[
            base_m1["tramo_siguiente"].eq("M2_31_60"),
            "saldo_capital",
        ].sum()
        roll_saldo = saldo_roll / saldo_base if saldo_base else np.nan
    else:
        roll_creditos = np.nan
        roll_saldo = np.nan

    impacto = pd.DataFrame(
        {
            "Escenario": ["Conservador", "Base", "Optimista"],
            "Reducción relativa": [0.10, 0.20, 0.30],
        }
    )
    impacto["Créditos contenidos"] = (
        creditos_m1 * roll_creditos * impacto["Reducción relativa"]
    )
    impacto["Saldo contenido"] = (
        saldo_m1 * roll_saldo * impacto["Reducción relativa"]
    )

    fig = px.bar(
        impacto,
        x="Escenario",
        y="Saldo contenido",
        color="Escenario",
        text_auto=".2s",
        title="Saldo potencialmente contenido en M1",
        color_discrete_map={
            "Conservador": "#457B9D",
            "Base": "#2A9D8F",
            "Optimista": "#E9C46A",
        },
    )
    fig.update_layout(showlegend=False)
    fig.update_xaxes(title="")
    fig.update_yaxes(title="Saldo contenido")
    st.plotly_chart(formato_figura(fig, 380), use_container_width=True)

    st.dataframe(
        impacto.style.format(
            {
                "Reducción relativa": "{:.0%}",
                "Créditos contenidos": "{:.1f}",
                "Saldo contenido": "${:,.0f}",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# CARTERA PRIORIZADA
# =============================================================================

with tabs[5]:
    ayuda(
        "Priorización de cobranza",
        """
La prioridad combina tramo actual, score, reincidencia y saldo.  
La acción es una recomendación operativa que debe validarse con la política interna.
        """,
    )

    priorizada = foto_filtrada.copy()
    priorizada["segmento"] = priorizada.apply(asignar_segmento, axis=1)

    prioridad = {
        "Campo alta exposición": 1,
        "Prelegal": 1,
        "Recuperación castigo": 1,
        "M2 prioritario": 2,
        "Campo negociación": 2,
        "M1 intensivo": 3,
        "M2 estándar": 3,
        "M1 llamada": 4,
        "M1 digital": 5,
        "Preventivo riesgo": 6,
        "Monitoreo": 7,
        "Revisar": 9,
    }

    accion = {
        "Campo alta exposición": "Visita prioritaria y negociación supervisada",
        "Prelegal": "Última negociación y análisis jurídico",
        "Recuperación castigo": "Recuperación especializada",
        "M2 prioritario": "Gestión intensiva y seguimiento semanal",
        "Campo negociación": "Visita y acuerdo de pago",
        "M1 intensivo": "Contacto multicanal en 24 horas",
        "M2 estándar": "Gestor especializado y promesa de pago",
        "M1 llamada": "Llamada dentro de 48 horas",
        "M1 digital": "Recordatorio digital con enlace de pago",
        "Preventivo riesgo": "Recordatorio antes del vencimiento",
        "Monitoreo": "Sin contacto adicional",
        "Revisar": "Revisión manual",
    }

    priorizada["prioridad"] = priorizada["segmento"].map(prioridad)
    priorizada["accion_sugerida"] = priorizada["segmento"].map(accion)

    resumen = (
        priorizada.groupby(["prioridad", "segmento"], as_index=False)
        .agg(
            creditos=("id_credito", "nunique"),
            saldo=("saldo_capital", "sum"),
            score_promedio=("score_originacion", "mean"),
        )
        .sort_values(["prioridad", "saldo"], ascending=[True, False])
    )

    resumen["prioridad_label"] = resumen["prioridad"].astype(str)

    fig = px.bar(
        resumen,
        x="segmento",
        y="saldo",
        text_auto=".2s",
        color="prioridad_label",
        color_discrete_map={
            str(k): v for k, v in PRIORIDAD_COLOR.items()
        },
        title="Saldo por segmento de cobranza",
        labels={"prioridad_label": "Prioridad"},
    )
    fig.update_xaxes(title="", tickangle=-35)
    fig.update_yaxes(title="Saldo de capital")
    st.plotly_chart(formato_figura(fig, 470), use_container_width=True)

    tabla = (
        priorizada.sort_values(
            ["prioridad", "saldo_capital"],
            ascending=[True, False],
        )[
            [
                "id_credito",
                "producto",
                "zona",
                "score_originacion",
                "tramo_mora",
                "dias_mora",
                "saldo_capital",
                "episodios_mora",
                "segmento",
                "accion_sugerida",
            ]
        ]
        .rename(
            columns={
                "id_credito": "Crédito",
                "producto": "Producto",
                "zona": "Zona",
                "score_originacion": "Score",
                "tramo_mora": "Tramo",
                "dias_mora": "Días mora",
                "saldo_capital": "Saldo",
                "episodios_mora": "Episodios",
                "segmento": "Segmento",
                "accion_sugerida": "Acción sugerida",
            }
        )
    )

    st.dataframe(
        tabla.style.format({"Saldo": "${:,.2f}"}),
        use_container_width=True,
        hide_index=True,
        height=520,
    )

    csv = tabla.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")

    st.download_button(
        "Descargar cartera priorizada",
        data=csv,
        file_name="cartera_priorizada.csv",
        mime="text/csv",
    )


# =============================================================================
# CIERRE
# =============================================================================

st.markdown(
    """
    <div class="footer">
        Diagnóstico construido con información simulada del caso Financiera Andina.
        Los escenarios representan sensibilidad operativa, no beneficio financiero.
    </div>
    """,
    unsafe_allow_html=True,
)
