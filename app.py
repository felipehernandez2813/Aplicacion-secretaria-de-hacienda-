# -*- coding: utf-8 -*-
"""
Tablero de ejecucion del Presupuesto Anual de Bogota - cierre 2025
==================================================================

Herramienta hecha con Streamlit + Plotly a partir de la base
"Base_Ejecucion_Bogota_2025.xlsx" (Consolidado Historico de Ejecuciones,
Secretaria Distrital de Hacienda). Cifras en pesos corrientes de 2025.

Para ejecutarla en un computador:
    pip install -r requirements.txt
    streamlit run app.py
"""

from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------------
# 1. Configuracion general
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Ejecucion del presupuesto de Bogota 2025", layout="wide")

# Estilo de las tarjetas de cifras
st.markdown("""
<style>
[data-testid="stMetricValue"] { font-size: 1.55rem; }
[data-testid="stMetric"] { background: #f7f9fc; border: 1px solid #e7e7e7; border-radius: 10px; padding: 12px 14px; }
</style>
""", unsafe_allow_html=True)

RUTA_DATOS = Path(__file__).parent / "datos" / "Base_Ejecucion_Bogota_2025.xlsx"

# Colores: cada uno tiene un solo significado en todo el tablero
AZUL = "#257de0"        # Pagado (giros)
AZUL_OSCURO = "#1b64be" # Totales
NARANJA = "#f47230"     # Contratado sin pagar
GRIS = "#c2c2c2"        # Sin comprometer
ROJO = "#dc3c3d"        # Reducciones / semaforo rojo
VERDE = "#0aac23"       # Semaforo verde
AMARILLO = "#fbb315"    # Semaforo amarillo
ESCALA_AZUL = ["#cce3fd", "#84b9f3", "#338ced", "#1b64be", "#0e3d7e"]

# Nombres cortos de las entidades, para que los graficos se lean mejor
NOMBRES_CORTOS = {
    "0100": "Concejo de Bogota", "0102": "Personeria", "0104": "Secretaria General",
    "0105": "Veeduria", "0110": "Sec. Gobierno", "0111": "Sec. Hacienda",
    "0112": "Sec. Educacion", "0113": "Sec. Movilidad", "0114": "Sec. Salud",
    "0117": "Sec. Desarrollo Economico", "0118": "Sec. Habitat",
    "0119": "Sec. Cultura, Recreacion y Deporte", "0120": "Sec. Planeacion",
    "0121": "Sec. Mujer", "0122": "Sec. Integracion Social",
    "0125": "DASCD (Servicio Civil)", "0126": "Sec. Ambiente",
    "0127": "DADEP (Espacio Publico)", "0131": "UAECOB (Bomberos)",
    "0136": "Sec. Juridica", "0137": "Sec. Seguridad, Convivencia y Justicia",
    "0200": "IPES", "0201": "Fondo Financiero de Salud", "0203": "IDIGER",
    "0204": "IDU", "0206": "FONCEP", "0208": "Caja de Vivienda Popular",
    "0211": "IDRD", "0213": "IDPC (Patrimonio)", "0214": "IDIPRON",
    "0215": "FUGA", "0216": "Orquesta Filarmonica", "0217": "Fondo de Seguridad y Vigilancia",
    "0218": "Jardin Botanico", "0219": "IDEP", "0220": "IDPAC", "0221": "IDT (Turismo)",
    "0222": "IDARTES", "0226": "Catastro (UAECD)", "0227": "UMV (Malla Vial)",
    "0228": "UAESP", "0229": "IDPYBA (Bienestar Animal)", "0230": "Universidad Distrital",
    "0235": "Contraloria", "0501": "ATENEA",
}

VALORES = ["Inicial", "Disponible", "Compromisos", "Giros"]
ENTIDAD = "Entidad (nombre corto)"
INDICADORES = {
    "% Giros": "Que parte del presupuesto ya se pago.",
    "% Compromisos": "Que parte del presupuesto ya se contrato.",
    "Giros / Compromisos": "De lo que se contrato, cuanto ya se pago.",
}


# ---------------------------------------------------------------------------
# 2. Formato de numeros (estilo colombiano: punto de miles y coma decimal)
# ---------------------------------------------------------------------------
def num_es(x, dec=0):
    """Ejemplo: 1234567.8 -> '1.234.567,8'."""
    texto = f"{x:,.{dec}f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def pesos(v):
    """Muestra un valor en pesos con la unidad mas facil de leer."""
    if abs(v) >= 1e12:
        return f"$ {num_es(v / 1e12, 2)} billones"
    if abs(v) >= 1e9:
        return f"$ {num_es(v / 1e9, 1)} mil millones"
    if abs(v) >= 1e6:
        return f"$ {num_es(v / 1e6, 0)} millones"
    return f"$ {num_es(v, 0)}"


def pct(x, dec=1):
    return f"{num_es(x * 100, dec)} %"


def pp(x):
    """Diferencia en puntos porcentuales, con signo."""
    signo = "+" if x >= 0 else "-"
    return f"{signo}{num_es(abs(x) * 100, 1)} p.p."


def sin_tildes(texto):
    """Quita las tildes de un texto (conserva la letra n con virgulilla)."""
    if not isinstance(texto, str):
        return texto
    return texto.translate(str.maketrans("áéíóúÁÉÍÓÚüÜ", "aeiouAEIOUuU"))


def estilo(fig, alto=420):
    """Estilo comun para todos los graficos."""
    titulo = fig.layout.title.text
    fig.update_layout(
        template="plotly_white",
        height=alto,
        separators=",.",
        margin=dict(l=10, r=10, t=95, b=10),
        title=dict(text=titulo, y=0.98, yanchor="top", x=0.01, font=dict(size=16)),
        font=dict(family="system-ui, -apple-system, Segoe UI, sans-serif", size=13, color="#191919"),
        hoverlabel=dict(bgcolor="white", font_size=13),
        legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="left", x=0, title_text=""),
    )
    return fig


# ---------------------------------------------------------------------------
# 3. Carga y limpieza de datos
# ---------------------------------------------------------------------------
@st.cache_data
def cargar_datos(ruta):
    # Los encabezados estan en la fila 5 de la hoja
    df = pd.read_excel(ruta, sheet_name="Datos_2025", header=4)
    df = df.dropna(axis=1, how="all").dropna(subset=["Entidad"])
    df = df.rename(columns={"Presupuesto Inicial": "Inicial", "Presupuesto Disponible": "Disponible"})

    # Textos sin tildes y correcciones de calidad (se explican en la pestana de metodologia)
    for col in ["Entidad", "Sector", "Tipo de Centro Gestor", "Tipo de Gasto"]:
        df[col] = df[col].astype(str).str.strip().map(sin_tildes)
    df["Tipo de Centro Gestor"] = df["Tipo de Centro Gestor"].str.replace("Centrral", "Central")
    df["Sector"] = df["Sector"].str.capitalize()
    for col in VALORES:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    # Codigo y nombre corto de cada entidad
    df["Codigo"] = df["Entidad"].str.split("-").str[0].str.strip()
    df[ENTIDAD] = df["Codigo"].map(NOMBRES_CORTOS).fillna(
        df["Entidad"].str.split("-", n=1).str[1].str.title())

    # Los porcentajes se recalculan desde los valores (uno venia escrito como texto "0%")
    df = df.drop(columns=["% Compromisos", "% Giros"], errors="ignore")
    return agregar_indicadores(df)


def dividir(a, b):
    """Division que devuelve 0 cuando el denominador es 0."""
    return (a / b.where(b != 0)).fillna(0)


def agregar_indicadores(df):
    """Calcula los indicadores a partir de los valores en pesos."""
    df = df.copy()
    df["% Compromisos"] = dividir(df["Compromisos"], df["Disponible"])
    df["% Giros"] = dividir(df["Giros"], df["Disponible"])
    df["Giros / Compromisos"] = dividir(df["Giros"], df["Compromisos"])
    df["Modificacion"] = df["Disponible"] - df["Inicial"]
    df["% Modificacion"] = dividir(df["Modificacion"], df["Inicial"])
    df["Sin comprometer"] = df["Disponible"] - df["Compromisos"]
    df["Por girar"] = df["Compromisos"] - df["Giros"]
    return df


def resumir(df, por):
    """Agrupa sumando pesos y vuelve a calcular los porcentajes (nunca se promedian)."""
    return agregar_indicadores(df.groupby(por, as_index=False)[VALORES].sum())


def totales(df):
    t = df[VALORES].sum()
    t["% Compromisos"] = t["Compromisos"] / t["Disponible"] if t["Disponible"] else 0
    t["% Giros"] = t["Giros"] / t["Disponible"] if t["Disponible"] else 0
    t["Giros / Compromisos"] = t["Giros"] / t["Compromisos"] if t["Compromisos"] else 0
    t["Modificacion"] = t["Disponible"] - t["Inicial"]
    t["Sin comprometer"] = t["Disponible"] - t["Compromisos"]
    t["Por girar"] = t["Compromisos"] - t["Giros"]
    return t


# ---------------------------------------------------------------------------
# 4. Grafico que se usa en varias pestanas
# ---------------------------------------------------------------------------
def grafico_estado(df_g, por, titulo):
    """Barras 100 % apiladas: en que quedo cada peso del presupuesto."""
    d = df_g[df_g["Disponible"] > 0].sort_values("Disponible")
    fig = go.Figure()
    partes = [("Pagado", "Giros", AZUL), ("Contratado sin pagar", "Por girar", NARANJA),
              ("Sin comprometer", "Sin comprometer", GRIS)]
    for nombre, col, color in partes:
        participacion = d[col] / d["Disponible"]
        fig.add_bar(
            y=d[por], x=participacion * 100, name=nombre, orientation="h",
            marker=dict(color=color, line=dict(color="white", width=2)),
            text=[pct(v, 0) if v >= 0.06 else "" for v in participacion],
            textposition="inside", insidetextanchor="middle",
            customdata=[pesos(v) for v in d[col]],
            hovertemplate="<b>%{y}</b><br>" + nombre + ": %{customdata} (%{x:.1f} %)<extra></extra>",
        )
    fig.update_layout(barmode="stack", title=titulo, legend_traceorder="normal",
                      xaxis=dict(title="% del presupuesto disponible", range=[0, 100], ticksuffix=" %"))
    return estilo(fig, alto=max(260, 60 + 42 * len(d)))


# ---------------------------------------------------------------------------
# 5. Datos y filtros (barra lateral)
# ---------------------------------------------------------------------------
datos = cargar_datos(RUTA_DATOS)
TOTAL_BOGOTA = totales(datos)

st.sidebar.title("Filtros")
st.sidebar.caption("Si deja un filtro vacio se incluyen todas las opciones. "
                   "Lo que elija aqui se aplica a todo el tablero.")


def filtro(etiqueta, columna, base):
    opciones = sorted(base[columna].unique())
    elegidas = st.sidebar.multiselect(etiqueta, opciones, placeholder="Todos")
    return base[base[columna].isin(elegidas)] if elegidas else base


filtrado = filtro("Tipo de entidad", "Tipo de Centro Gestor", datos)
filtrado = filtro("Sector", "Sector", filtrado)
filtrado = filtro("Tipo de gasto", "Tipo de Gasto", filtrado)
filtrado = filtro("Entidad", ENTIDAD, filtrado)

st.sidebar.divider()
indicador = st.sidebar.radio(
    "Indicador para comparar",
    list(INDICADORES.keys()),
    help="\n\n".join(f"**{k}**: {v}" for k, v in INDICADORES.items()),
)
st.sidebar.caption(INDICADORES[indicador] + " Se usa en los colores y en los rankings.")
st.sidebar.divider()
st.sidebar.caption("Fuente: Consolidado Historico de Ejecuciones, Secretaria Distrital de Hacienda. "
                   "Presupuesto Anual de Bogota, cierre 2025, en pesos corrientes.")

if filtrado["Disponible"].sum() == 0:
    st.warning("No hay presupuesto para esta combinacion de filtros. Pruebe con otra.")
    st.stop()

T = totales(filtrado)
por_entidad = resumir(filtrado, [ENTIDAD, "Sector", "Tipo de Centro Gestor"])
por_entidad = por_entidad[por_entidad["Disponible"] > 0]

# ---------------------------------------------------------------------------
# 6. Encabezado
# ---------------------------------------------------------------------------
st.title("Ejecucion del presupuesto de Bogota en 2025")
st.markdown(
    "Este tablero muestra cuanto del presupuesto de 2025 se alcanzo a **contratar** (compromisos) "
    "y cuanto se **pago de verdad** (giros), por sector, entidad y tipo de gasto. "
    "Use los filtros de la izquierda para enfocarse en lo que le interese."
)
if len(filtrado) < len(datos):
    st.caption(f"Viendo {filtrado['Entidad'].nunique()} entidades "
               f"({len(filtrado)} de {len(datos)} registros) segun los filtros elegidos.")

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "Panorama general", "Una entidad a fondo", "Semaforo de ejecucion",
    "Lo que quedo por pagar", "Datos y metodologia",
])

# ---------------------------------------------------------------------------
# PESTANA 1 - PANORAMA GENERAL
# ---------------------------------------------------------------------------
with tab1:
    st.info(
        f"**En pocas palabras:** de los **{pesos(T['Disponible'])}** disponibles se contrato el "
        f"**{pct(T['% Compromisos'])}** y se pago el **{pct(T['% Giros'])}**. "
        f"Quedaron **{pesos(T['Por girar'])}** contratados pero sin pagar, que pasan a 2026 como "
        f"reservas, y **{pesos(T['Sin comprometer'])}** que no se alcanzaron a comprometer."
    )

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Presupuesto inicial", pesos(T["Inicial"]),
              help="Lo que aprobo el Concejo para 2025.")
    c2.metric("Presupuesto disponible", pesos(T["Disponible"]),
              delta=f"{pct(T['Modificacion'] / T['Inicial'] if T['Inicial'] else 0)} frente al inicial",
              delta_color="off", delta_arrow="off",
              help="Lo que realmente se podia gastar al cierre, despues de adiciones y recortes.")
    c3.metric("Comprometido", pesos(T["Compromisos"]), delta=f"{pct(T['% Compromisos'])} del disponible",
              delta_color="off", delta_arrow="off",
              help="Recursos ya amarrados a contratos, nomina u otras obligaciones.")
    c4.metric("Pagado (giros)", pesos(T["Giros"]), delta=f"{pct(T['% Giros'])} del disponible",
              delta_color="off", delta_arrow="off", help="Plata que efectivamente salio de la tesoreria.")
    c5.metric("Contratado sin pagar", pesos(T["Por girar"]),
              delta=f"{pct(1 - T['Giros / Compromisos'])} de compromisos",
              delta_color="off", delta_arrow="off",
              help="Compromisos menos giros. Se paga en 2026 como reserva presupuestal.")

    # Del presupuesto inicial a lo pagado, paso a paso (barras flotantes)
    div, unidad = (1e12, "billones") if T["Disponible"] >= 1e12 else (1e9, "miles de millones")
    I_, D_, C_, G_ = (T[k] / div for k in VALORES)
    pasos = [  # (etiqueta, base, altura, color, valor que se muestra)
        ("Aprobado<br>al inicio", 0, I_, AZUL_OSCURO, I_),
        ("Ajustes<br>en el camino", min(I_, D_), abs(D_ - I_), AZUL if D_ >= I_ else ROJO, D_ - I_),
        ("Disponible<br>al cierre", 0, D_, AZUL_OSCURO, D_),
        ("No se<br>comprometio", C_, D_ - C_, GRIS, C_ - D_),
        ("Comprometido", 0, C_, AZUL_OSCURO, C_),
        ("Falta<br>por pagar", G_, C_ - G_, NARANJA, G_ - C_),
        ("Pagado", 0, G_, AZUL_OSCURO, G_),
    ]
    fig = go.Figure(go.Bar(
        x=[p[0] for p in pasos], base=[p[1] for p in pasos], y=[p[2] for p in pasos],
        marker=dict(color=[p[3] for p in pasos], line=dict(color="white", width=2)),
        text=[num_es(p[4], 2) for p in pasos], textposition="outside", cliponaxis=False,
        hovertemplate="%{x}: %{text} " + unidad + "<extra></extra>",
    ))
    fig.update_layout(title=f"Del presupuesto aprobado a lo que se pago ({unidad} de pesos)",
                      yaxis=dict(title=unidad.capitalize(), range=[0, max(I_, D_) * 1.12]),
                      showlegend=False, bargap=0.25)
    st.plotly_chart(estilo(fig, 430), width="stretch", key="g_cascada")

    col_a, col_b = st.columns(2)
    with col_a:
        st.plotly_chart(grafico_estado(resumir(filtrado, "Tipo de Gasto"), "Tipo de Gasto",
                                       "En que quedo cada peso, segun el tipo de gasto"),
                        width="stretch", key="g_estado_general")
        st.caption("Azul: ya se pago. Naranja: se contrato pero falta pagar. "
                   "Gris: no se alcanzo a comprometer.")
    with col_b:
        fig = px.treemap(
            por_entidad, path=[px.Constant("Bogota"), "Sector", ENTIDAD],
            values="Disponible", color=indicador,
            color_continuous_scale=ESCALA_AZUL, range_color=[0.4, 1],
        )
        fig.update_traces(
            hovertemplate="<b>%{label}</b><br>Disponible: $ %{value:,.0f}<br>"
                          + indicador + ": %{color:.1%}<extra></extra>",
            marker=dict(line=dict(color="white", width=2)),
        )
        fig.update_layout(title=f"Donde esta la plata: area segun lo disponible, color segun {indicador}",
                          coloraxis_colorbar=dict(title=indicador, tickformat=".0%"))
        st.plotly_chart(estilo(fig, 470), width="stretch", key="g_mapa")
        st.caption("Haga clic en un sector para ver sus entidades y en la franja de arriba para volver.")

# ---------------------------------------------------------------------------
# PESTANA 2 - UNA ENTIDAD A FONDO
# ---------------------------------------------------------------------------
with tab2:
    entidades = por_entidad.sort_values("Por girar", ascending=False)[ENTIDAD].tolist()
    elegida = st.selectbox("Elija una entidad (aparecen primero las que dejaron mas saldo sin pagar)",
                           entidades)
    filas = filtrado[filtrado[ENTIDAD] == elegida]
    E = totales(filas)
    info = filas.iloc[0]

    # Puesto de la entidad entre todas las de Bogota, segun % de giros
    todas = resumir(datos, ENTIDAD)
    todas = todas[todas["Disponible"] > 0].sort_values("% Giros", ascending=False).reset_index(drop=True)
    puesto = todas.index[todas[ENTIDAD] == elegida][0] + 1
    parte_del_saldo = E["Por girar"] / TOTAL_BOGOTA["Por girar"]

    st.subheader(elegida)
    st.caption(f"{info['Entidad']}  |  Sector {info['Sector']}  |  {info['Tipo de Centro Gestor']}")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Presupuesto disponible", pesos(E["Disponible"]),
              delta=(f"{pct(E['Modificacion'] / E['Inicial'])} frente al inicial" if E["Inicial"] else None),
              delta_color="off", delta_arrow="off")
    m2.metric("% Compromisos", pct(E["% Compromisos"]),
              delta=f"{pp(E['% Compromisos'] - TOTAL_BOGOTA['% Compromisos'])} frente a Bogota")
    m3.metric("% Giros", pct(E["% Giros"]),
              delta=f"{pp(E['% Giros'] - TOTAL_BOGOTA['% Giros'])} frente a Bogota")
    m4.metric("Contratado sin pagar", pesos(E["Por girar"]),
              delta=f"{pct(parte_del_saldo)} del total de la ciudad", delta_color="off", delta_arrow="off")

    variacion = E["Modificacion"] / E["Inicial"] if E["Inicial"] else 0
    if abs(variacion) < 0.005:
        texto_mod = "practicamente igual a lo aprobado al inicio"
    elif variacion > 0:
        texto_mod = f"{pct(variacion)} mas de lo aprobado al inicio ({pesos(E['Inicial'])})"
    else:
        texto_mod = f"{pct(-variacion)} menos de lo aprobado al inicio ({pesos(E['Inicial'])})"
    st.markdown(
        f"> **{elegida}** termino el 2025 con **{pesos(E['Disponible'])}** disponibles, {texto_mod}. "
        f"Contrato el **{pct(E['% Compromisos'])}** de esos recursos "
        f"({pp(E['% Compromisos'] - TOTAL_BOGOTA['% Compromisos'])} frente al promedio de Bogota) "
        f"y pago el **{pct(E['% Giros'])}** ({pp(E['% Giros'] - TOTAL_BOGOTA['% Giros'])}). "
        f"Le quedaron **{pesos(E['Por girar'])}** contratados sin pagar, el {pct(parte_del_saldo)} de todo "
        f"lo que la ciudad dejo pendiente, y {pesos(E['Sin comprometer'])} que no alcanzo a comprometer. "
        f"Por nivel de pagos ocupa el puesto **{puesto} de {len(todas)}** entidades."
    )

    por_gasto_ent = resumir(filas, "Tipo de Gasto")
    st.plotly_chart(grafico_estado(por_gasto_ent, "Tipo de Gasto",
                                   "En que quedo cada peso de la entidad, segun el tipo de gasto"),
                    width="stretch", key="g_estado_entidad")

    tabla = por_gasto_ent[por_gasto_ent["Disponible"] > 0][
        ["Tipo de Gasto", "Inicial", "Disponible", "Compromisos", "Giros", "Por girar",
         "% Compromisos", "% Giros"]].copy()
    for c in ["Inicial", "Disponible", "Compromisos", "Giros", "Por girar"]:
        tabla[c] = tabla[c].map(pesos)
    for c in ["% Compromisos", "% Giros"]:
        tabla[c] = tabla[c].map(pct)
    tabla = tabla.rename(columns={"Tipo de Gasto": "Tipo de gasto", "Compromisos": "Comprometido",
                                  "Giros": "Pagado", "Por girar": "Falta por pagar"})
    st.markdown("**Detalle por tipo de gasto**")
    st.dataframe(tabla, hide_index=True, width="stretch")

    st.divider()
    st.subheader("Comparar entidades")
    comparar = st.multiselect("Elija hasta 4 entidades", entidades, default=entidades[:3], max_selections=4)
    if comparar:
        comp = resumir(filtrado[filtrado[ENTIDAD].isin(comparar)], ENTIDAD)
        largo = comp.melt(id_vars=ENTIDAD, value_vars=list(INDICADORES.keys()),
                          var_name="Indicador", value_name="Valor")
        largo = pd.concat([largo, pd.DataFrame({
            ENTIDAD: "Total Bogota",
            "Indicador": list(INDICADORES.keys()),
            "Valor": [TOTAL_BOGOTA[k] for k in INDICADORES]})])
        colores = ["#257de0", "#f47230", "#00b894", "#6a4ce2"][:len(comparar)] + ["#9c9c9c"]
        fig = px.bar(largo, x="Indicador", y="Valor", color=ENTIDAD, barmode="group",
                     text=largo["Valor"].map(lambda v: pct(v, 0)), color_discrete_sequence=colores,
                     category_orders={ENTIDAD: comparar + ["Total Bogota"]})
        fig.update_traces(marker_line_color="white", marker_line_width=2,
                          hovertemplate="%{x}: %{y:.1%}<extra></extra>")
        fig.update_layout(title="Como se comparan (la barra gris es el total de Bogota)",
                          yaxis=dict(tickformat=".0%", range=[0, 1.12], title=""), xaxis_title="")
        st.plotly_chart(estilo(fig, 430), width="stretch", key="g_comparador")

# ---------------------------------------------------------------------------
# PESTANA 3 - SEMAFORO DE EJECUCION
# ---------------------------------------------------------------------------
with tab3:
    st.markdown(f"Cada entidad se clasifica segun su **{indicador}** (puede cambiar el indicador en la "
                "barra de la izquierda). Mueva los limites del semaforo y vea como cambia la clasificacion.")
    k1, k2 = st.columns([1, 2])
    nivel = k1.radio("Ver por", ["Entidad", "Sector"], horizontal=True)
    rojo_max, verde_min = k2.slider("Limites del semaforo (%)", 0, 100, (70, 90), step=1,
                                    help="Por debajo del primer valor queda en rojo; "
                                         "desde el segundo valor queda en verde.")

    if nivel == "Entidad":
        base, etiqueta = por_entidad.copy(), ENTIDAD
    else:
        base = resumir(filtrado, "Sector")
        base, etiqueta = base[base["Disponible"] > 0], "Sector"

    VERDE_TXT = f"Verde: {verde_min} % o mas"
    AMARILLO_TXT = f"Amarillo: entre {rojo_max} % y {verde_min} %"
    ROJO_TXT = f"Rojo: menos de {rojo_max} %"
    orden_sem = [VERDE_TXT, AMARILLO_TXT, ROJO_TXT]
    colores_sem = {VERDE_TXT: VERDE, AMARILLO_TXT: AMARILLO, ROJO_TXT: ROJO}

    def semaforo(v):
        if v >= verde_min / 100:
            return VERDE_TXT
        return ROJO_TXT if v < rojo_max / 100 else AMARILLO_TXT

    base["Semaforo"] = base[indicador].map(semaforo)

    unidad_txt = "entidades" if nivel == "Entidad" else "sectores"
    for col, nombre in zip(st.columns(3), orden_sem):
        sub = base[base["Semaforo"] == nombre]
        col.metric(nombre, f"{len(sub)} {unidad_txt}",
                   delta=f"{pct(sub['Disponible'].sum() / base['Disponible'].sum(), 0)} del presupuesto",
                   delta_color="off", delta_arrow="off")

    # Burbujas: cuanto se contrato frente a cuanto se pago
    fig = px.scatter(
        base, x="% Compromisos", y="% Giros", size="Disponible", color="Semaforo",
        color_discrete_map=colores_sem, category_orders={"Semaforo": orden_sem},
        hover_name=etiqueta, size_max=55,
        custom_data=[base["Disponible"].map(pesos), base["Por girar"].map(pesos)],
    )
    fig.update_traces(
        marker=dict(line=dict(color="white", width=2), opacity=0.85),
        hovertemplate="<b>%{hovertext}</b><br>% Compromisos: %{x:.1%}<br>% Giros: %{y:.1%}"
                      "<br>Disponible: %{customdata[0]}<br>Falta por pagar: %{customdata[1]}<extra></extra>",
    )
    desplazamientos = [(-60, 30), (-70, -30), (50, -30), (60, 25), (-60, 25), (50, 30)]
    for (ax, ay), (_, r) in zip(desplazamientos, base.nlargest(6, "Por girar").iterrows()):
        fig.add_annotation(x=r["% Compromisos"], y=r["% Giros"], text=r[etiqueta], showarrow=True,
                           arrowhead=0, ax=ax, ay=ay, font=dict(size=11, color="#191919"),
                           bgcolor="rgba(255,255,255,0.8)")
    fig.add_hline(y=TOTAL_BOGOTA["% Giros"], line_dash="dot", line_color="#666666",
                  annotation_text=f"Bogota pago el {pct(TOTAL_BOGOTA['% Giros'])}",
                  annotation_position="bottom left")
    fig.add_vline(x=TOTAL_BOGOTA["% Compromisos"], line_dash="dot", line_color="#666666",
                  annotation_text=f"Bogota contrato el {pct(TOTAL_BOGOTA['% Compromisos'])}",
                  annotation_position="top left")
    fig.update_layout(
        title="Cuanto se contrato frente a cuanto se pago (cada burbuja crece con su presupuesto)",
        xaxis=dict(tickformat=".0%", title="% Compromisos (lo contratado)"),
        yaxis=dict(tickformat=".0%", title="% Giros (lo pagado)"),
    )
    st.plotly_chart(estilo(fig, 560), width="stretch", key="g_burbujas")
    st.caption("Como leerlo: entre mas a la derecha, mas se contrato; entre mas arriba, mas se pago. "
               "Las burbujas de abajo a la derecha contrataron casi todo pero pagaron poco.")

    # Ranking
    n_max = len(base)
    top = st.slider("Cuantas mostrar en el ranking", 5, n_max, min(15, n_max)) if n_max > 5 else n_max
    orden = st.radio("Orden", ["Primero las mas rezagadas", "Primero las mas avanzadas"], horizontal=True)
    rank = base.sort_values(indicador, ascending=(orden == "Primero las mas rezagadas")).head(top).iloc[::-1]
    fig = px.bar(rank, x=indicador, y=etiqueta, color="Semaforo", orientation="h",
                 color_discrete_map=colores_sem, category_orders={"Semaforo": orden_sem},
                 text=rank[indicador].map(pct),
                 custom_data=[rank["Disponible"].map(pesos), rank["Por girar"].map(pesos)])
    fig.update_traces(textposition="outside", marker_line_color="white", marker_line_width=2,
                      hovertemplate="<b>%{y}</b><br>" + indicador + ": %{x:.1%}<br>Disponible: "
                                    "%{customdata[0]}<br>Falta por pagar: %{customdata[1]}<extra></extra>")
    fig.add_vline(x=TOTAL_BOGOTA[indicador], line_dash="dot", line_color="#666666",
                  annotation_text="Total Bogota", annotation_position="top")
    fig.update_layout(title=f"Ranking segun {indicador}",
                      xaxis=dict(tickformat=".0%", range=[0, 1.12], title=""),
                      yaxis=dict(title="", categoryorder="array", categoryarray=rank[etiqueta].tolist()))
    st.plotly_chart(estilo(fig, max(350, 90 + 30 * len(rank))), width="stretch", key="g_ranking")

# ---------------------------------------------------------------------------
# PESTANA 4 - LO QUE QUEDO POR PAGAR
# ---------------------------------------------------------------------------
with tab4:
    st.markdown("Lo que se contrato en 2025 y no se alcanzo a pagar no se pierde: pasa a 2026 como "
                "**reserva presupuestal**. Aqui se ve cuanto es y que entidades lo concentran.")

    pareto = por_entidad[por_entidad["Por girar"] > 0].sort_values("Por girar", ascending=False)
    pareto = pareto.reset_index(drop=True)
    pareto["% acumulado"] = pareto["Por girar"].cumsum() / pareto["Por girar"].sum()
    n80 = int((pareto["% acumulado"] < 0.8).sum()) + 1

    b1, b2, b3 = st.columns(3)
    b1.metric("Total contratado sin pagar", pesos(T["Por girar"]))
    b2.metric("Entidades que suman el 80 % de ese saldo", f"{n80} de {len(pareto)}")
    if len(pareto):
        b3.metric("La entidad con mas saldo pendiente", pareto.loc[0, ENTIDAD],
                  delta=f"{pesos(pareto.loc[0, 'Por girar'])} ({pct(pareto.loc[0, '% acumulado'])} del total)",
                  delta_color="off", delta_arrow="off")

    col_a, col_b = st.columns([1.4, 1])
    with col_a:
        top_p = pareto.head(15).iloc[::-1]
        fig = px.bar(top_p, x=top_p["Por girar"] / 1e9, y=ENTIDAD, orientation="h",
                     text=top_p["Por girar"].map(pesos),
                     custom_data=[top_p["% acumulado"], top_p["% Giros"]])
        fig.update_traces(marker_color=NARANJA, marker_line_color="white", marker_line_width=2,
                          textposition="outside", cliponaxis=False,
                          hovertemplate="<b>%{y}</b><br>Falta por pagar: %{text}<br>Acumulado: "
                                        "%{customdata[0]:.1%}<br>% Giros: %{customdata[1]:.1%}<extra></extra>")
        fig.update_layout(title="Las 15 entidades con mas saldo pendiente de pago",
                          xaxis_title="Miles de millones de pesos", yaxis_title="",
                          xaxis=dict(range=[0, top_p["Por girar"].max() / 1e9 * 1.35]))
        st.plotly_chart(estilo(fig, 540), width="stretch", key="g_saldo")
    with col_b:
        curva = pd.concat([pd.DataFrame({"n": [0], "% acumulado": [0.0]}),
                           pd.DataFrame({"n": range(1, len(pareto) + 1), "% acumulado": pareto["% acumulado"]})])
        fig = px.line(curva, x="n", y="% acumulado", markers=True)
        fig.update_traces(line=dict(color=NARANJA, width=2), marker=dict(size=7),
                          hovertemplate="%{x} entidades suman el %{y:.1%} del saldo<extra></extra>")
        fig.add_hline(y=0.8, line_dash="dot", line_color="#666666", annotation_text="80 %")
        fig.add_vline(x=n80, line_dash="dot", line_color="#666666", annotation_text=f"{n80} entidades")
        fig.update_layout(title="Que tan concentrado esta el saldo pendiente",
                          xaxis_title="Numero de entidades, de mayor a menor saldo",
                          yaxis=dict(tickformat=".0%", title="% acumulado del saldo", range=[0, 1.05]))
        st.plotly_chart(estilo(fig, 540), width="stretch", key="g_curva")

    st.divider()
    # Mapa de calor: sector x tipo de gasto
    calor = resumir(filtrado, ["Sector", "Tipo de Gasto"])
    calor = calor[calor["Disponible"] > 0]
    matriz = calor.pivot(index="Sector", columns="Tipo de Gasto", values=indicador)
    saldo = calor.pivot(index="Sector", columns="Tipo de Gasto", values="Por girar")
    orden_sect = resumir(filtrado, "Sector").sort_values("Disponible", ascending=False)["Sector"]
    matriz = matriz.reindex([s for s in orden_sect if s in matriz.index])
    saldo = saldo.reindex(matriz.index)[matriz.columns]
    fig = go.Figure(go.Heatmap(
        z=matriz.values, x=matriz.columns, y=matriz.index, colorscale=ESCALA_AZUL,
        zmin=0.4, zmax=1, xgap=2, ygap=2,
        text=[[pct(v, 0) if pd.notna(v) else "" for v in fila] for fila in matriz.values],
        texttemplate="%{text}",
        customdata=[[pesos(v) if pd.notna(v) else "" for v in fila] for fila in saldo.values],
        hovertemplate="<b>%{y}</b> | %{x}<br>" + indicador + ": %{z:.1%}<br>Falta por pagar: "
                      "%{customdata}<extra></extra>",
        colorbar=dict(title=indicador, tickformat=".0%"),
    ))
    fig.update_layout(title=f"{indicador} por sector y tipo de gasto (en blanco: sin presupuesto)",
                      yaxis=dict(autorange="reversed"))
    st.plotly_chart(estilo(fig, max(420, 80 + 30 * len(matriz))), width="stretch", key="g_calor")

    st.divider()
    st.subheader("Cambios al presupuesto durante 2025")
    st.markdown("Compara lo aprobado al inicio con lo disponible al cierre: muestra a que entidades "
                "se les sumaron o recortaron recursos durante la vigencia.")
    medida = st.radio("Ver el cambio en", ["% del presupuesto inicial", "Miles de millones de pesos"],
                      horizontal=True)
    col_m = "% Modificacion" if medida.startswith("%") else "Modificacion"
    mod = por_entidad[(por_entidad["Modificacion"].abs() > 0) & (por_entidad["Inicial"] > 0)]
    mod = pd.concat([mod.nlargest(10, col_m), mod.nsmallest(10, col_m)]).drop_duplicates()
    mod = mod[mod[col_m] != 0].sort_values(col_m)
    mod["Tipo"] = mod["Modificacion"].map(lambda v: "Le sumaron recursos" if v > 0 else "Le recortaron recursos")
    if col_m == "% Modificacion":
        eje_x, textos = mod["% Modificacion"] * 100, mod["% Modificacion"].map(pct)
    else:
        eje_x, textos = mod["Modificacion"] / 1e9, mod["Modificacion"].map(pesos)
    fig = px.bar(mod, x=eje_x, y=ENTIDAD, orientation="h", color="Tipo", text=textos,
                 color_discrete_map={"Le sumaron recursos": AZUL, "Le recortaron recursos": ROJO},
                 custom_data=[mod["Modificacion"].map(pesos), mod["% Modificacion"], mod["% Giros"]])
    fig.update_traces(marker_line_color="white", marker_line_width=2, textposition="outside", cliponaxis=False,
                      hovertemplate="<b>%{y}</b><br>Cambio: %{customdata[0]} (%{customdata[1]:.1%} "
                                    "de lo inicial)<br>% Giros: %{customdata[2]:.1%}<extra></extra>")
    rango = eje_x.abs().max() * 1.35
    fig.update_layout(title=f"Entidades con los mayores cambios ({medida.lower()})",
                      xaxis=dict(title=medida, range=[-rango, rango]),
                      yaxis=dict(title="", categoryorder="array", categoryarray=mod[ENTIDAD].tolist()))
    st.plotly_chart(estilo(fig, max(420, 80 + 28 * len(mod))), width="stretch", key="g_cambios")

# ---------------------------------------------------------------------------
# PESTANA 5 - DATOS Y METODOLOGIA
# ---------------------------------------------------------------------------
with tab5:
    st.subheader("Los datos, con los filtros aplicados")
    columnas = ["Entidad", "Sector", "Tipo de Centro Gestor", "Tipo de Gasto", "Inicial", "Disponible",
                "Compromisos", "% Compromisos", "Giros", "% Giros", "Giros / Compromisos", "Por girar"]
    vista = filtrado[columnas].copy()
    for c in ["% Compromisos", "% Giros", "Giros / Compromisos"]:
        vista[c] = vista[c] * 100
    st.dataframe(
        vista, hide_index=True, width="stretch", height=420,
        column_config={
            **{c: st.column_config.NumberColumn(c, format="localized") for c in
               ["Inicial", "Disponible", "Compromisos", "Giros", "Por girar"]},
            **{c: st.column_config.NumberColumn(c, format="%.1f %%") for c in
               ["% Compromisos", "% Giros", "Giros / Compromisos"]},
        },
    )
    d1, d2 = st.columns(2)
    d1.download_button("Descargar en CSV", filtrado[columnas].to_csv(index=False, sep=";", decimal=",")
                       .encode("utf-8-sig"), "ejecucion_bogota_2025.csv", "text/csv")
    buffer = BytesIO()
    filtrado[columnas].to_excel(buffer, index=False, sheet_name="Datos")
    d2.download_button("Descargar en Excel", buffer.getvalue(), "ejecucion_bogota_2025.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.divider()
    g1, g2 = st.columns(2)
    with g1:
        st.subheader("Glosario")
        st.markdown("""
- **Presupuesto inicial:** lo que aprobo el Concejo de Bogota para 2025.
- **Presupuesto disponible:** lo que realmente se podia gastar al cierre, es decir, el inicial mas
  las adiciones y menos los recortes hechos durante la vigencia.
- **Compromisos:** recursos ya amarrados a contratos, nomina, convenios u otras obligaciones,
  con su registro presupuestal.
- **Giros:** pagos que efectivamente salieron de la tesoreria.
- **% Compromisos** = compromisos / disponible. **% Giros** = giros / disponible.
- **Giros / Compromisos:** de lo que se contrato, la parte que ya se pago.
- **Contratado sin pagar** = compromisos - giros. Se paga en 2026 como **reserva presupuestal**.
- **Sin comprometer** = disponible - compromisos. Recursos que no se usaron en la vigencia.
- **Tipo de entidad:** Administracion Central, Establecimientos Publicos, Ente Autonomo
  Universitario y Organismo de Control.
- **Tipo de gasto:** Funcionamiento, Inversion directa, Transferencias y Servicio de la deuda.
""")
    with g2:
        st.subheader("Como se trabajaron los datos")
        ceros = datos[(datos[VALORES] == 0).all(axis=1)]
        st.markdown(f"""
- **Cobertura:** {datos['Entidad'].nunique()} entidades del Presupuesto Anual de Bogota y
  {len(datos)} registros (entidad por tipo de gasto), vigencia 2025, en pesos corrientes.
- **Porcentajes de grupos:** siempre se calculan con la suma de pesos del grupo; nunca se
  promedian porcentajes.
- **Ajustes hechos al leer el archivo** (el Excel original no se modifica): se corrigio
  "Administracion Centrral" por "Administracion Central"; se quitaron las tildes de los textos para
  unificarlos; los porcentajes se recalcularon desde los valores, porque uno venia escrito como texto ("0%").
- **Registros en cero:** {len(ceros)} filas tienen todos sus valores en cero. Se dejan en la tabla,
  pero no aparecen en rankings ni graficos.
- **Revisiones que pasaron sin problema:** no hay valores vacios, negativos ni duplicados; ningun
  compromiso supera lo disponible y ningun giro supera lo comprometido.
- **Sobre Hacienda:** la base suma todas las unidades ejecutoras de la Secretaria de Hacienda,
  incluido el servicio de la deuda y las transferencias que maneja a nombre de toda la ciudad.
""")
        with st.expander(f"Ver los {len(ceros)} registros en cero"):
            st.dataframe(ceros[["Entidad", "Tipo de Gasto"]], hide_index=True, width="stretch")

st.divider()
st.caption("Prueba tecnica, Direccion Distrital de Presupuesto, Secretaria Distrital de Hacienda. "
           "Datos: Consolidado Historico de Ejecuciones, Presupuesto Anual de Bogota 2025, pesos corrientes.")
