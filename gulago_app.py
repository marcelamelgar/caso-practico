"""
GulaGo - Herramienta de Gobierno del Dato
-----------------------------------------
App de Streamlit que lee el catálogo de metadatos (plantilla_definicion_dominios.xlsx)
y muestra: resumen, catálogo de metadatos y linaje, control de calidad, seguimiento
histórico, dominios y responsables, y seguridad y privacidad.

Cómo ejecutarla:
    pip install -r requirements.txt
    streamlit run gulago_app.py

El Excel (plantilla_definicion_dominios.xlsx) debe estar en la misma carpeta que este archivo.
"""

from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------------
# Configuración y marca
# ---------------------------------------------------------------------------
st.set_page_config(page_title="GulaGo - Gobierno del dato", page_icon="🛎️", layout="wide")

EXCEL_POR_DEFECTO = "plantilla_definicion_dominios.xlsx"

NARANJA = "#EE7444"
NARANJA_OSCURO = "#D65A2A"
MORADO = "#7C6FD6"
LAVANDA = "#B9AEE8"
AZUL = "#3B6FE0"
TINTA = "#1F1E24"
GRIS = "#6B6874"
FONDO = "#F6F5F8"
VERDE = "#2E9E6B"
ROJO = "#E04F4F"
AMARILLO = "#E9B949"

COLOR_NIVEL = {"Gold": AMARILLO, "Silver": "#B9B4C7", "Bronze": "#B8734A"}
COLOR_BD = [MORADO, NARANJA, AZUL, LAVANDA, "#5FB3A1", "#F2A27E"]
CATEGORIAS_SENSIBLES = {"Dato personal", "Dato confidencial", "Dato regulatorio"}

LOGO_SVG = f"""
<svg width="54" height="54" viewBox="0 0 64 64" xmlns="http://www.w3.org/2000/svg">
  <rect x="2" y="22" width="14" height="4" rx="2" fill="{AZUL}"/>
  <rect x="0" y="30" width="16" height="4" rx="2" fill="{AZUL}"/>
  <rect x="4" y="38" width="12" height="4" rx="2" fill="{AZUL}"/>
  <circle cx="40" cy="32" r="22" fill="{NARANJA}" stroke="#fff" stroke-width="2"/>
  <path d="M26 39 a14 12 0 0 1 28 0 z" fill="#fff"/>
  <rect x="24" y="40" width="32" height="3" rx="1.5" fill="#fff"/>
  <circle cx="40" cy="25" r="2" fill="#fff"/>
  <path d="M35 20 q2 -3 0 -6 M40 20 q2 -3 0 -6 M45 20 q2 -3 0 -6" stroke="#fff"
        stroke-width="1.8" fill="none" stroke-linecap="round"/>
</svg>
"""

CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Archivo:wght@400;500;600;800&display=swap');
html, body, [class*="css"], .stMarkdown, .stText, .stDataFrame {{
    font-family: 'Archivo', sans-serif;
}}
.stApp {{ background: {FONDO}; }}
.block-container, [data-testid="stMainBlockContainer"] {{
    padding-top: 1.2rem; padding-bottom: 2rem; padding-left: 2rem; padding-right: 2rem;
    max-width: 100% !important;
}}
#MainMenu, footer {{ visibility: hidden; }}
section[data-testid="stSidebar"] {{ background: #FFFFFF; border-right: 1px solid #ECEAF1; }}
h1, h2, h3 {{ color: {TINTA}; font-weight: 800; letter-spacing: -0.02em; }}

.gg-banner {{
    border-radius: 18px; padding: 22px 28px; margin-bottom: 18px; color: #fff;
    background:
      radial-gradient(circle at 82% 45%, rgba(124,111,214,0.95) 0%,
                      rgba(185,174,232,0.75) 22%, rgba(238,116,68,0) 52%),
      {NARANJA};
    display: flex; justify-content: space-between; align-items: center;
}}
.gg-banner .marca {{ display: flex; align-items: center; gap: 14px; }}
.gg-banner .nombre {{ font-size: 2.1rem; font-weight: 800; letter-spacing: -0.03em; color: {TINTA}; line-height: 1; }}
.gg-banner .sub {{ font-size: 0.95rem; opacity: 0.95; }}
.gg-banner .seccion {{ font-size: 1.6rem; font-weight: 800; text-align: right; line-height: 1.1; }}
.gg-banner .seccion small {{ display: block; font-size: 0.85rem; font-weight: 400; opacity: 0.95; }}

.gg-kpi {{
    background: #fff; border: 1px solid #ECEAF1; border-radius: 14px;
    padding: 16px 18px; display: flex; gap: 14px; align-items: center; min-height: 112px; box-sizing: border-box;
}}
.gg-kpi .ico {{
    width: 42px; height: 42px; border-radius: 10px; display: flex; align-items: center;
    justify-content: center; font-weight: 800; font-size: 1.05rem;
}}
.gg-kpi .valor {{ font-size: 1.7rem; font-weight: 800; color: {TINTA}; line-height: 1.05; }}
.gg-kpi .etiqueta {{ font-size: 0.85rem; color: {GRIS}; }}
.gg-kpi .delta {{ font-size: 0.8rem; font-weight: 600; }}

.gg-card {{
    background: #fff; border: 1px solid #ECEAF1; border-radius: 14px;
    padding: 14px 18px 6px 18px; margin-bottom: 14px;
}}
.gg-titulo h4 {{ margin: 2px 0 2px 0; font-size: 1.02rem; font-weight: 700; color: {TINTA}; }}
.gg-titulo p.nota {{ margin: 0 0 4px 0; font-size: 0.82rem; color: {GRIS}; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{
    background: #FFFFFF; border-radius: 14px !important; border-color: #ECEAF1 !important;
}}
[data-testid="stToolbar"], [data-testid="stDecoration"] {{ display: none; }}
header[data-testid="stHeader"] {{ background: transparent; }}
.gg-card h4 {{ margin: 0 0 2px 0; font-size: 1.02rem; font-weight: 700; color: {TINTA}; }}
.gg-card p.nota {{ margin: 0 0 6px 0; font-size: 0.82rem; color: {GRIS}; }}

.gg-tabla {{ width: 100%; border-collapse: collapse; font-size: 0.88rem; table-layout: auto; }}
.gg-tabla th {{
    text-align: left; color: {GRIS}; font-weight: 600; padding: 9px 10px;
    background: #F8F7FB; border-bottom: 1px solid #ECEAF1; position: sticky; top: 0;
}}
.gg-tabla td {{ padding: 9px 10px; border-bottom: 1px solid #F1EFF5; color: {TINTA}; vertical-align: top; }}
.gg-scroll {{ max-height: 460px; overflow-y: auto; overflow-x: hidden; border: 1px solid #ECEAF1;
              border-radius: 12px; background: #fff; margin-bottom: 6px; }}
.gg-tabla td, .gg-tabla th {{ overflow-wrap: anywhere; word-break: break-word; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{ margin-bottom: 4px; }}
div[data-testid="stHorizontalBlock"] {{ gap: 1rem; }}
.gg-codigo {{ font-family: ui-monospace, Menlo, monospace; font-size: 0.78rem; color: {GRIS}; overflow-wrap: anywhere; }}

.pill {{
    display: inline-block; padding: 2px 10px; border-radius: 999px; font-size: 0.78rem;
    font-weight: 600; border: 1px solid; white-space: nowrap;
}}
.pill.ok {{ color: {VERDE}; background: #E8F6EF; border-color: #BFE5D2; }}
.pill.ko {{ color: {ROJO}; background: #FDECEC; border-color: #F6C3C3; }}
.pill.neutro {{ color: {MORADO}; background: #EFEDFB; border-color: #D8D3F5; }}
.pill.aviso {{ color: #B4610E; background: #FDF1E4; border-color: #F5D3AE; }}
.pill.gold {{ color: #8A6A10; background: #FBF3DC; border-color: #EEDB9F; }}
.pill.silver {{ color: #5E5A6B; background: #F1F0F5; border-color: #DCD9E4; }}
.pill.bronze {{ color: #7A4628; background: #F7EBE3; border-color: #E5C8B5; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Carga de datos
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def cargar_excel(fuente):
    hojas = pd.read_excel(fuente, sheet_name=None)
    hojas = {k.strip(): v for k, v in hojas.items()}
    for df in hojas.values():
        df.columns = [str(c).strip() for c in df.columns]

    D = hojas["Dominios"].copy()
    C = hojas["Conceptos"].copy()
    T = hojas["Tablas"].copy()
    F = hojas["Campos"].copy()
    R = hojas["Reglas de calidad"].copy()
    H = hojas.get("Histórico de calidad", pd.DataFrame()).copy()

    for col in ("responsable_dominio", "area_responsable"):
        if col not in D.columns:
            D[col] = "Sin asignar"
        D[col] = D[col].fillna("Sin asignar")

    if F["acepta_null"].dtype != bool:
        F["acepta_null"] = F["acepta_null"].astype(str).str.strip().str.lower().isin(["true", "1", "sí", "si", "yes"])

    R["umbralmin_calidad"] = pd.to_numeric(R["umbralmin_calidad"], errors="coerce")
    R["umbralactual_calidad"] = pd.to_numeric(R["umbralactual_calidad"], errors="coerce")
    R["cumple"] = R["umbralactual_calidad"] >= R["umbralmin_calidad"]
    R["brecha"] = R["umbralactual_calidad"] - R["umbralmin_calidad"]

    C2 = C.merge(D, on="id_subdominio", how="left")
    info_concepto = C2[["id_concepto", "titulo_concepto", "tipo_concepto", "categoria", "nivel",
                        "id_dominio", "titulo_dominio", "titulo_subdominio",
                        "responsable_dominio", "area_responsable"]]
    F2 = F.merge(T, on="id_tabla", how="left").merge(info_concepto, on="id_concepto", how="left")
    R2 = R.merge(info_concepto, on="id_concepto", how="left")

    if not H.empty:
        H["fecha_medicion"] = pd.to_datetime(H["fecha_medicion"])
        H["valor_calidad"] = pd.to_numeric(H["valor_calidad"], errors="coerce")
        H2 = H.merge(R2[["id_reglacalidad", "titulo_reglacalidad", "umbralmin_calidad", "id_concepto",
                         "titulo_concepto", "categoria", "titulo_dominio", "titulo_subdominio",
                         "responsable_dominio", "area_responsable"]],
                     on="id_reglacalidad", how="left")
        if "cumple_umbral" in H2.columns:
            H2["ok"] = H2["cumple_umbral"].astype(str).str.strip().str.lower().isin(["sí", "si", "true", "1", "yes"])
        else:
            H2["ok"] = H2["valor_calidad"] >= H2["umbralmin_calidad"]
    else:
        H2 = pd.DataFrame()

    return {"D": D, "C": C2, "T": T, "F": F2, "R": R2, "H": H2}


# ---------------------------------------------------------------------------
# Utilidades de presentación
# ---------------------------------------------------------------------------
def md(html, destino=None):
    """Escribe HTML en una sola línea: si lleva saltos o sangrías, Markdown lo muestra como código."""
    plano = " ".join(linea.strip() for linea in html.splitlines() if linea.strip())
    (destino or st).markdown(plano, unsafe_allow_html=True)


_titulo_pendiente = {"html": None}

def pct(x, dec=0):
    if pd.isna(x):
        return "–"
    return f"{x * 100:.{dec}f} %"


def num(x, dec=1):
    if pd.isna(x):
        return "–"
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def kpi(col, valor, etiqueta, icono, color=NARANJA, delta=None, delta_color=GRIS):
    delta_html = f'<div class="delta" style="color:{delta_color}">{delta}</div>' if delta else ""
    md(f"""<div class="gg-kpi">
              <div class="ico" style="background:{color}1F;color:{color}">{icono}</div>
              <div><div class="valor">{valor}</div><div class="etiqueta">{etiqueta}</div>{delta_html}</div>
            </div>""", destino=col)


def tarjeta(titulo, nota=None):
    """Guarda el título; el siguiente gráfico o tabla lo dibuja dentro de su misma caja blanca."""
    nota_html = f'<p class="nota">{nota}</p>' if nota else ""
    _titulo_pendiente["html"] = f'<div class="gg-titulo"><h4>{titulo}</h4>{nota_html}</div>'


def _abrir_caja():
    caja = st.container(border=True)
    if _titulo_pendiente["html"]:
        md(_titulo_pendiente["html"], destino=caja)
        _titulo_pendiente["html"] = None
    return caja


def banner(seccion, subtitulo):
    md(
        f"""<div class="gg-banner">
              <div class="marca">{LOGO_SVG}
                <div><div class="nombre">GulaGo</div>
                <div class="sub">Data Governance - Startup Food Delivery</div></div>
              </div>
              <div class="seccion">{seccion}<small>{subtitulo}</small></div>
            </div>"""
    )


def estilo(fig, alto=380, leyenda=True):
    fig.update_layout(
        height=alto,
        margin=dict(l=10, r=10, t=10, b=10),
        paper_bgcolor="white",
        plot_bgcolor="white",
        font=dict(family="Archivo, sans-serif", color=TINTA, size=13),
        showlegend=leyenda,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title_text=""),
        hoverlabel=dict(bgcolor="white", font_size=12),
    )
    fig.update_xaxes(showgrid=False, zeroline=False)
    fig.update_yaxes(showgrid=False, zeroline=False)
    return fig


def grafico(fig):
    caja = _abrir_caja()
    caja.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


def pill(texto, clase):
    return f'<span class="pill {clase}">{texto}</span>'


def pill_nivel(nivel):
    return pill(nivel, str(nivel).lower()) if isinstance(nivel, str) else ""


def tabla_html(filas, columnas, alto=460):
    cabecera = "".join(f"<th>{c}</th>" for c in columnas)
    cuerpo = "".join("<tr>" + "".join(f"<td>{v}</td>" for v in fila) + "</tr>" for fila in filas)
    caja = _abrir_caja()
    md(f'<div class="gg-scroll" style="max-height:{alto}px"><table class="gg-tabla">'
       f"<thead><tr>{cabecera}</tr></thead><tbody>{cuerpo}</tbody></table></div>", destino=caja)


# ---------------------------------------------------------------------------
# Gráficos reutilizables
# ---------------------------------------------------------------------------
def fig_conceptos_dominio(C):
    g = C.groupby(["titulo_dominio", "nivel"]).size().reset_index(name="conceptos")
    orden = C.groupby("titulo_dominio").size().sort_values().index.tolist()
    fig = px.bar(g, x="conceptos", y="titulo_dominio", color="nivel", orientation="h", text="conceptos",
                 color_discrete_map=COLOR_NIVEL,
                 category_orders={"titulo_dominio": orden, "nivel": ["Gold", "Silver", "Bronze"]},
                 labels={"titulo_dominio": "", "conceptos": "Conceptos", "nivel": "Nivel"})
    fig.update_traces(textposition="inside", insidetextanchor="middle")
    fig.update_xaxes(visible=False)
    return estilo(fig, alto=max(260, 34 * len(orden) + 60))


def fig_bala(R):
    r = R.sort_values("brecha", ascending=False)
    colores = [VERDE if c else ROJO for c in r["cumple"]]
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=r["umbralactual_calidad"], y=r["titulo_reglacalidad"], orientation="h",
        marker_color=colores, name="Valor actual",
        text=[num(v) for v in r["umbralactual_calidad"]], textposition="inside",
        insidetextanchor="end", textfont=dict(color="white", size=11),
        customdata=r[["umbralmin_calidad", "titulo_dominio"]].values,
        hovertemplate="<b>%{y}</b><br>Actual: %{x}<br>Umbral: %{customdata[0]}<br>Dominio: %{customdata[1]}<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=r["umbralmin_calidad"], y=r["titulo_reglacalidad"], mode="markers", name="Umbral mínimo",
        marker=dict(symbol="line-ns", size=20, color=TINTA, line=dict(width=3, color=TINTA)),
        hovertemplate="Umbral mínimo: %{x}<extra></extra>",
    ))
    minimo = float(r["umbralactual_calidad"].min()) if len(r) else 60
    fig.update_xaxes(range=[min(50, minimo - 12), 101])
    fig.update_layout(bargap=0.3)
    return estilo(fig, alto=max(260, 24 * len(r) + 60), leyenda=False)


def fig_treemap(F):
    g = F.groupby(["titulo_basedatos", "titulo_tabla"]).size().reset_index(name="campos")
    bds = sorted(g["titulo_basedatos"].dropna().unique())
    mapa = {bd: COLOR_BD[i % len(COLOR_BD)] for i, bd in enumerate(bds)}
    fig = px.treemap(g, path=["titulo_basedatos", "titulo_tabla"], values="campos",
                     color="titulo_basedatos", color_discrete_map=mapa)
    fig.update_traces(texttemplate="<b>%{label}</b><br>%{value} campos", root_color="white",
                      marker=dict(cornerradius=4))
    return estilo(fig, alto=360, leyenda=False)


def fig_categorias(C):
    g = C.groupby("categoria").size().sort_values().reset_index(name="conceptos")
    g["tipo"] = g["categoria"].apply(lambda c: "Sensible" if c in CATEGORIAS_SENSIBLES else "General")
    fig = px.bar(g, x="conceptos", y="categoria", orientation="h", text="conceptos", color="tipo",
                 color_discrete_map={"Sensible": NARANJA, "General": LAVANDA},
                 labels={"categoria": "", "conceptos": "Conceptos"})
    fig.update_traces(textposition="outside")
    fig.update_xaxes(visible=False)
    return estilo(fig, alto=max(260, 30 * len(g) + 60))


def fig_sankey(F):
    g = F.groupby(["titulo_dominio", "titulo_tabla", "titulo_basedatos"]).size().reset_index(name="campos")
    nodos = list(dict.fromkeys(g["titulo_dominio"].tolist() + g["titulo_tabla"].tolist() + g["titulo_basedatos"].tolist()))
    idx = {n: i for i, n in enumerate(nodos)}
    a = g.groupby(["titulo_dominio", "titulo_tabla"])["campos"].sum().reset_index()
    b = g.groupby(["titulo_tabla", "titulo_basedatos"])["campos"].sum().reset_index()
    origen = [idx[x] for x in a["titulo_dominio"]] + [idx[x] for x in b["titulo_tabla"]]
    destino = [idx[x] for x in a["titulo_tabla"]] + [idx[x] for x in b["titulo_basedatos"]]
    valor = a["campos"].tolist() + b["campos"].tolist()
    dominios = set(g["titulo_dominio"])
    bds = set(g["titulo_basedatos"])
    color_nodo = [NARANJA if n in dominios else (MORADO if n in bds else LAVANDA) for n in nodos]
    fig = go.Figure(go.Sankey(
        node=dict(label=nodos, color=color_nodo, pad=12, thickness=14, line=dict(width=0)),
        link=dict(source=origen, target=destino, value=valor, color="rgba(124,111,214,0.18)"),
        textfont=dict(color=GRIS, size=12, family="Archivo, sans-serif"),
    ))
    try:
        fig.update_traces(textfont_shadow="none")  # versiones recientes de Plotly ponen sombra al texto
    except (ValueError, AttributeError):
        pass
    return estilo(fig, alto=max(420, 18 * len(nodos)), leyenda=False)


# ---------------------------------------------------------------------------
# Barra lateral: fuente, navegación y filtros
# ---------------------------------------------------------------------------
md(
    f'<div style="display:flex;align-items:center;gap:10px;margin:4px 0 14px 0">{LOGO_SVG}'
    f'<div><div style="font-weight:800;font-size:1.4rem;color:{TINTA};line-height:1">GulaGo</div>'
    f'<div style="font-size:0.8rem;color:{GRIS}">Gobierno del dato</div></div></div>',
    destino=st.sidebar,
)

PAGINAS = [
    "Resumen",
    "Catálogo y linaje",
    "Control de calidad",
    "Seguimiento histórico",
    "Dominios y responsables",
    "Seguridad y privacidad",
]
pagina = st.sidebar.radio("Navegación", PAGINAS, label_visibility="collapsed")

st.sidebar.markdown("---")
ruta_local = Path(__file__).parent / EXCEL_POR_DEFECTO
if not ruta_local.exists():
    st.error(f"No encuentro **{EXCEL_POR_DEFECTO}**. Guárdalo en la misma carpeta que esta app.")
    st.stop()
datos = cargar_excel(str(ruta_local))

D, C, T, F, R, H = (datos[k] for k in ("D", "C", "T", "F", "R", "H"))

st.sidebar.markdown("**Filtros**")
dom_sel = st.sidebar.multiselect("Dominio", sorted(D["titulo_dominio"].dropna().unique()), placeholder="Todos")
sub_opciones = D[D["titulo_dominio"].isin(dom_sel)] if dom_sel else D
sub_sel = st.sidebar.multiselect("Subdominio", sorted(sub_opciones["titulo_subdominio"].dropna().unique()),
                                 placeholder="Todos")
resp_sel = st.sidebar.multiselect("Responsable", sorted(D["responsable_dominio"].dropna().unique()),
                                  placeholder="Todos")
objetivo = st.sidebar.slider("Objetivo de cumplimiento", 50, 100, 90, step=5, format="%d %%") / 100

# Aplicar filtros a todas las tablas a través del concepto
mask = pd.Series(True, index=C.index)
if dom_sel:
    mask &= C["titulo_dominio"].isin(dom_sel)
if sub_sel:
    mask &= C["titulo_subdominio"].isin(sub_sel)
if resp_sel:
    mask &= C["responsable_dominio"].isin(resp_sel)
Cf = C[mask]
ids = set(Cf["id_concepto"])
Ff = F[F["id_concepto"].isin(ids)]
Rf = R[R["id_concepto"].isin(ids)]
Hf = H[H["id_concepto"].isin(ids)] if not H.empty else H
Df = D[D["id_subdominio"].isin(Cf["id_subdominio"])]

if Cf.empty:
    banner(pagina, "Sin resultados")
    st.warning("No hay conceptos para la combinación de filtros elegida.")
    st.stop()

st.sidebar.caption(f"{len(Cf)} conceptos - {len(Ff)} campos - {len(Rf)} reglas en la vista actual")


# ---------------------------------------------------------------------------
# Página: Resumen
# ---------------------------------------------------------------------------
if pagina == "Resumen":
    banner("Resumen", "Estado general del catálogo y su calidad")

    fila1 = st.columns(3)
    kpi(fila1[0], Df["id_dominio"].nunique(), "Dominios", "D", NARANJA)
    kpi(fila1[1], Df["id_subdominio"].nunique(), "Subdominios", "S", NARANJA)
    kpi(fila1[2], Cf["id_concepto"].nunique(), "Conceptos de negocio", "C", MORADO)
    st.write("")
    fila2 = st.columns(3)
    kpi(fila2[0], Ff["id_campo"].nunique(), "Campos", "F", MORADO)
    kpi(fila2[1], Ff["id_tabla"].nunique(), "Tablas", "T", AZUL)
    tasa = Rf["cumple"].mean() if len(Rf) else float("nan")
    kpi(fila2[2], pct(tasa), "Reglas que cumplen", "✓", VERDE if tasa >= objetivo else ROJO,
        delta=f"{int(Rf['cumple'].sum())} de {len(Rf)} reglas" if len(Rf) else None)

    st.write("")
    tarjeta("Reglas de calidad vs umbral mínimo", "La raya negra marca el umbral; en rojo, las que no lo alcanzan")
    grafico(fig_bala(Rf))

    izq, der = st.columns(2)
    with izq:
        tarjeta("Conceptos por dominio y nivel", "Gold = conceptos críticos para el negocio")
        grafico(fig_conceptos_dominio(Cf))
    with der:
        tarjeta("Conceptos por categoría de dato", "En naranja, las categorías sensibles (RGPD)")
        grafico(fig_categorias(Cf))

    tarjeta("Campos por base de datos y tabla", "Dónde vive cada dato del catálogo")
    grafico(fig_treemap(Ff))


# ---------------------------------------------------------------------------
# Página: Catálogo y linaje
# ---------------------------------------------------------------------------
elif pagina == "Catálogo y linaje":
    banner("Catálogo y linaje", "Gestión de metadatos: glosario, diccionario y linaje")

    busqueda = st.text_input("Buscar en el catálogo", placeholder="Ej.: margen, cliente, FACT_PEDIDO…")
    t1, t2, t3 = st.tabs(["Glosario de conceptos", "Catálogo de campos", "Linaje"])

    with t1:
        g = Cf.copy()
        if busqueda:
            b = busqueda.lower()
            g = g[g[["titulo_concepto", "desc_concepto", "titulo_dominio", "titulo_subdominio"]]
                  .astype(str).apply(lambda s: s.str.lower().str.contains(b, regex=False)).any(axis=1)]
        campos_por_concepto = Ff.groupby("id_concepto")["titulo_campo"].apply(lambda s: ", ".join(sorted(set(s))))
        reglas_por_concepto = Rf.groupby("id_concepto").size()
        filas = []
        for _, r in g.sort_values(["titulo_dominio", "titulo_concepto"]).iterrows():
            filas.append([
                f"<b>{r['titulo_concepto']}</b><br><span class='gg-codigo'>{r['id_concepto']}</span>",
                r["desc_concepto"],
                f"{r['titulo_dominio']}<br><span class='gg-codigo'>{r['titulo_subdominio']}</span>",
                pill(r["tipo_concepto"], "neutro"),
                pill_nivel(r["nivel"]),
                pill(r["categoria"], "aviso" if r["categoria"] in CATEGORIAS_SENSIBLES else "neutro"),
                f"<span class='gg-codigo'>{campos_por_concepto.get(r['id_concepto'], '—')}</span>",
                int(reglas_por_concepto.get(r["id_concepto"], 0)),
                f"{r['responsable_dominio']}",
            ])
        st.caption(f"{len(filas)} conceptos")
        tabla_html(filas, ["Concepto", "Definición", "Dominio", "Tipo", "Nivel", "Categoría",
                           "Campos", "Reglas", "Responsable"], alto=560)

    with t2:
        f = Ff.copy()
        if busqueda:
            b = busqueda.lower()
            f = f[f[["titulo_campo", "desc_campo", "titulo_tabla", "titulo_concepto"]]
                  .astype(str).apply(lambda s: s.str.lower().str.contains(b, regex=False)).any(axis=1)]
        vista = f[["titulo_basedatos", "titulo_tabla", "titulo_campo", "tipo_campo", "desc_campo",
                   "longitud_maxima", "acepta_null", "titulo_concepto", "titulo_dominio"]].rename(columns={
            "titulo_basedatos": "Base de datos", "titulo_tabla": "Tabla", "titulo_campo": "Campo",
            "tipo_campo": "Tipo", "desc_campo": "Descripción", "longitud_maxima": "Longitud",
            "acepta_null": "Acepta nulos", "titulo_concepto": "Concepto", "titulo_dominio": "Dominio"})
        st.caption(f"{len(vista)} campos en {vista['Tabla'].nunique()} tablas")
        st.dataframe(vista.sort_values(["Base de datos", "Tabla", "Campo"]), hide_index=True,
                     use_container_width=True, height=560,
                     column_config={"Acepta nulos": st.column_config.CheckboxColumn("Acepta nulos")})

    with t3:
        tarjeta("Linaje dominio → tabla → base de datos",
                "El grosor de cada flujo es el número de campos. Muestra de qué dominios de negocio se alimenta cada tabla y dónde se almacena.")
        grafico(fig_sankey(Ff))


# ---------------------------------------------------------------------------
# Página: Control de calidad
# ---------------------------------------------------------------------------
elif pagina == "Control de calidad":
    banner("Control de calidad", "Reglas, umbrales y estado actual")

    total, ok = len(Rf), int(Rf["cumple"].sum())
    c = st.columns(4)
    kpi(c[0], total, "Reglas definidas", "#", MORADO)
    kpi(c[1], ok, "Reglas que cumplen", "✓", VERDE)
    kpi(c[2], total - ok, "Reglas en alerta", "✕", ROJO)
    kpi(c[3], num(Rf["umbralactual_calidad"].mean()) if total else "–", "Calidad media", "%", AZUL)

    st.write("")
    estado = st.radio("Estado", ["Todas", "En alerta", "Cumplen"], horizontal=True)
    r = Rf.copy()
    if estado == "En alerta":
        r = r[~r["cumple"]]
    elif estado == "Cumplen":
        r = r[r["cumple"]]

    filas = []
    for _, x in r.sort_values("brecha").iterrows():
        filas.append([
            pill("Cumple", "ok") if x["cumple"] else pill("No cumple", "ko"),
            f"<b>{x['titulo_reglacalidad']}</b><br><span class='gg-codigo'>{x['id_reglacalidad']}</span>",
            f"<span class='gg-codigo'>{x['desc_reglacalidad']}</span>",
            x["titulo_concepto"],
            f"{x['titulo_dominio']}<br><span class='gg-codigo'>{x['responsable_dominio']}</span>",
            num(x["umbralactual_calidad"]),
            num(x["umbralmin_calidad"]),
            f"<b style='color:{VERDE if x['brecha'] >= 0 else ROJO}'>{num(x['brecha'])}</b>",
        ])
    tabla_html(filas, ["Estado", "Regla", "Control técnico", "Concepto", "Dominio - Responsable",
                       "Actual", "Umbral", "Brecha"], alto=420)

    st.write("")
    tarjeta("Reglas vs umbral mínimo", "La raya negra marca el umbral; en rojo, las que no lo alcanzan")
    grafico(fig_bala(r if len(r) else Rf))

    tarjeta("Cumplimiento por dominio", "Porcentaje de reglas que alcanzan su umbral")
    g = Rf.groupby("titulo_dominio")["cumple"].mean().sort_values().reset_index()
    fig = px.bar(g, x="cumple", y="titulo_dominio", orientation="h",
                 text=[pct(v) for v in g["cumple"]], labels={"titulo_dominio": "", "cumple": ""})
    fig.update_traces(marker_color=[VERDE if v >= objetivo else (AMARILLO if v >= 0.6 else ROJO) for v in g["cumple"]],
                      textposition="outside", cliponaxis=False)
    fig.add_vline(x=objetivo, line_dash="dot", line_color=TINTA,
                  annotation_text=f"Objetivo {pct(objetivo)}", annotation_position="top")
    fig.update_xaxes(visible=False, range=[0, 1.2])
    estilo(fig, alto=max(280, 34 * len(g) + 80), leyenda=False)
    fig.update_layout(margin=dict(l=10, r=40, t=36, b=10))
    grafico(fig)


# ---------------------------------------------------------------------------
# Página: Seguimiento histórico
# ---------------------------------------------------------------------------
elif pagina == "Seguimiento histórico":
    banner("Seguimiento histórico", "Monitoreo continuo de la calidad mes a mes")

    if Hf.empty:
        st.info("El Excel no tiene la hoja **Histórico de calidad**, o no hay mediciones para estos filtros.")
        st.stop()

    meses = sorted(Hf["fecha_medicion"].unique())
    ultimo, primero = meses[-1], meses[0]
    anterior = meses[-2] if len(meses) > 1 else meses[-1]
    h_ult = Hf[Hf["fecha_medicion"] == ultimo]
    tasa_ult = h_ult["ok"].mean()
    tasa_pri = Hf[Hf["fecha_medicion"] == primero]["ok"].mean()
    variacion = (tasa_ult - tasa_pri) * 100
    nombre_mes = pd.Timestamp(ultimo).strftime("%m/%Y")
    nombre_pri = pd.Timestamp(primero).strftime("%m/%Y")

    c = st.columns(4)
    kpi(c[0], pct(tasa_ult), f"Cumplimiento {nombre_mes}", "✓", VERDE if tasa_ult >= objetivo else ROJO,
        delta=f"{variacion:+.1f} pp vs {nombre_pri}".replace(".", ","),
        delta_color=VERDE if variacion >= 0 else ROJO)
    kpi(c[1], int((~h_ult["ok"]).sum()), "Reglas en alerta este mes", "!", ROJO)
    kpi(c[2], num(h_ult["valor_calidad"].mean()), "Calidad media del mes", "%", AZUL)
    kpi(c[3], len(meses), "Meses medidos", "M", MORADO,
        delta=f"{len(Hf)} mediciones")

    st.write("")
    izq, der = st.columns(2)
    with izq:
        tarjeta("Evolución mensual del cumplimiento", "Porcentaje de reglas que alcanzan su umbral cada mes")
        g = Hf.groupby("fecha_medicion")["ok"].mean().reset_index()
        fig = px.line(g, x="fecha_medicion", y="ok", markers=True, text=[pct(v) for v in g["ok"]],
                      labels={"fecha_medicion": "", "ok": ""})
        fig.update_traces(line=dict(color=NARANJA, width=3), marker=dict(size=9, color=NARANJA),
                          textposition="top center")
        fig.add_hline(y=objetivo, line_dash="dot", line_color=MORADO,
                      annotation_text=f"Objetivo {pct(objetivo)}", annotation_position="bottom right")
        fig.update_yaxes(tickformat=".0%", range=[max(0, min(g["ok"].min(), objetivo) - 0.1), 1.02])
        fig.update_xaxes(tickformat="%b %Y", dtick="M1")
        grafico(estilo(fig, alto=360, leyenda=False))

    with der:
        tarjeta("Semáforo por dominio y mes", "Cumplimiento de reglas de cada dominio; entre paréntesis, su responsable")
        hm = Hf.assign(etiqueta=Hf["titulo_dominio"] + " (" + Hf["responsable_dominio"] + ")")
        piv = hm.pivot_table(index="etiqueta", columns="fecha_medicion", values="ok", aggfunc="mean")
        piv = piv.loc[piv.mean(axis=1).sort_values().index]
        piv.columns = [pd.Timestamp(m).strftime("%b %y") for m in piv.columns]
        fig = px.imshow(piv, text_auto=".0%", aspect="auto", zmin=0, zmax=1,
                        color_continuous_scale=[[0, ROJO], [0.6, AMARILLO], [1, VERDE]])
        fig.update_layout(coloraxis_showscale=False)
        fig.update_xaxes(side="top", title="")
        fig.update_yaxes(title="")
        grafico(estilo(fig, alto=max(320, 32 * len(piv) + 60), leyenda=False))

    izq, der = st.columns([2, 3])
    with izq:
        tarjeta(f"Cumplimiento por responsable ({nombre_mes})", "Data owners de cada dominio")
        g = h_ult.groupby("responsable_dominio")["ok"].mean().sort_values().reset_index()
        fig = px.bar(g, x="ok", y="responsable_dominio", orientation="h", text=[pct(v) for v in g["ok"]],
                     labels={"responsable_dominio": "", "ok": ""})
        fig.update_traces(marker_color=[VERDE if v >= objetivo else (AMARILLO if v >= 0.6 else ROJO) for v in g["ok"]],
                          textposition="outside", cliponaxis=False)
        fig.update_xaxes(visible=False, range=[0, 1.2])
        grafico(estilo(fig, alto=max(260, 40 * len(g) + 60), leyenda=False))

    with der:
        tarjeta(f"Reglas en alerta ({nombre_mes})", "Tendencia respecto al mes anterior")
        previo = Hf[Hf["fecha_medicion"] == anterior].set_index("id_reglacalidad")["valor_calidad"]
        filas = []
        for _, x in h_ult[~h_ult["ok"]].assign(brecha=lambda d: d["valor_calidad"] - d["umbralmin_calidad"]) \
                .sort_values("brecha").iterrows():
            ant = previo.get(x["id_reglacalidad"])
            if ant is None or pd.isna(ant) or ultimo == anterior:
                tendencia = "–"
            elif x["valor_calidad"] > ant:
                tendencia = f"<span style='color:{VERDE}'>▲ mejora</span>"
            elif x["valor_calidad"] < ant:
                tendencia = f"<span style='color:{ROJO}'>▼ empeora</span>"
            else:
                tendencia = "= igual"
            filas.append([
                pill("Alerta", "ko"),
                f"<b>{x['titulo_reglacalidad']}</b>",
                f"{x['titulo_dominio']}<br><span class='gg-codigo'>{x['responsable_dominio']}</span>",
                num(x["valor_calidad"]),
                num(x["umbralmin_calidad"]),
                tendencia,
            ])
        if filas:
            tabla_html(filas, ["Estado", "Regla", "Dominio - Responsable", "Valor", "Umbral", "Tendencia"], alto=330)
        else:
            st.success("Ninguna regla en alerta este mes para los filtros elegidos.")

    tarjeta("Detalle de una regla", "Elige una regla para ver su evolución frente al umbral")
    caja_detalle = _abrir_caja()
    reglas = Hf.drop_duplicates("id_reglacalidad").sort_values("titulo_reglacalidad")
    opciones = dict(zip(reglas["titulo_reglacalidad"], reglas["id_reglacalidad"]))
    elegida = caja_detalle.selectbox("Regla", list(opciones.keys()), label_visibility="collapsed")
    serie = Hf[Hf["id_reglacalidad"] == opciones[elegida]].sort_values("fecha_medicion")
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=serie["fecha_medicion"], y=serie["valor_calidad"], mode="lines+markers+text",
                             text=[num(v) for v in serie["valor_calidad"]], textposition="top center",
                             line=dict(color=NARANJA, width=3), marker=dict(size=9,
                             color=[VERDE if o else ROJO for o in serie["ok"]]), name="Valor"))
    fig.add_trace(go.Scatter(x=serie["fecha_medicion"], y=serie["umbralmin_calidad"], mode="lines",
                             line=dict(color=TINTA, dash="dot"), name="Umbral mínimo"))
    fig.update_xaxes(tickformat="%b %Y", dtick="M1")
    caja_detalle.plotly_chart(estilo(fig, alto=300), use_container_width=True, config={"displayModeBar": False})


# ---------------------------------------------------------------------------
# Página: Dominios y responsables
# ---------------------------------------------------------------------------
elif pagina == "Dominios y responsables":
    banner("Dominios y responsables", "Definición de dominios y asignación de data owners")

    c = st.columns(4)
    kpi(c[0], Df["id_dominio"].nunique(), "Dominios", "D", NARANJA)
    kpi(c[1], Df["id_subdominio"].nunique(), "Subdominios", "S", NARANJA)
    kpi(c[2], Df["responsable_dominio"].nunique(), "Responsables", "R", MORADO)
    sin_resp = Df[Df["responsable_dominio"].eq("Sin asignar")]["id_dominio"].nunique()
    kpi(c[3], sin_resp, "Dominios sin responsable", "?", ROJO if sin_resp else VERDE)

    st.write("")
    resumen = []
    for (dom_id, dom), grupo in Df.groupby(["id_dominio", "titulo_dominio"]):
        cs = Cf[Cf["id_dominio"] == dom_id]
        rs = Rf[Rf["id_concepto"].isin(cs["id_concepto"])]
        tasa = rs["cumple"].mean() if len(rs) else float("nan")
        resumen.append({
            "dominio": dom,
            "responsable": grupo["responsable_dominio"].iloc[0],
            "area": grupo["area_responsable"].iloc[0],
            "subdominios": ", ".join(grupo["titulo_subdominio"]),
            "conceptos": len(cs),
            "gold": int((cs["nivel"] == "Gold").sum()),
            "reglas": len(rs),
            "tasa": tasa,
        })
    resumen = pd.DataFrame(resumen).sort_values("dominio")

    filas = []
    for _, x in resumen.iterrows():
        if pd.isna(x["tasa"]):
            estado = pill("Sin reglas", "neutro")
        elif x["tasa"] >= objetivo:
            estado = pill(pct(x["tasa"]), "ok")
        elif x["tasa"] >= 0.6:
            estado = pill(pct(x["tasa"]), "aviso")
        else:
            estado = pill(pct(x["tasa"]), "ko")
        filas.append([f"<b>{x['dominio']}</b>", f"{x['responsable']}<br><span class='gg-codigo'>{x['area']}</span>",
                      x["subdominios"], x["conceptos"], x["gold"], x["reglas"], estado])
    tabla_html(filas, ["Dominio", "Responsable - Área", "Subdominios", "Conceptos", "Gold", "Reglas",
                       "Cumplimiento"], alto=480)

    st.write("")
    izq, der = st.columns(2)
    with izq:
        tarjeta("Conceptos a cargo de cada responsable", "Por nivel de criticidad")
        g = Cf.groupby(["responsable_dominio", "nivel"]).size().reset_index(name="conceptos")
        orden = Cf.groupby("responsable_dominio").size().sort_values().index.tolist()
        fig = px.bar(g, x="conceptos", y="responsable_dominio", color="nivel", orientation="h", text="conceptos",
                     color_discrete_map=COLOR_NIVEL,
                     category_orders={"responsable_dominio": orden, "nivel": ["Gold", "Silver", "Bronze"]},
                     labels={"responsable_dominio": "", "conceptos": ""})
        fig.update_xaxes(visible=False)
        grafico(estilo(fig, alto=max(260, 40 * len(orden) + 60)))
    with der:
        tarjeta("Cumplimiento de calidad por responsable", "Reglas que alcanzan su umbral (estado actual)")
        g = Rf.groupby("responsable_dominio")["cumple"].mean().sort_values().reset_index()
        fig = px.bar(g, x="cumple", y="responsable_dominio", orientation="h", text=[pct(v) for v in g["cumple"]],
                     labels={"responsable_dominio": "", "cumple": ""})
        fig.update_traces(marker_color=[VERDE if v >= objetivo else (AMARILLO if v >= 0.6 else ROJO) for v in g["cumple"]],
                          textposition="outside", cliponaxis=False)
        fig.update_xaxes(visible=False, range=[0, 1.2])
        grafico(estilo(fig, alto=max(260, 40 * len(g) + 60), leyenda=False))


# ---------------------------------------------------------------------------
# Página: Seguridad y privacidad
# ---------------------------------------------------------------------------
elif pagina == "Seguridad y privacidad":
    banner("Seguridad y privacidad", "Datos sensibles, ubicación y cumplimiento RGPD")

    sens = Cf[Cf["categoria"].isin(CATEGORIAS_SENSIBLES)]
    fs = Ff[Ff["id_concepto"].isin(sens["id_concepto"])]
    rs = Rf[Rf["id_concepto"].isin(sens["id_concepto"])
            | Rf["titulo_reglacalidad"].str.contains("RGPD|personal|teléfono|telefono", case=False, regex=True)]

    c = st.columns(4)
    kpi(c[0], len(sens), "Conceptos sensibles", "!", NARANJA,
        delta=f"{pct(len(sens) / len(Cf))} del catálogo" if len(Cf) else None)
    kpi(c[1], len(fs), "Campos con datos sensibles", "F", MORADO)
    kpi(c[2], fs["id_tabla"].nunique(), "Tablas que los contienen", "T", AZUL)
    kpi(c[3], f"{int(rs['cumple'].sum())}/{len(rs)}" if len(rs) else "–", "Reglas de privacidad que cumplen", "✓",
        VERDE if len(rs) and rs["cumple"].all() else ROJO)

    st.write("")
    izq, der = st.columns([3, 2])
    with izq:
        tarjeta("Inventario de datos sensibles", "Qué dato sensible hay, en qué campo y en qué base de datos se guarda")
        filas = []
        for _, x in fs.sort_values(["titulo_basedatos", "titulo_tabla"]).iterrows():
            filas.append([
                pill(x["categoria"], "aviso"),
                f"<b>{x['titulo_concepto']}</b>",
                f"<span class='gg-codigo'>{x['titulo_tabla']}.{x['titulo_campo']}</span>",
                x["titulo_basedatos"],
                x["titulo_dominio"],
            ])
        if filas:
            tabla_html(filas, ["Categoría", "Concepto", "Tabla.Campo", "Base de datos", "Dominio"], alto=380)
        else:
            st.info("No hay datos sensibles en la vista actual.")
    with der:
        tarjeta("¿Dónde se almacenan los campos sensibles?",
                "Por RGPD, el nombre y el teléfono del cliente solo viven en el sistema operacional (OLTP)")
        if len(fs):
            g = fs.groupby("titulo_basedatos").size().reset_index(name="campos")
            fig = px.pie(g, names="titulo_basedatos", values="campos", hole=0.6,
                         color_discrete_sequence=[NARANJA, MORADO, AZUL, LAVANDA])
            fig.update_traces(textinfo="label+value")
            grafico(estilo(fig, alto=300, leyenda=False))

    tarjeta("Reglas de calidad sobre datos sensibles y RGPD")
    filas = [[pill("Cumple", "ok") if x["cumple"] else pill("No cumple", "ko"),
              f"<b>{x['titulo_reglacalidad']}</b>", f"<span class='gg-codigo'>{x['desc_reglacalidad']}</span>",
              num(x["umbralactual_calidad"]), num(x["umbralmin_calidad"])]
             for _, x in rs.sort_values("brecha").iterrows()]
    if filas:
        tabla_html(filas, ["Estado", "Regla", "Control técnico", "Actual", "Umbral"], alto=260)

    st.write("")