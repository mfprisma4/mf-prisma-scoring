"""MF PRISMA | Scoring y Cumplimiento — flujo único, uso local.

Cargar las cinco fuentes -> procesar -> consultar -> exportar.
Las coincidencias son indicios sujetos a validación de Cumplimiento.
"""
from __future__ import annotations

from hashlib import sha256
from pathlib import Path
import unicodedata

import pandas as pd
import streamlit as st

from src.consolidation import consolidate, clean_doc
from src.reporting import build_scoring_report, make_report
from src.scoring_original import make_scoring_original
from src.sources import SPECS, SourceSchemaError, read_source, source_manifest

ROOT = Path(__file__).resolve().parent
LOGO = ROOT / "assets" / "logo_empresa.png"
ROLES = ("scoring", "cartera", "ahorros", "listas", "relacionados")

st.set_page_config(
    page_title="MF PRISMA | Scoring y Cumplimiento",
    page_icon=str(LOGO),
    layout="wide",
    initial_sidebar_state="collapsed",
)
st.markdown("""
<style>
.block-container {max-width:1250px;padding-top:1.4rem;padding-bottom:2rem}
[data-testid="stSidebar"]{display:none}
#MainMenu,footer{visibility:hidden}
hr{margin:1rem 0}
h1,h2,h3{letter-spacing:-.03em}
h1{font-size:2rem!important;color:#176FA9;font-weight:750;margin-top:0}
[data-testid="stMetric"]{background:#F5F8FC;border:1px solid #E1EAF1;border-radius:12px;padding:12px 16px}
[data-testid="stMetricValue"]{color:#176FA9}
.stButton button[kind="primary"]{border-radius:9px;background:#176FA9;border-color:#176FA9}
[data-testid="stFileUploader"]{border-radius:10px}
.subtitle{font-size:.94rem;color:#556A79}
</style>
""", unsafe_allow_html=True)


def normalized_filename(filename: str) -> str:
    folded = unicodedata.normalize("NFKD", filename.casefold())
    return "".join(c for c in folded if not unicodedata.combining(c)).replace("-", "_").replace(" ", "_")


def detect_role(filename: str) -> str | None:
    name = normalized_filename(filename)
    if "relacionad" in name:
        return "relacionados"
    if "data_full" in name or ("full" in name and "2026" in name):
        return "listas"
    if "cartera" in name:
        return "cartera"
    if "ahorro" in name:
        return "ahorros"
    if "scoring" in name or "resumen" in name:
        return "scoring"
    return None


def scoring_month(filename: str) -> str:
    """Mes de corte rotulado únicamente si aparece en el nombre del Scoring."""
    normalized = normalized_filename(filename)
    months = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "setiembre", "septiembre", "octubre", "noviembre", "diciembre")
    for m in months:
        if m in normalized:
            return m.capitalize()
    return ""


st.image(str(LOGO), width=245)
st.title("Scoring y Cumplimiento")
st.markdown('<p class="subtitle">Consolida las fuentes de socios, identifica coincidencias PEP y genera el Excel de revisión.</p>', unsafe_allow_html=True)

uploaded = st.file_uploader(
    "Cargar las 5 bases de trabajo",
    type=["xlsx"],
    accept_multiple_files=True,
    help="Puedes seleccionar los cinco archivos a la vez. Se reconocen por sus nombres: Resumen, Cartera, Ahorros, Data_Full y PEP_relacionados.",
)
files: dict[str, tuple[str, bytes]] = {}
unknown: list[str] = []
repeated: list[str] = []
for item in uploaded:
    role = detect_role(item.name)
    if role is None:
        unknown.append(item.name)
    elif role in files:
        repeated.append(SPECS[role].title)
    else:
        files[role] = (item.name, item.getvalue())

loaded = len(files)
st.caption(f"**{loaded} de 5 bases reconocidas** · " + "  ·  ".join(
    f"{'✓' if r in files else '○'} {SPECS[r].title}" for r in ROLES
))
if unknown or repeated:
    st.error("Hay archivos que no se pudieron asignar: " + ", ".join(unknown + repeated) + ". Revisa sus nombres y elimina duplicados.")

ready = loaded == 5 and not unknown and not repeated
clicked = st.button("Procesar bases", type="primary", disabled=not ready)
current_signature = tuple((r, sha256(data).hexdigest()) for r, (_, data) in sorted(files.items()))

if clicked:
    try:
        with st.spinner("Relacionando socios y verificando coincidencias..."):
            raw = {}
            for role in ("cartera", "ahorros", "scoring"):
                filename, content = files[role]
                raw[role] = read_source(content, role, filename)
            match_docs = set().union(*(set(f.documento.map(clean_doc)) for f in raw.values()))
            match_docs.discard("")
            for role in ("listas", "relacionados"):
                filename, content = files[role]
                raw[role] = read_source(content, role, filename, match_documents=match_docs)
            result = consolidate(raw)
            st.session_state["result"] = result
            st.session_state["manifest"] = source_manifest(files)
            st.session_state["table"] = build_scoring_report(result)
            st.session_state["signature"] = current_signature
            st.session_state["scoring_original_bytes"] = files["scoring"][1]
            st.session_state["periodo"] = scoring_month(files["scoring"][0])
            st.session_state.pop("report", None)
        st.success("Consolidación finalizada. Ya puedes consultar y descargar el resultado.")
    except (SourceSchemaError, ValueError) as exc:
        st.error(str(exc))
    except Exception as exc:
        st.error(f"No se pudo procesar el archivo ({type(exc).__name__}). Revisa las estructuras de las fuentes.")

result = st.session_state.get("result")
if result is not None and st.session_state.get("signature") != current_signature:
    result = None
    st.info("Has cambiado los archivos; vuelve a pulsar **Procesar bases** para actualizar los resultados.")

if result is None:
    if not ready:
        st.caption("Selecciona los cinco Excel y pulsa **Procesar bases**. No es necesario cargar cada uno en una pantalla distinta.")
else:
    base = result.socios
    table = st.session_state["table"]
    alert_pep = int((base.pep_directo_indicio | base.pep_relacionado_indicio).sum())
    need_review = int(base.revision_actualizacion.ne("").sum())
    st.divider()
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Socios consolidados", f"{len(base):,}")
    m2.metric("Indicios PEP / familiares", f"{alert_pep:,}")
    m3.metric("Scoring MUY ALTO", f"{int(base.scoring_muy_alto.sum()):,}")
    m4.metric("Revisión de Scoring", f"{need_review:,}")

    top, download_col = st.columns([3, 1], vertical_alignment="bottom")
    with top:
        st.subheader("Resultado consolidado")
    with download_col:
        if "report" not in st.session_state:
            with st.spinner("Preparando Excel..."):
                st.session_state["report"] = make_scoring_original(st.session_state["scoring_original_bytes"], result, periodo=st.session_state["periodo"])
        st.download_button(
            "Descargar Scoring enriquecido", st.session_state["report"],
            file_name="MF_PRISMA_Scoring_Original_Enriquecido.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", use_container_width=True,
        )

    fcol, qcol = st.columns([2, 2])
    with fcol:
        option = st.selectbox("Mostrar", [
            "Casos relevantes", "Revisión de Scoring", "PEP y relacionados", "Scoring MUY ALTO", "Todos", "Sin Cartera ni Ahorros"
        ], label_visibility="collapsed")
    with qcol:
        query = st.text_input("Buscar documento", placeholder="Buscar por número de documento", label_visibility="collapsed")

    filter_mask = pd.Series(True, index=base.index)
    if option == "Casos relevantes":
        filter_mask = base.requiere_revision
    elif option == "Revisión de Scoring":
        filter_mask = base.revision_actualizacion.ne("")
    elif option == "PEP y relacionados":
        filter_mask = base.pep_directo_indicio | base.pep_relacionado_indicio
    elif option == "Scoring MUY ALTO":
        filter_mask = base.scoring_muy_alto
    elif option == "Sin Cartera ni Ahorros":
        filter_mask = base.vinculacion.eq("Solo Scoring")
    if query.strip():
        filter_mask &= base.documento.astype(str).str.contains(query.strip(), regex=False)

    selected = table.loc[filter_mask.values]
    view_fields = [
        "Documento", "Socio", "Calificación global", "PEP / tipo de lista",
        "Familiaridad / relación", "Cartera: desembolso más reciente",
        "Ahorros: último movimiento más reciente", "Vinculación en fuentes", "Revisión requerida",
    ]
    st.caption(f"{len(selected):,} registros · Vista resumida. El Excel conserva el formato original de SOFICOP y agrega ocho columnas a la derecha.")
    st.dataframe(selected[view_fields].head(500), hide_index=True, use_container_width=True, height=430)
    if len(selected) > 500:
        st.caption("La vista muestra los primeros 500 resultados. La descarga contiene la totalidad.")

    with st.expander(f"Ver incidencias y fuentes ({len(result.excepciones):,})", expanded=False):
        if len(result.excepciones):
            st.dataframe(result.excepciones.head(300), hide_index=True, use_container_width=True, height=225)
            if len(result.excepciones) > 300:
                st.caption("Para todas las incidencias, descarga el Excel.")
        else:
            st.caption("No se han identificado incidencias en el procesamiento.")
        st.dataframe(st.session_state["manifest"].drop(columns=["SHA256"], errors="ignore"), hide_index=True, use_container_width=True)

st.caption("Uso local · El Excel conserva Scoring de SOFICOP y añade PEP, fechas, familiares, Cartera, Ahorros y observaciones. Las alertas requieren validación de Cumplimiento.")
