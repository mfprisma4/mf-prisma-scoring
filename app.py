"""MF PRISMA | Scoring y Cumplimiento — flujo único, uso local.

Cargar las cinco fuentes -> procesar -> consultar -> exportar.
Las coincidencias son indicios sujetos a validación de Cumplimiento.
"""
from __future__ import annotations

from hashlib import sha256
from datetime import datetime, timedelta, timezone
from pathlib import Path
import unicodedata

import pandas as pd
import streamlit as st

from src.consolidation import consolidate, clean_doc
from src.reporting import build_scoring_report
from src.scoring_original import make_scoring_original
from src.sources import (
    SPECS, SourceMatch, SourceSchemaError, detect_sources, duplicate_source_errors,
    read_source, source_manifest,
)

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


@st.cache_data(show_spinner=False, max_entries=32)
def identify_source(content: bytes, filename: str) -> tuple[SourceMatch, ...]:
    return detect_sources(content, filename)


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
    help="Las bases se reconocen por sus encabezados y posiciones de columnas. Si hay varias opciones compatibles, selecciona la fuente y la hoja.",
)
files: dict[str, tuple[str, bytes, str]] = {}
assignments: list[tuple[str, str, SourceMatch | None]] = []
for index, item in enumerate(uploaded):
    content = item.getvalue()
    digest = sha256(content).hexdigest()
    match = None
    try:
        candidates = identify_source(content, item.name)
    except SourceSchemaError as exc:
        st.error(str(exc))
    else:
        if len(candidates) == 1:
            match = candidates[0]
            st.caption(f"{item.name} · {SPECS[match.role].title} · {match.sheet}")
        else:
            match = st.selectbox(
                f"Fuente y hoja para {item.name}", candidates, index=None,
                format_func=lambda option: f"{SPECS[option.role].title} · {option.sheet}",
                placeholder="Selecciona una opción compatible",
                key=f"source_{index}_{digest}",
            )
        if match is not None:
            files.setdefault(match.role, (item.name, content, match.sheet))
    assignments.append((item.name, digest, match))

loaded = len(files)
st.caption(f"**{loaded} de 5 bases reconocidas** · " + "  ·  ".join(
    f"{'✓' if r in files else '○'} {SPECS[r].title}" for r in ROLES
))
duplicate_errors = duplicate_source_errors(assignments)
for error in duplicate_errors:
    st.error(error)
if len(uploaded) > len(ROLES):
    st.error("Carga exactamente cinco archivos, uno por categoría.")

ready = loaded == len(uploaded) == len(ROLES) and not duplicate_errors
clicked = st.button("Procesar bases", type="primary", disabled=not ready)
current_signature = tuple(sorted(
    (match.role, match.sheet, filename, digest) for filename, digest, match in assignments if match is not None
))

if clicked:
    try:
        with st.spinner("Relacionando socios y verificando coincidencias..."):
            raw = {}
            for role in ("cartera", "ahorros", "scoring"):
                filename, content, sheet_name = files[role]
                raw[role] = read_source(content, role, filename, sheet_name=sheet_name)
            match_docs = set().union(*(set(f.documento.map(clean_doc)) for f in raw.values()))
            match_docs.discard("")
            for role in ("listas", "relacionados"):
                filename, content, sheet_name = files[role]
                raw[role] = read_source(content, role, filename, match_documents=match_docs, sheet_name=sheet_name)
            result = consolidate(raw)
        with st.spinner("Preparando Excel..."):
            filename, original, sheet_name = files["scoring"]
            report = make_scoring_original(original, result, periodo=scoring_month(filename), sheet_name=sheet_name)
        st.session_state.update({
            "result": result, "manifest": source_manifest(files), "table": build_scoring_report(result),
            "signature": current_signature, "report": report,
        })
        st.success("Consolidación finalizada. Ya puedes consultar y descargar el resultado.")
    except (SourceSchemaError, ValueError) as exc:
        st.error(str(exc))
    except Exception as exc:
        st.error(f"No se pudo procesar el archivo ({type(exc).__name__}). Revisa las estructuras de las fuentes.")

result = st.session_state.get("result")
if result is not None and (not ready or st.session_state.get("signature") != current_signature):
    result = None
    st.info("Has cambiado los archivos; vuelve a pulsar **Procesar bases** para actualizar los resultados.")

if result is None:
    if not ready:
        st.caption("Carga un Excel por categoría y resuelve las asignaciones pendientes para habilitar **Procesar bases**.")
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
        st.download_button(
            "Descargar Scoring enriquecido", st.session_state["report"],
            file_name=f"MF_PRISMA_Scoring_Enriquecido_{datetime.now(timezone(timedelta(hours=-5))):%Y-%m-%d_%H-%M-%S}.xlsx",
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
