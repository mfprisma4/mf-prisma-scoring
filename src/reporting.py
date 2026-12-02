"""Reporte compacto de Scoring con agregaciones usadas por Cumplimiento.

Solo refleja evidencias de fuentes. No acredita socio activo formal, vigencia
PEP ni determina que SOFICOP deba alterarse automáticamente.
"""
from __future__ import annotations

from io import BytesIO
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .consolidation import Result

_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_FORMULA = re.compile(r"^[\s]*[=+@\-\t\r]")


def _excel_value(v):
    if v is None or v is pd.NA:
        return None
    try:
        if pd.isna(v):
            return None
    except (ValueError, TypeError):
        pass
    if isinstance(v, str):
        safe = _ILLEGAL.sub(" ", v)[:32767]
        return "'" + safe if _FORMULA.match(safe) else safe
    if hasattr(v, "item"):
        try:
            return v.item()
        except (AttributeError, ValueError):
            pass
    return v


def _excel_safe(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for column in out.select_dtypes(include=["object", "string"]).columns:
        out[column] = out[column].map(_excel_value)
    return out


def _clean_join(series: pd.Series, limit: int = 4) -> str:
    values = sorted({str(v).strip() for v in series if pd.notna(v) and str(v).strip() and str(v).strip() not in {"#N/D", "#N/A"}})
    return " | ".join(values[:limit]) + (" | ..." if len(values) > limit else "")


def _date_join(series: pd.Series) -> str:
    # 01/01/1900 (fecha vacía exportada por Excel) no es una fecha verificada.
    value = series.astype("string").str.strip()
    value = value[~value.fillna("").str.contains(r"^(?:0?1[/\-]0?1[/\-]1900|1900[/\-]0?1[/\-]0?1|NOAPLICA|N/A|#N/D)$", case=False, regex=True)]
    return _clean_join(value)


def build_scoring_report(result: Result) -> pd.DataFrame:
    """Una fila por socio, columnas operativas de la captura y estado de revisión."""
    base = result.socios.copy()
    fields = [
        ("tipo_documento", "Tipo documento"),
        ("documento", "Documento"),
        ("nombre", "Socio"),
        ("agencia", "Agencia"),
        ("nivel_cliente", "Calificación subtotal cliente"),
        ("nivel_global", "Calificación global"),
        ("vinculacion", "Vinculación en fuentes"),
        ("cartera_fecha_reciente", "Cartera: desembolso más reciente"),
        ("ahorros_fecha_reciente", "Ahorros: último movimiento más reciente"),
        ("pep_directo_indicio", "Indicio PEP directo"),
        ("pep_relacionado_indicio", "Indicio relacionado PEP"),
        ("otras_listas_indicio", "Otras listas"),
        ("revision_actualizacion", "Revisión requerida"),
        ("condicion_socio_oficial", "Condición formal del socio"),
    ]
    out = base[[c for c, _ in fields]].rename(columns=dict(fields))
    det = result.coincidencias
    if not det.empty:
        groups = det.groupby("clave", sort=False)
        summary = groups.agg(
            tipo_lista=("tipo_lista", _clean_join),
            fecha_inicio=("fecha_inicio", _date_join),
            fecha_fin=("fecha_fin", _date_join),
            relacion=("relacion", _clean_join),
            pep_familiar=("pep_referente", _clean_join),
            registros_coincidentes=("clave", "size"),
        ).reset_index()
    else:
        summary = pd.DataFrame(columns=["clave", "tipo_lista", "fecha_inicio", "fecha_fin", "relacion", "pep_familiar", "registros_coincidentes"])
    out.insert(0, "clave_auxiliar", base.clave.values)
    out = out.merge(summary, left_on="clave_auxiliar", right_on="clave", how="left", validate="one_to_one")
    out = out.drop(columns=["clave_auxiliar", "clave"])
    out = out.rename(columns={
        "tipo_lista": "PEP / tipo de lista",
        "fecha_inicio": "PEP: fecha inicio",
        "fecha_fin": "PEP: fecha fin",
        "relacion": "Familiaridad / relación",
        "pep_familiar": "PEP familiar (documento)",
        "registros_coincidentes": "Número de coincidencias",
    })
    order = ["Tipo documento", "Documento", "Socio", "Agencia", "Calificación subtotal cliente",
             "Calificación global", "PEP / tipo de lista", "PEP: fecha inicio", "PEP: fecha fin",
             "Familiaridad / relación", "PEP familiar (documento)",
             "Cartera: desembolso más reciente", "Ahorros: último movimiento más reciente",
             "Vinculación en fuentes", "Indicio PEP directo", "Indicio relacionado PEP",
             "Otras listas", "Revisión requerida", "Condición formal del socio", "Número de coincidencias"]
    return out[order].fillna("")


def _add_sheet(book: Workbook, name: str, frame: pd.DataFrame):
    sheet = book.create_sheet(name)
    sheet.freeze_panes = "C2" if name == "Scoring consolidado" else "A2"
    for idx, field in enumerate(frame.columns, start=1):
        sheet.column_dimensions[get_column_letter(idx)].width = min(36, max(16, len(str(field)) + 2))
    header = []
    for label in frame.columns:
        cell = WriteOnlyCell(sheet, value=str(label))
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = PatternFill(fill_type="solid", fgColor="176FA9")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        header.append(cell)
    sheet.append(header)
    for row in frame.itertuples(index=False, name=None):
        sheet.append([_excel_value(v) for v in row])
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(frame.columns))}{len(frame)+1}"


def make_report(result: Result, manifest: pd.DataFrame) -> bytes:
    book = Workbook(write_only=True)
    full = build_scoring_report(result)
    has_scoring = result.socios.en_scoring.values
    unscored_alert = (~has_scoring) & (
        result.socios.pep_directo_indicio.values |
        result.socios.pep_relacionado_indicio.values |
        result.socios.otras_listas_indicio.values
    )
    for name, df in [
        ("Scoring consolidado", full.loc[has_scoring]),
        ("Alertas sin Scoring", full.loc[unscored_alert]),
        ("Coincidencias", result.coincidencias),
        ("Incidencias", result.excepciones),
        ("Fuentes", manifest),
    ]:
        _add_sheet(book, name, df)
    output = BytesIO()
    book.save(output)
    return output.getvalue()
