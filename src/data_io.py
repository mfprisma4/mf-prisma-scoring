"""Lectura no destructiva de fuentes en memoria, sin persistencia en disco."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pandas as pd


class UnsupportedFileError(ValueError):
    """Formato no incluido en el alcance del prototipo."""


def list_sheets(content: bytes, filename: str) -> list[str]:
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        return ["CSV"]
    if suffix != ".xlsx":
        raise UnsupportedFileError("Solo se permiten archivos .xlsx y .csv.")
    with pd.ExcelFile(BytesIO(content), engine="openpyxl") as excel:
        return list(excel.sheet_names)


def read_table(content: bytes, filename: str, sheet: str | None = None) -> pd.DataFrame:
    """Lee sin modificar la fuente. Los identificadores se preservan como texto.

    En esta fase no se normalizan estados, fechas ni calificaciones.
    """
    suffix = Path(filename).suffix.lower()
    if suffix == ".xlsx":
        return pd.read_excel(
            BytesIO(content),
            sheet_name=sheet if sheet is not None else 0,
            engine="openpyxl",
            dtype="string",
        )
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "cp1252"):
            try:
                return pd.read_csv(
                    BytesIO(content),
                    sep=None,
                    engine="python",
                    encoding=encoding,
                    dtype="string",
                    on_bad_lines="error",
                )
            except UnicodeDecodeError:
                continue
        raise ValueError("No se pudo identificar la codificación del archivo CSV.")
    raise UnsupportedFileError("Solo se permiten archivos .xlsx y .csv.")


def source_profile(df: pd.DataFrame) -> dict[str, int]:
    """Diagnóstico inicial de calidad, sin correcciones automáticas."""
    return {
        "filas": len(df),
        "columnas": len(df.columns),
        "duplicados_exactos": int(df.duplicated().sum()),
        "celdas_vacias": int(df.isna().sum().sum()),
    }


def missing_values_report(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=["Columna", "Sin dato", "% sin dato"])
    counts = df.isna().sum()
    report = pd.DataFrame(
        {
            "Columna": [str(col) for col in df.columns],
            "Sin dato": counts.to_numpy(),
            "% sin dato": (counts * 100 / len(df)).round(1).to_numpy(),
        }
    )
    return report.sort_values(by=["Sin dato", "Columna"], ascending=[False, True])
