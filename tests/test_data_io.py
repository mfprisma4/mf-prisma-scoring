from io import BytesIO

import pandas as pd
import pytest

from src.data_io import (
    UnsupportedFileError,
    list_sheets,
    missing_values_report,
    read_table,
    source_profile,
)


def test_csv_preserves_identifier_with_leading_zeroes():
    content = b"id_socio;estado\n00027;ACTIVO\n00028;INACTIVO\n"
    df = read_table(content, "socios.csv")
    assert df.loc[0, "id_socio"] == "00027"
    assert source_profile(df)["filas"] == 2


def test_excel_selects_sheet():
    f = BytesIO()
    with pd.ExcelWriter(f, engine="openpyxl") as writer:
        pd.DataFrame({"socio": ["A1"]}).to_excel(writer, sheet_name="Primera", index=False)
        pd.DataFrame({"riesgo": ["MUY ALTO"]}).to_excel(writer, sheet_name="Segunda", index=False)
    content = f.getvalue()
    assert list_sheets(content, "fuente.xlsx") == ["Primera", "Segunda"]
    assert read_table(content, "fuente.xlsx", "Segunda").loc[0, "riesgo"] == "MUY ALTO"


def test_quality_does_not_delete_duplicates():
    df = pd.DataFrame({"id": ["01", "01", None], "nivel": ["A", "A", None]})
    profile = source_profile(df)
    assert profile["filas"] == 3
    assert profile["duplicados_exactos"] == 1
    assert profile["celdas_vacias"] == 2
    assert missing_values_report(df).iloc[0]["Sin dato"] == 1


def test_rejects_unknown_extension():
    with pytest.raises(UnsupportedFileError):
        read_table(b"not data", "archivo.exe")
