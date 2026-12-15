from hashlib import sha256
from io import BytesIO
from pathlib import Path

import pytest
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import PatternFill
from streamlit.testing.v1 import AppTest

from src.consolidation import consolidate
from src.sources import SourceMatch, SourceSchemaError, detect_sources, read_source, source_manifest


DOC = "00123456"
PEP_DOC = "00987654"
APP = Path(__file__).resolve().parents[1] / "app.py"

HEADERS = {
    "cartera": {
        "A1": "Inicio del reporte", "B1": "Cuenta socio", "C1": "Tipo de documento", "D1": "N° Documento",
        "E1": "Socio", "H1": "Agencia", "J1": "Crédito", "M1": "Fecha de desembolso", "AL1": "Saldo",
        "AU1": "Situación contable", "BG1": "Periodo", "DD1": "Fin del reporte original",
    },
    "ahorros": {
        "B10": "COD. SOCIO", "C10": "ID CUENTA", "D10": "NRO. CUENTA", "E10": "AGENCIA", "G10": "PRODUCTO",
        "X10": "SALDO", "AE10": "FECHA ÚLTIMO MOV.", "AF10": "INACTIVA", "AG10": "CARACTERÍSTICA",
        "AN10": "SOCIO", "AO10": "NRO. DOCUMENTO", "BA10": "FECHA PROCESO",
    },
    "scoring": {"B14": "CÓDIGO", "H14": "DOCUMENTO IDENTIDAD", "U14": "Nivel de Calificación Global"},
    "listas": {"B1": "Tipo de lista", "C1": "Tipo de documento", "D1": "N.º de Documento", "J1": "Fecha Inicio", "K1": "Fecha Fin"},
    "relacionados": {"C1": "DNI_ PEP", "F1": "DNIREL", "J1": "RELACIÓN", "K1": "Fecha Información"},
}
RECORDS = {
    "cartera": {
        "B2": "A1", "C2": "DNI", "D2": DOC, "E2": "SOCIO SINTÉTICO", "H2": "AG1", "J2": "CR1",
        "M2": "15/02/2027", "AL2": "100", "AU2": "VIGENTE", "BG2": "02/2027",
    },
    "ahorros": {
        "B11": "A1", "C11": "ID1", "D11": "AH1", "E11": "AG1", "G11": "AHORRO", "X11": "40",
        "AE11": "18/02/2027", "AF11": "NO", "AG11": "ACTIVA", "AN11": "SOCIO SINTÉTICO", "AO11": DOC,
        "BA11": "28/02/2027",
    },
    "scoring": {"B21": "A1", "F21": "SOCIO", "H21": DOC, "J21": "BAJO", "U21": "MEDIO"},
    "listas": {"B2": "PEP", "C2": "DNI", "D2": DOC, "J2": "01/02/2027", "K2": "31/12/2027", "D3": "00000099"},
    "relacionados": {"C2": PEP_DOC, "D2": "REFERENTE", "E2": "DNI", "F2": DOC, "J2": "HIJO(A)", "K2": "01/02/2027", "C3": DOC, "F3": "00000099"},
}
RENAMED = {"cartera": "Febrero", "ahorros": "Cuentas al cierre", "scoring": "SOFICOP 2027", "listas": "Controles", "relacionados": "Vínculos"}


def fill_sheet(sheet, role):
    for address, value in (HEADERS[role] | RECORDS[role]).items():
        sheet[address] = value
    if role == "scoring":
        sheet.merge_cells("U14:U15")
        sheet["U21"].fill = PatternFill("solid", fgColor="25AA45")


def workbook_for(role, sheet_name):
    workbook = Workbook()
    workbook.active.title = sheet_name
    fill_sheet(workbook.active, role)
    return workbook


def excel_bytes(workbook):
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


@pytest.mark.parametrize("role, sheet_name", RENAMED.items())
def test_recognizes_and_reads_arbitrary_filenames_and_sheets(role, sheet_name):
    workbook = workbook_for(role, sheet_name)
    workbook.create_sheet("Hoja1", 0)["A1"] = "Auxiliar"
    content = excel_bytes(workbook)

    assert detect_sources(content, "entrega_845.xlsx") == (SourceMatch(role, sheet_name),)
    data = read_source(content, role, "entrega_845.xlsx", match_documents={DOC})

    doc_field = "documento_rel" if role == "relacionados" else "documento"
    assert data[doc_field].tolist() == [DOC]
    assert data.fuente.tolist() == [role]
    assert data.fila_origen.tolist() == [{"scoring": 21, "ahorros": 11}.get(role, 2)]
    assert data.attrs["filas_fuente"] == (2 if role in {"listas", "relacionados"} else 1)


@pytest.mark.parametrize("sheet_name, cutoff", [
    ("D.Full  30-09-26", "30/09/2026"),
    ("D.Full 28-02-2027", "28/02/2027"),
    ("Base vigente", ""),
])
def test_list_cutoff_is_referential_and_filename_does_not_override_structure(sheet_name, cutoff):
    content = excel_bytes(workbook_for("listas", sheet_name))
    filename = "Cartera_Diciembre_2030.xlsx"
    assert detect_sources(content, filename) == (SourceMatch("listas", sheet_name),)
    frame = read_source(content, "listas", filename, {DOC}, sheet_name=sheet_name)
    assert frame.documento.tolist() == [DOC]
    manifest = source_manifest({"listas": (filename, content, sheet_name)})
    assert manifest.loc[0, "Hoja"] == sheet_name
    assert manifest.loc[0, "Corte referencial"] == cutoff
    assert manifest.loc[0, "SHA256"] == sha256(content).hexdigest()


def test_same_category_on_two_sheets_requires_explicit_sheet():
    workbook = workbook_for("ahorros", "Hoja1")
    alternative = workbook.copy_worksheet(workbook.active)
    alternative.title = "Segundo cierre"
    alternative["AO11"] = "00000088"
    content = excel_bytes(workbook)

    assert detect_sources(content, "Ahorros.xlsx") == (
        SourceMatch("ahorros", "Hoja1"), SourceMatch("ahorros", "Segundo cierre"),
    )
    with pytest.raises(SourceSchemaError, match="varias hojas compatibles"):
        read_source(content, "ahorros", "Ahorros.xlsx")
    data = read_source(content, "ahorros", "Ahorros.xlsx", sheet_name="Segundo cierre")
    assert data.documento.tolist() == ["00000088"]


@pytest.mark.parametrize("month, enriched", [("octubre", False), ("octubre", True), ("noviembre", False)])
def test_accepts_original_and_enriched_operational_workbooks(month, enriched):
    month_number = "10" if month == "octubre" else "11"
    unlisted_doc = "00000077"
    workbooks = {role: workbook_for(role, "Hoja1") for role in ("cartera", "ahorros")}
    cartera = workbooks["cartera"].active
    ahorros = workbooks["ahorros"].active
    for address, value in {
        "M2": f"28/{month_number}/2026", "BG2": f"{month_number}/2026",
        "D3": DOC, "C3": "DNI", "J3": "CR2", "M3": f"02/{month_number}/2026",
        "D4": unlisted_doc, "C4": "DNI", "J4": "CR3",
    }.items():
        cartera[address] = value
    for address, value in {
        "AE11": f"25/{month_number}/2026", "BA11": f"30/{month_number}/2026",
        "AO12": DOC, "D12": "AH2", "AE12": f"05/{month_number}/2026",
        "AO13": unlisted_doc, "D13": "AH3",
    }.items():
        ahorros[address] = value
    if enriched:
        for address, value in {
            "DE1": "Tipo de lista", "DF1": "Inicio", "DG1": "Fin", "DH1": "Vínculo", "DI1": "PEP",
            "DE4": "PEP", "DI4": "PEP",
        }.items():
            cartera[address] = value
        for address, value in {
            "BB10": "Tipo de lista", "BC10": "Inicio", "BD10": "Fin", "BE10": "Vínculo", "BF10": "PEP",
            "BG10": "Observaciones", "BB13": "PEP", "BF13": "PEP",
        }.items():
            ahorros[address] = value

    raw = {}
    for role, workbook in workbooks.items():
        filename = f"{role}_{month}_2026.xlsx"
        content = excel_bytes(workbook)
        assert detect_sources(content, filename) == (SourceMatch(role, "Hoja1"),)
        raw[role] = read_source(content, role, filename)
        assert raw[role].documento.tolist() == [DOC, DOC, unlisted_doc]
    assert raw["cartera"].columns.tolist() == [
        "codigo_socio", "tipo_documento", "documento", "nombre", "agencia", "credito_id", "fecha_desembolso",
        "saldo_credito", "situacion_contable", "periodo", "fila_origen", "fuente",
    ]
    assert raw["ahorros"].columns.tolist() == [
        "codigo_socio", "cuenta_id", "cuenta_numero", "agencia", "producto", "saldo_ahorros", "fecha_ultimo_mov",
        "es_inactiva", "caracteristica", "nombre", "documento", "fecha_proceso", "fila_origen", "fuente",
    ]
    assert raw["cartera"].loc[0, "periodo"] == f"{month_number}/2026"
    assert raw["ahorros"].loc[0, "fecha_proceso"] == f"30/{month_number}/2026"
    raw["scoring"] = read_source(excel_bytes(workbook_for("scoring", "Resumen")), "scoring", "scoring.xlsx")
    for role in ("listas", "relacionados"):
        content = excel_bytes(workbook_for(role, RENAMED[role]))
        raw[role] = read_source(content, role, f"{role}.xlsx", match_documents={DOC, unlisted_doc})

    result = consolidate(raw)
    socios = result.socios.set_index("documento")
    assert socios.loc[DOC, "cartera_fecha_reciente"] == f"28/{month_number}/2026"
    assert socios.loc[DOC, "ahorros_fecha_reciente"] == f"25/{month_number}/2026"
    assert socios.loc[DOC, "pep_lista_directa"] and socios.loc[DOC, "pep_relacionado_indicio"]
    assert not socios.loc[unlisted_doc, "pep_directo_indicio"]
    assert not socios.loc[unlisted_doc, "pep_relacionado_indicio"]
    assert not socios.pep_marca_operativa.any()
    assert socios.marcas_cartera.eq("").all() and socios.marcas_ahorros.eq("").all()
    assert set(result.coincidencias.categoria) == {"PEP_DIRECTO", "PEP_RELACIONADO"}


@pytest.mark.parametrize("label", ["N° Documento", "Nº Documento", "Nro. Documento"])
def test_cartera_recognizes_document_number_header_in_d1(label):
    workbook = workbook_for("cartera", "Hoja1")
    workbook.active["D1"] = label
    content = excel_bytes(workbook)

    assert detect_sources(content, "cartera.xlsx") == (SourceMatch("cartera", "Hoja1"),)
    assert read_source(content, "cartera", "cartera.xlsx").documento.tolist() == [DOC]


@pytest.mark.parametrize("role, address, field", [
    ("cartera", "C1", "tipo_documento"),
    ("cartera", "AL1", "saldo_credito"),
    ("cartera", "BG1", "periodo"),
    ("ahorros", "D10", "cuenta_numero"),
    ("ahorros", "X10", "saldo_ahorros"),
    ("ahorros", "BA10", "fecha_proceso"),
])
def test_identifies_required_operational_field_missing_from_header(role, address, field):
    workbook = workbook_for(role, "Hoja1")
    workbook.active[address].value = None
    content = excel_bytes(workbook)
    message = rf"{field} \({address}\)"

    with pytest.raises(SourceSchemaError, match=message):
        detect_sources(content, "reporte.xlsx")
    with pytest.raises(SourceSchemaError, match=message):
        read_source(content, role, "reporte.xlsx", sheet_name="Hoja1")


@pytest.mark.parametrize("role, incorrect_cell, value", [
    ("cartera", "D1", "Documento de referencia"),
    ("cartera", "D1", "Tipo de Documento"),
    ("ahorros", "AE10", "Fecha de apertura"),
    ("scoring", "U14", "Nivel de Calificación del Cliente"),
    ("listas", "J1", "Fecha Fin"),
    ("relacionados", "F1", "DNI_PEP"),
])
def test_rejects_incompatible_headers_even_with_expected_filename_and_sheet(role, incorrect_cell, value):
    workbook = workbook_for(role, "Hoja1")
    workbook.active[incorrect_cell] = value
    content = excel_bytes(workbook)

    with pytest.raises(SourceSchemaError, match=incorrect_cell):
        detect_sources(content, f"{role}.xlsx")
    with pytest.raises(SourceSchemaError, match=incorrect_cell):
        read_source(content, role, f"{role}.xlsx", sheet_name="Hoja1")


def test_rejects_corrupt_and_previously_enriched_scoring_workbooks():
    workbook = workbook_for("scoring", "Hoja1")
    workbook.active["V14"] = "PEP"
    with pytest.raises(SourceSchemaError, match="original sin agregaciones"):
        detect_sources(excel_bytes(workbook), "scoring.xlsx")

    with pytest.raises(SourceSchemaError, match="no se pudo abrir"):
        detect_sources(b"malformado", "base.xlsx")


def upload_app(monkeypatch, contents):
    uploads = []
    for filename, content in contents:
        file = BytesIO(content)
        file.name = filename
        uploads.append(file)
    monkeypatch.setattr(st, "file_uploader", lambda *args, **kwargs: uploads)
    return AppTest.from_file(str(APP), default_timeout=20).run()


def base_uploads():
    return [(f"lote_{index}.xlsx", excel_bytes(workbook_for(role, sheet_name)))
            for index, (role, sheet_name) in enumerate(RENAMED.items())]


def test_app_requires_manual_assignment_and_exports_the_selected_original(monkeypatch):
    uploads = base_uploads()
    scoring = workbook_for("scoring", RENAMED["scoring"])
    scoring.active.add_image(Image(APP.parent / "assets" / "logo_empresa.png"), "B2")
    scoring.active["T21"] = "=1+1"
    fill_sheet(scoring.create_sheet("Cuentas auxiliares"), "ahorros")
    content = excel_bytes(scoring)
    uploads[2] = ("Ahorros_Febrero.xlsx", content)
    app = upload_app(monkeypatch, uploads)

    assert not app.exception
    assert app.button[0].proto.disabled
    select = app.selectbox[0]
    assert select.value is None
    assert select.options == ["Scoring masivo · SOFICOP 2027", "Ahorros · Cuentas auxiliares"]

    select.select_index(1).run()
    assert app.button[0].proto.disabled
    assert any("un solo archivo por categoría" in error.value for error in app.error)

    app.selectbox[0].select_index(0).run()
    assert not app.button[0].proto.disabled
    app.button[0].click().run()
    assert not app.exception and not app.error
    result = app.session_state["result"].socios.set_index("documento").loc[DOC]
    assert result.pep_directo_indicio and result.pep_relacionado_indicio
    assert result.cartera_fecha_reciente == "15/02/2027"
    assert result.ahorros_fecha_reciente == "18/02/2027"

    original = load_workbook(BytesIO(content))
    enriched = load_workbook(BytesIO(app.session_state["report"]))
    assert enriched.sheetnames == original.sheetnames
    assert original["SOFICOP 2027"]["V14"].value is None
    assert enriched["Cuentas auxiliares"]["V14"].value is None
    sheet = enriched["SOFICOP 2027"]
    assert len(sheet._images) == 1
    assert sheet["T21"].value == "=1+1"
    assert sheet["U21"].value == "MEDIO"
    assert sheet["U21"].fill.fgColor.rgb == original["SOFICOP 2027"]["U21"].fill.fgColor.rgb
    assert "U14:U15" in sheet.merged_cells and "V14:V15" in sheet.merged_cells
    assert sheet["V21"].value == "PEP" and sheet["Z21"].value == PEP_DOC
    assert sheet["AA14"].value == "Cartera Febrero"
    assert sheet["V14"].fill.fgColor.rgb.endswith("FFFF4D")
    assert sheet["V21"].fill.fgColor.rgb.endswith("63ADE0")
    assert sheet["AC21"].border.bottom.style == "thin"


@pytest.mark.parametrize("case, error", [
    ("same_bytes", "contenido idéntico"),
    ("same_category", "un solo archivo por categoría"),
    ("invalid", "ninguna hoja tiene una estructura compatible"),
])
def test_app_blocks_duplicate_or_incompatible_uploads(monkeypatch, case, error):
    uploads = base_uploads()
    if case == "same_bytes":
        uploads.append(("otro_nombre.xlsx", uploads[0][1]))
    elif case == "same_category":
        uploads.append(("distinto_archivo.xlsx", excel_bytes(workbook_for("cartera", "Otro cierre"))))
    else:
        uploads[-1] = ("PEP_RELACIONADOS.xlsx", excel_bytes(Workbook()))
    app = upload_app(monkeypatch, uploads)

    assert not app.exception
    assert app.button[0].proto.disabled
    assert any(error in message.value for message in app.error)


def test_app_enables_processing_for_five_unambiguous_arbitrary_names(monkeypatch):
    app = upload_app(monkeypatch, base_uploads())
    assert not app.exception and not app.error
    assert len(app.selectbox) == 0
    assert not app.button[0].proto.disabled


def test_app_blocks_reuse_of_a_workbook_even_across_distinct_categories(monkeypatch):
    uploads = base_uploads()
    workbook = workbook_for("cartera", RENAMED["cartera"])
    fill_sheet(workbook.create_sheet(RENAMED["ahorros"]), "ahorros")
    content = excel_bytes(workbook)
    uploads[:2] = [("primero.xlsx", content), ("segundo.xlsx", content)]
    app = upload_app(monkeypatch, uploads)

    app.selectbox[0].select_index(0)
    app.selectbox[1].select_index(1).run()
    assert not app.exception
    assert app.button[0].proto.disabled
    assert any("contenido idéntico" in error.value for error in app.error)
    assert not any("un solo archivo por categoría" in error.value for error in app.error)
