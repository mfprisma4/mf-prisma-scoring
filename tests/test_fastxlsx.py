from io import BytesIO

from openpyxl import Workbook

from src.fastxlsx import read_filtered
from src.sources import SPECS


def test_filtered_large_format_reads_only_matching_document():
    spec = SPECS["listas"]
    wb = Workbook()
    ws = wb.active
    ws.title = "D.Full  30-09-26"
    headers = ["N° de Documento", "Tipo de lista", "Tipo de documento", "N° de Documento", "Nombre", "Apellido Paterno", "Apellido Materno", "Cargo", "Entidad", "Fecha Inicio", "Fecha Fin"]
    ws.append(headers)
    ws.append(["00000001", "PEP", "DNI", "00000001", "UNO", "A", "B", "DIRECTOR", "ENTIDAD", 45000, 45500])
    ws.append(["00000002", "OFAC", "DNI", "00000002", "DOS", "A", "B", "", "", None, None])
    out = BytesIO()
    wb.save(out)
    filtered = read_filtered(out.getvalue(), spec, {"00000001"}, sheet_name=ws.title)
    assert filtered.attrs["filas_fuente"] == 2
    assert len(filtered) == 1
    assert filtered.iloc[0].documento == "00000001"
    assert filtered.iloc[0].tipo_lista == "PEP"
    assert filtered.iloc[0].fila_origen == 2
    assert filtered.iloc[0].fecha_inicio.startswith("2023")


def test_read_filtered_respects_relation_document_not_pep_document():
    spec = SPECS["relacionados"]
    wb = Workbook()
    ws = wb.active
    ws.title = "PEP RELACIONADOS"
    ws.append(["DNIREL", "TIPO DE DOCUMENTO_PEP", "DNI_ PEP", "NOMBRE_PEP", "(*) TIPO DE DOCUMENTO", "DNIREL", "APELLIDO PATERNO PEP_RELACION", "APELLIDO MATERNO PEP_RELACION", "NOMBRES", "RELACION", "Fecha Información", "DNI_ PEP"])
    ws.append(["11111111", "DNI", "99999999", "PEP REFERENTE", "DNI", "11111111", "A", "B", "SOCIO", "HIJO(A)", None, "99999999"])
    b=BytesIO();wb.save(b)
    x=read_filtered(b.getvalue(), spec, {"11111111"}, sheet_name=ws.title)
    assert len(x) == 1
    assert x.iloc[0].documento_rel == "11111111"
    assert x.iloc[0].documento_pep == "99999999"
