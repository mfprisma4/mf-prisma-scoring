"""Lector XLSX por XML para listas masivas; filtra por documento en streaming.

Los archivos XLSX son ZIP con XML. Evita instanciar cientos de miles de filas
que no corresponden al universo de la cooperativa. Sin red ni escritura local.
"""
from __future__ import annotations

from io import BytesIO
import re
import zipfile
import xml.etree.ElementTree as StdET

import pandas as pd
from openpyxl.utils.datetime import from_excel

try:
    from lxml import etree as ET
except ImportError:  # instalación sin lxml
    ET = StdET

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _shared_strings(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    items: list[str] = []
    with z.open("xl/sharedStrings.xml") as stream:
        for _, item in ET.iterparse(stream, events=("end",), tag=NS + "si") if ET is not StdET else ET.iterparse(stream, events=("end",)):
            if item.tag != NS + "si":
                continue
            items.append("".join(t.text or "" for t in item.iter(NS + "t")))
            item.clear()
            if hasattr(item, "getprevious"):
                while item.getprevious() is not None:
                    del item.getparent()[0]
    return items


def _sheet_location(z: zipfile.ZipFile, sheet_name: str) -> str:
    workbook = StdET.fromstring(z.read("xl/workbook.xml"))
    rels = {e.attrib["Id"]: e.attrib["Target"] for e in StdET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    for sheet in workbook.find(NS + "sheets"):
        if sheet.attrib["name"] == sheet_name:
            target = rels[sheet.attrib[RNS + "id"]]
            if target.startswith("/"):
                return target.lstrip("/")
            return "xl/" + target.lstrip("/")
    raise ValueError(f"No existe la hoja {sheet_name}.")


def _columns(spec: str) -> list[str]:
    columns: list[str] = []
    for segment in spec.split(","):
        parts = segment.split(":")
        if len(parts) == 1:
            columns.append(parts[0]); continue
        if len(parts) != 2:
            raise ValueError("Selección de columnas inválida")
        def to_int(s):
            v=0
            for char in s: v = v*26+ord(char)-64
            return v
        def to_letters(i):
            chars=[]
            while i:
                i, j=divmod(i-1, 26)
                chars.append(chr(j+65))
            return "".join(reversed(chars))
        columns.extend(to_letters(i) for i in range(to_int(parts[0]), to_int(parts[1])+1))
    return columns


def _cell_value(cell, shared: list[str]) -> str:
    value = cell.find(NS + "v")
    if value is not None:
        val = value.text or ""
        if cell.attrib.get("t") == "s":
            try: return shared[int(val)]
            except (ValueError, IndexError): return ""
        return val
    inline = cell.find(NS + "is")
    if inline is not None:
        return "".join(t.text or "" for t in inline.iter(NS + "t"))
    return ""


def read_filtered(content: bytes, spec, match_documents: set[str], *, sheet_name: str) -> pd.DataFrame:
    """Retiene solo registros cuyo documento aparece en Cartera/Ahorros/Scoring."""
    from .consolidation import clean_doc  # diferido para evitar importación circular
    cols = _columns(spec.columns)
    if len(cols) != len(spec.names):
        raise ValueError("Nombres y columnas no coinciden")
    lookup = dict(zip(cols, spec.names))
    doc_letter = next((column for column, name in lookup.items() if name == spec.match_field), None)
    if doc_letter is None:
        raise ValueError("Columna documental sin mapeo")
    date_fields = {"fecha_inicio", "fecha_fin", "fecha_informacion"}
    result_rows = []
    total = 0
    with zipfile.ZipFile(BytesIO(content)) as z:
        shared = _shared_strings(z)
        sheet_path = _sheet_location(z, sheet_name)
        with z.open(sheet_path) as source:
            iterator = ET.iterparse(source, events=("end",), tag=NS + "row") if ET is not StdET else ET.iterparse(source, events=("end",))
            for _, elem in iterator:
                if elem.tag != NS + "row": continue
                row_num = int(elem.attrib.get("r", "0"))
                if row_num < spec.first_data_row:
                    elem.clear()
                    continue
                cells = {}
                for cell in elem.iter(NS + "c"):
                    ref = cell.attrib.get("r", "")
                    col = ref.rstrip("0123456789")
                    if col in lookup:
                        cells[col] = cell
                if not cells:
                    elem.clear()
                    continue
                total += 1
                doc = clean_doc(_cell_value(cells[doc_letter], shared)) if doc_letter in cells else ""
                if doc in match_documents:
                    record={}
                    for col, name in lookup.items():
                        val = _cell_value(cells[col], shared) if col in cells else ""
                        if name in date_fields and re.fullmatch(r"\d{5}(?:\.0+)?", val):
                            try: val = from_excel(int(float(val))).date().isoformat()
                            except (ValueError, OverflowError): pass
                        record[name] = val
                    record["fila_origen"] = row_num
                    result_rows.append(record)
                elem.clear()
                if hasattr(elem, "getprevious"):
                    while elem.getprevious() is not None:
                        del elem.getparent()[0]
    out = pd.DataFrame(result_rows, columns=[*spec.names, "fila_origen"])
    out.attrs["filas_fuente"] = total
    return out
