"""Identificación y lectura de las cinco plantillas Excel por su estructura."""
from __future__ import annotations

from collections import Counter
from collections.abc import Collection
from dataclasses import dataclass
from datetime import datetime
from hashlib import sha256
from io import BytesIO
import re
import unicodedata

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries


@dataclass(frozen=True)
class SourceSpec:
    title: str
    sheet_hint: str
    first_data_row: int
    columns: str
    names: tuple[str, ...]
    header_checks: tuple[tuple[str, str], ...]
    match_field: str | None = None

    @property
    def column_positions(self) -> tuple[int, ...]:
        positions = []
        for segment in self.columns.split(","):
            first, _, last, _ = range_boundaries(segment)
            positions.extend(range(first, last + 1))
        return tuple(positions)


@dataclass(frozen=True)
class SourceMatch:
    role: str
    sheet: str


SPECS: dict[str, SourceSpec] = {
    "cartera": SourceSpec(
        "Cartera detallada", "Hoja1", 2,
        "B:D,E,H,J,M,AL,AU,BG",
        ("codigo_socio", "tipo_documento", "documento", "nombre", "agencia", "credito_id", "fecha_desembolso", "saldo_credito", "situacion_contable", "periodo"),
        (("B1", "Cuenta socio"), ("D1", "N° Documento"), ("M1", "Fecha de desembolso"), ("AU1", "Situacion contable")),
    ),
    "ahorros": SourceSpec(
        "Ahorros", "Hoja1", 11,
        "B:D,E,G,X,AE:AG,AN:AO,BA",
        ("codigo_socio", "cuenta_id", "cuenta_numero", "agencia", "producto", "saldo_ahorros", "fecha_ultimo_mov", "es_inactiva", "caracteristica", "nombre", "documento", "fecha_proceso"),
        (("B10", "COD. SOCIO"), ("AE10", "FECHA ULTIMO MOV."), ("AO10", "NRO. DOCUMENTO")),
    ),
    "scoring": SourceSpec(
        "Scoring masivo", "Hoja1", 21,
        "B:C,E:F,H,J,U",
        ("codigo_scoring", "agencia", "fecha_scoring", "nombre", "documento", "nivel_cliente", "nivel_global"),
        (("B14", "CÓDIGO"), ("H14", "DOCUMENTO IDENTIDAD"), ("U14", "Nivel de Calificacion Global")),
    ),
    "listas": SourceSpec(
        "Listas de control", "D.Full", 2,
        "B:D,E:I,J:K",
        ("tipo_lista", "tipo_documento", "documento", "nombre", "apellido_paterno", "apellido_materno", "cargo", "entidad", "fecha_inicio", "fecha_fin"),
        (("B1", "Tipo de lista"), ("C1", "Tipo de documento"), ("D1", "N° de Documento"),
         ("J1", "Fecha Inicio"), ("K1", "Fecha Fin")),
        match_field="documento",
    ),
    "relacionados": SourceSpec(
        "Relacionados PEP", "PEP RELACIONADOS", 2,
        "C:E,F,J:K",
        ("documento_pep", "nombre_pep", "tipo_documento_rel", "documento_rel", "relacion", "fecha_informacion"),
        (("C1", "DNI_ PEP"), ("F1", "DNIREL"), ("J1", "RELACION"), ("K1", "Fecha Información")),
        match_field="documento_rel",
    ),
}


SCORING_DETAILED_SPEC = SourceSpec(
    "Scoring masivo (detallado)", "Hoja1", 21,
    "B:C,E,G,U,AR",
    ("codigo_scoring", "agencia", "nombre", "documento", "nivel_cliente", "nivel_global"),
    (("B14", "CÓDIGO"), ("G14", "DOCUMENTO IDENTIDAD"),
     ("AR14", "Nivel de Calificacion Global")),
)

class SourceSchemaError(ValueError):
    pass


def _header_key(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "").casefold().replace("º", "°"))
    without_accents = "".join(char for char in text if not unicodedata.combining(char))
    return " ".join(re.findall(r"[^\W_]+", without_accents))


HEADER_ALIASES = {
    "n documento": {"nro documento"},
    "n de documento": {"nro de documento", "numero de documento"},
    "fecha inicio": {"fecha de inicio"},
    "fecha fin": {"fecha de fin"},
    "fecha informacion": {"fecha de informacion"},
}


def scoring_layout(sheet) -> tuple[str, int, int]:
    """Formato, columna del documento y primera columna adicional.

    Valida el encabezado de Scoring. Nunca determina el formato por nombre.
    """
    header = lambda addr: _header_key(sheet[addr].value)
    code = _header_key("CÓDIGO")
    doc = _header_key("DOCUMENTO IDENTIDAD")
    global_label = _header_key("Nivel de Calificacion Global")
    if header("B14") == code and header("G14") == doc and header("AR14") == global_label:
        return ("detallado", 7, 45)  # G, AS
    if header("B14") == code and header("H14") == doc and header("U14") == global_label:
        return ("resumen", 8, 22)  # H, V
    raise SourceSchemaError("Scoring: encabezados incompatibles con Resumen o Detallado.")


def _scoring_spec_from_headers(rows) -> SourceSpec:
    """Selecciona las columnas correctas para el formato, desde las cabeceras."""
    if len(rows) >= 14 and len(rows[13]) >= 44:
        row = rows[13]
        if (_header_key(row[1]) == _header_key("CÓDIGO")
                and _header_key(row[6]) == _header_key("DOCUMENTO IDENTIDAD")
                and _header_key(row[43]) == _header_key("Nivel de Calificacion Global")):
            return SCORING_DETAILED_SPEC
    return SPECS["scoring"]


def _missing_operational_headers(rows, spec: SourceSpec) -> list[str]:
    header_row = spec.first_data_row - 1
    headers = rows[header_row - 1] if header_row <= len(rows) else ()
    checked_addresses = {address for address, _ in spec.header_checks}
    missing = []
    for column, field in zip(spec.column_positions, spec.names, strict=True):
        address = f"{get_column_letter(column)}{header_row}"
        if address not in checked_addresses and (column > len(headers) or not _header_key(headers[column - 1])):
            missing.append(f"{field} ({address})")
    return missing


def _sheet_candidates(
    workbook, roles: Collection[str], sheet_name: str | None = None,
) -> tuple[tuple[SourceMatch, ...], str]:
    matches: list[SourceMatch] = []
    closest = None
    inspection_width = max(52, *(max(SPECS[role].column_positions) for role in roles))
    for sheet in workbook.worksheets:
        if sheet_name is not None and sheet.title != sheet_name:
            continue
        # Solo se inspeccionan filas de encabezado, incluso para listas masivas.
        width = inspection_width if workbook.read_only else min(sheet.max_column, inspection_width)
        height = 15 if workbook.read_only else min(sheet.max_row, 15)
        rows = tuple(sheet.iter_rows(min_row=1, max_row=height, max_col=width, values_only=True))
        for role in roles:
            spec = _scoring_spec_from_headers(rows) if role == "scoring" else SPECS[role]
            missing = []
            for address, label in spec.header_checks:
                row, column = coordinate_to_tuple(address)
                actual = _header_key(rows[row - 1][column - 1]) if row <= len(rows) and column <= width else ""
                expected = _header_key(label)
                if actual != expected and actual not in HEADER_ALIASES.get(expected, ()):
                    missing.append(f"{address} ('{label}')")
            issues = []
            if missing:
                issues.append("encabezados esperados en " + ", ".join(missing))
            if role in {"cartera", "ahorros"}:
                missing_fields = _missing_operational_headers(rows, spec)
                if missing_fields:
                    issues.append("faltan encabezados obligatorios para " + ", ".join(missing_fields))
            if role == "scoring":
                original_end = max(spec.column_positions)
                if any(value is not None for row in rows[13:15]
                       for value in row[original_end:original_end + 8]):
                    issues.append("el Scoring ya contiene columnas adicionales; carga el original sin agregaciones")
            if not issues:
                matches.append(SourceMatch(role, sheet.title))
                continue
            # El nombre histórico de la hoja solo aporta contexto al diagnóstico.
            title = sheet.title.casefold()
            hint = spec.sheet_hint.casefold()
            usual_name = title == hint or title.startswith(hint + " ")
            rank = (len(spec.header_checks) - len(missing), usual_name)
            if closest is None or rank > closest[0]:
                closest = (rank, f"{spec.title}, hoja «{sheet.title}»: " + "; ".join(issues))
    if closest is None:
        return tuple(matches), "No se encontró una hoja de cálculo"
    if len(roles) > 1 and closest[0][0] == 0:
        return tuple(matches), "No se detectaron encabezados de las plantillas"
    return tuple(matches), closest[1]


def _open_source(content: bytes, filename: str):
    if not filename.lower().endswith(".xlsx"):
        raise SourceSchemaError(f"{filename}: se requiere un archivo .xlsx.")
    try:
        return load_workbook(BytesIO(content), read_only=True, data_only=True)
    except Exception as exc:
        raise SourceSchemaError(f"{filename}: no se pudo abrir el Excel ({type(exc).__name__}).") from exc


def detect_sources(content: bytes, filename: str) -> tuple[SourceMatch, ...]:
    """Devuelve todas las combinaciones compatibles de fuente y hoja del libro."""
    workbook = _open_source(content, filename)
    try:
        matches, detail = _sheet_candidates(workbook, SPECS)
    except Exception as exc:
        raise SourceSchemaError(f"{filename}: no se pudieron leer las hojas ({type(exc).__name__}).") from exc
    finally:
        workbook.close()
    if not matches:
        raise SourceSchemaError(f"{filename}: ninguna hoja tiene una estructura compatible. {detail}.")
    return matches


def resolve_source_sheet(workbook, role: str, sheet_name: str | None = None) -> str:
    matches, detail = _sheet_candidates(workbook, (role,), sheet_name)
    if not matches:
        raise SourceSchemaError(f"Estructura incompatible: {detail}.")
    if len(matches) > 1:
        sheets = ", ".join(f"«{match.sheet}»" for match in matches)
        raise SourceSchemaError(f"{SPECS[role].title}: hay varias hojas compatibles ({sheets}). Selecciona una hoja.")
    return matches[0].sheet


def duplicate_source_errors(uploads: list[tuple[str, str, SourceMatch | None]]) -> list[str]:
    """Revisa archivos con contenido idéntico y categorías asignadas más de una vez."""
    digest_counts = Counter(digest for _, digest, _ in uploads)
    role_counts = Counter(match.role for _, _, match in uploads if match is not None)
    repeated_files = dict.fromkeys(filename for filename, digest, _ in uploads if digest_counts[digest] > 1)
    repeated_roles = [SPECS[role].title for role, count in role_counts.items() if count > 1]
    errors = []
    if repeated_files:
        errors.append("Hay archivos con contenido idéntico: " + ", ".join(repeated_files) + ".")
    if repeated_roles:
        errors.append("Debe haber un solo archivo por categoría. Revisa: " + ", ".join(repeated_roles) + ".")
    return errors


def read_source(
    content: bytes,
    role: str,
    filename: str,
    match_documents: set[str] | None = None,
    *,
    sheet_name: str | None = None,
) -> pd.DataFrame:
    """Lee la hoja validada y conserva como texto los documentos con ceros iniciales."""
    spec = SPECS[role]
    try:
        wb = _open_source(content, filename)
        try:
            sheet_name = resolve_source_sheet(wb, role, sheet_name)
            if role == "scoring" and scoring_layout(wb[sheet_name])[0] == "detallado":
                spec = SCORING_DETAILED_SPEC
        finally:
            wb.close()
        if spec.match_field is not None and match_documents is not None:
            from .fastxlsx import read_filtered
            frame = read_filtered(content, spec, match_documents, sheet_name=sheet_name)
        else:
            frame = pd.read_excel(
                BytesIO(content), engine="openpyxl", sheet_name=sheet_name,
                usecols=spec.columns, skiprows=spec.first_data_row-1,
                header=None, names=list(spec.names), dtype="string",
                na_filter=False,
            )
            # Los índices de fila de origen se conservan incluso en registros rechazados.
            if role == "scoring" and spec is SCORING_DETAILED_SPEC:
                # El detallado no contiene la fecha individual de scoring.
                # Se conserva el contrato del motor sin inventar una fecha.
                frame.insert(2, "fecha_scoring", "")
            frame["fila_origen"] = pd.RangeIndex(start=spec.first_data_row, stop=spec.first_data_row + len(frame))
            frame.attrs["filas_fuente"] = len(frame)
        frame["fuente"] = role
        return frame
    except SourceSchemaError:
        raise
    except Exception as exc:
        raise SourceSchemaError(f"{spec.title}: no se pudo leer la fuente ({type(exc).__name__}).") from exc


def _referential_cutoff(role: str, sheet_name: str) -> str:
    if role == "relacionados":
        return "Según fecha de información"
    if role == "listas":
        date = re.fullmatch(r"D\.Full\s+(\d{2}-\d{2}-\d{2}(?:\d{2})?)", sheet_name, re.IGNORECASE)
        if date:
            date_text = date[1]
            try:
                return datetime.strptime(date_text, "%d-%m-%y" if len(date_text) == 8 else "%d-%m-%Y").strftime("%d/%m/%Y")
            except ValueError:
                pass
    return ""


def source_manifest(files: dict[str, tuple[str, bytes, str]]) -> pd.DataFrame:
    return pd.DataFrame([
        {
            "Fuente": SPECS[k].title,
            "Archivo": filename,
            "Hoja": sheet_name,
            "Corte referencial": _referential_cutoff(k, sheet_name),
            "SHA256": sha256(blob).hexdigest(),
        }
        for k, (filename, blob, sheet_name) in files.items()
    ])
