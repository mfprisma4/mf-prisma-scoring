"""Lectores específicos de las cinco fuentes verificadas (octubre/setiembre 2026).

No se infiere una disposición distinta si el proveedor cambia columnas u hojas:
se detiene la consolidación y se pide revisar el mapeo.
"""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook


@dataclass(frozen=True)
class SourceSpec:
    title: str
    sheet: str
    first_data_row: int
    columns: str
    names: tuple[str, ...]
    header_checks: tuple[tuple[str, str], ...]
    cutoff: str


SPECS: dict[str, SourceSpec] = {
    "cartera": SourceSpec(
        "Cartera detallada", "Hoja1", 2,
        "B:D,E,H,J,M,AL,AU,BG,DE,DI",
        ("codigo_socio", "tipo_documento", "documento", "nombre", "agencia", "credito_id", "fecha_desembolso", "saldo_credito", "situacion_contable", "periodo", "marca_lista", "pep_socio"),
        (("B1", "Cuenta socio"), ("D1", "Documento"), ("M1", "Fecha de desembolso"), ("AU1", "Situacion contable")),
        "10/2026",
    ),
    "ahorros": SourceSpec(
        "Ahorros", "Hoja1", 11,
        "B:D,E,G,X,AE:AG,AN:AO,BA:BB,BE:BF",
        ("codigo_socio", "cuenta_id", "cuenta_numero", "agencia", "producto", "saldo_ahorros", "fecha_ultimo_mov", "es_inactiva", "caracteristica", "nombre", "documento", "fecha_proceso", "marca_lista", "familiaridad", "pep_socio"),
        (("B10", "COD. SOCIO"), ("AE10", "FECHA ULTIMO MOV."), ("AO10", "NRO. DOCUMENTO")),
        "31/10/2026",
    ),
    "scoring": SourceSpec(
        "Scoring masivo", "Hoja1", 21,
        "B:C,E:F,H,J,U",
        ("codigo_scoring", "agencia", "fecha_scoring", "nombre", "documento", "nivel_cliente", "nivel_global"),
        (("B14", "CÓDIGO"), ("H14", "DOCUMENTO IDENTIDAD"), ("U14", "Nivel de Calificacion Global")),
        "10/2026",
    ),
    "listas": SourceSpec(
        "Listas de control", "D.Full  30-09-26", 2,
        "B:D,E:I,J:K",
        ("tipo_lista", "tipo_documento", "documento", "nombre", "apellido_paterno", "apellido_materno", "cargo", "entidad", "fecha_inicio", "fecha_fin"),
        (("B1", "Tipo de lista"), ("C1", "Tipo de documento"), ("D1", "N° de Documento")),
        "30/09/2026",
    ),
    "relacionados": SourceSpec(
        "Relacionados PEP", "PEP RELACIONADOS", 2,
        "C:E,F,J:K",
        ("documento_pep", "nombre_pep", "tipo_documento_rel", "documento_rel", "relacion", "fecha_informacion"),
        (("C1", "DNI_ PEP"), ("F1", "DNIREL"), ("J1", "RELACION")),
        "Según fecha de información",
    ),
}


class SourceSchemaError(ValueError):
    pass


def read_source(content: bytes, role: str, filename: str, match_documents: set[str] | None = None) -> pd.DataFrame:
    """Lee solo columnas necesarias, preserva documentos con ceros iniciales.

    La última columna de Ahorros BG no se utiliza: existen hojas auxiliares
    superpuestas, y exclusivamente Hoja1 aporta el universo operacional.
    """
    if not filename.lower().endswith(".xlsx"):
        raise SourceSchemaError(f"{role}: para este formato confirmado se requiere un archivo .xlsx.")
    spec = SPECS[role]
    try:
        wb = load_workbook(BytesIO(content), read_only=True, data_only=True)
        try:
            if spec.sheet not in wb.sheetnames:
                raise SourceSchemaError(f"{spec.title}: no se encontró la hoja '{spec.sheet}'.")
            ws = wb[spec.sheet]
            for address, label in spec.header_checks:
                current = str(ws[address].value or "").strip().casefold()
                if label.casefold() not in current:
                    raise SourceSchemaError(
                        f"{spec.title}: cambió la estructura en {address} "
                        f"(se esperaba '{label}'). Se debe revisar el mapeo."
                    )
        finally:
            wb.close()
        if role in {"listas", "relacionados"} and match_documents is not None:
            from .fastxlsx import read_filtered
            frame = read_filtered(content, spec, match_documents)
        else:
            frame = pd.read_excel(
                BytesIO(content), engine="openpyxl", sheet_name=spec.sheet,
                usecols=spec.columns, skiprows=spec.first_data_row-1,
                header=None, names=list(spec.names), dtype="string",
                na_filter=False,
            )
            # Los índices de fila de origen se conservan incluso en registros rechazados.
            frame["fila_origen"] = pd.RangeIndex(start=spec.first_data_row, stop=spec.first_data_row + len(frame))
            frame.attrs["filas_fuente"] = len(frame)
        frame["fuente"] = role
        return frame
    except SourceSchemaError:
        raise
    except Exception as exc:
        raise SourceSchemaError(f"{spec.title}: no se pudo leer la fuente ({type(exc).__name__}).") from exc


def source_manifest(files: dict[str, tuple[str, bytes]]) -> pd.DataFrame:
    return pd.DataFrame([
        {
            "Fuente": SPECS[k].title,
            "Archivo": filename,
            "Hoja": SPECS[k].sheet,
            "Corte referencial": SPECS[k].cutoff,
            "SHA256": sha256(blob).hexdigest(),
        }
        for k, (filename, blob) in files.items()
    ])
