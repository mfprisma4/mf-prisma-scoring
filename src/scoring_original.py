"""Exportación sobre el Excel ORIGINAL de Scoring SOFICOP.

Conserva sus filas, celdas combinadas, fórmulas, logo y colores preexistentes.
Agrega solo las columnas V:AC, asociadas a los mismos renglones del reporte.

Las coincidencias de listas NO certifican la vigencia PEP ni cambian SOFICOP.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from io import BytesIO
import re

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from .consolidation import Result, clean_doc, key_for, type_doc, normalized_token
from .sources import resolve_source_sheet, scoring_layout

HEADERS = [
    'PEP', 'Fecha inicio', 'fecha fin', 'familiaridad',
    'PEP familiar', 'Cartera', 'Ahorros', 'Observaciones',
]
FIRST_COLUMN = 22  # V; scoring termina en U
HEADER_ROW = 14
FIRST_DATA_ROW = 21
BLUE = '63ADE0'
YELLOW = 'FFFF4D'
RED = 'E32722'
# Líneas delgadas y discretas para las ocho columnas agregadas al Scoring.
BORDER_SIDE = Side(style='thin', color='606060')
DATA_BORDER = Border(left=BORDER_SIDE, right=BORDER_SIDE, top=BORDER_SIDE, bottom=BORDER_SIDE)


def _text(v: object) -> str:
    if v is None: return ''
    s = str(v).strip()
    return '' if s.upper() in {'NAN', 'NAT', '#N/D', '#N/A', 'NONE', 'NULL', 'NOAPLICA'} else s


def _valid_date(v: object):
    """Fechas confiables: sin 1900 artificial ni valores NOAPLICA."""
    if isinstance(v, datetime):
        return v if v.year > 1900 else None
    s = _text(v)
    if not s: return None
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%y', '%Y-%m-%d %H:%M:%S'):
        try:
            dt = datetime.strptime(s, fmt)
            return dt if dt.year > 1900 else None
        except ValueError:
            pass
    return None


def _primary_list_rows(details: list[dict]) -> list[dict]:
    priority = {'PEP': 0, 'MEDIOS ADVERSOS': 1, 'OSCE': 2}
    return sorted(details, key=lambda r: (
        priority.get(normalized_token(r.get('tipo_lista')), 9),
        -(_valid_date(r.get('fecha_inicio')).timestamp() if _valid_date(r.get('fecha_inicio')) else 0),
        int(r.get('fila_origen') or 0)
    ))


def _summary_for(key: str, lookup: dict, details_lookup: dict) -> list[object]:
    socio = lookup.get(key, {})
    details = details_lookup.get(key, [])
    direct = [r for r in details if r.get('categoria') in {'PEP_DIRECTO','OTRA_LISTA'}]
    family = [r for r in details if r.get('categoria') == 'PEP_RELACIONADO']
    main = _primary_list_rows(direct)
    type_names = list(dict.fromkeys(_text(r.get('tipo_lista')) for r in main if _text(r.get('tipo_lista'))))
    list_label = ' / '.join(type_names) if type_names else ''
    date_start = _valid_date(main[0].get('fecha_inicio')) if main else None
    date_end = _valid_date(main[0].get('fecha_fin')) if main else None
    family_peps = sorted(set(_text(r.get('pep_referente')) for r in family if _text(r.get('pep_referente'))))
    # En el Excel de referencia «familiaridad» muestra DNIREL, no el nombre del vínculo.
    related_doc = _text(socio.get('documento')) if family_peps else ''
    notes = []
    if len(main) > 1:
        notes.append(f'{len(main)} coincidencias en Data Full; fechas del registro priorizado. Revisar.')
    if len(family_peps) > 1:
        notes.append(f'{len(family_peps)} PEP familiares; revisar detalle.')
    if type_names or family_peps:
        if socio.get('revision_actualizacion'):
            notes.append('Verificar actualización en SOFICOP (calificación distinta de MUY ALTO).')
        if socio.get('vinculacion') == 'Solo Scoring':
            notes.append('Sin registro en Cartera/Ahorros; no implica inactividad.')
    if socio.get("nivel_global") == "EN CONFLICTO":
        notes.append("Scoring con calificaciones globales discordantes para este documento; revisar.")
    return [
        list_label, date_start, date_end, related_doc,
        ' | '.join(family_peps),
        _valid_date(socio.get('cartera_fecha_reciente')),
        _valid_date(socio.get('ahorros_fecha_reciente')),
        ' '.join(notes),
    ]


def make_scoring_original(
    scoring_content: bytes, result: Result, *, periodo: str = "", sheet_name: str | None = None,
) -> bytes:
    """Retorna el Scoring original enriquecido; una fila original permanece una fila."""
    wb = load_workbook(BytesIO(scoring_content))
    sh = wb[resolve_source_sheet(wb, 'scoring', sheet_name)]
    _, doc_column, first_column = scoring_layout(sh)
    last_added_column = first_column + len(HEADERS) - 1
    # Las celdas con estilo y sin valor pueden formar parte de la plantilla original.
    if sh.max_column >= first_column and any(
        cell.value is not None
        for row in sh.iter_rows(min_row=FIRST_DATA_ROW, min_col=first_column,
                                max_col=min(sh.max_column, last_added_column))
        for cell in row
    ):
        start = get_column_letter(first_column)
        end = get_column_letter(last_added_column)
        raise ValueError(f'Hay datos en {start}:{end} del Scoring. Carga el Excel original sin agregaciones.')

    base = result.socios.set_index('clave', drop=False).to_dict(orient='index')
    details_lookup = defaultdict(list)
    for r in result.coincidencias.to_dict(orient='records'):
        details_lookup[r['clave']].append(r)

    # Mantener nomenclatura del archivo de referencia, sin fijar un mes desactualizado.
    headers = HEADERS[:]
    if periodo:
        headers[5] = f"Cartera {periodo}"
        headers[6] = f"Ahorros {periodo}"
    sh.sheet_view.showGridLines = False
    for offset, header in enumerate(headers):
        col = first_column + offset
        sh.merge_cells(start_row=HEADER_ROW, start_column=col, end_row=15, end_column=col)
        cell = sh.cell(HEADER_ROW, col, header)
        cell.font = Font(name='Arial', size=8, bold=True, color=RED)
        cell.fill = PatternFill('solid', fgColor=YELLOW)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        # El encabezado está combinado verticalmente (filas 14:15).
        cell.border = Border(left=BORDER_SIDE, right=BORDER_SIDE, top=BORDER_SIDE)
        sh.cell(15, col).fill = PatternFill('solid', fgColor=YELLOW)
        sh.cell(15, col).border = Border(left=BORDER_SIDE, right=BORDER_SIDE, bottom=BORDER_SIDE)
        sh.column_dimensions[get_column_letter(col)].width = [23,14,14,16,20,17,17,49][offset]

    first_row = FIRST_DATA_ROW
    last_row = sh.max_row
    for row in range(first_row, last_row+1):
        raw_doc = sh.cell(row, doc_column).value  # H en Resumen, G en Detallado
        doc = clean_doc(raw_doc)
        key = key_for(doc, type_doc('', doc)) if doc else ''
        values = _summary_for(key, base, details_lookup) if key else ['',None,None,'','',None,None,'']
        for offset, value in enumerate(values):
            cell = sh.cell(row, first_column + offset)
            if offset < 7:
                cell.fill = PatternFill('solid', fgColor=BLUE)
            cell.border = DATA_BORDER
            cell.font = Font(name='Arial', size=8, color='000000')
            cell.alignment = Alignment(vertical='center', horizontal='center' if offset in {1,2,5,6} else 'left', wrap_text=False)
            if isinstance(value, datetime):
                cell.value = value
                cell.number_format = 'dd/mm/yyyy'
            elif isinstance(value, str) and re.match(r'^\s*[=+@\-\t\r]',value):
                # No interpretar texto de listas como fórmulas Excel.
                cell.value = "'" + value
            else:
                cell.value = value or None

    # Excel puede filtrar los encabezados, conservando las 21 columnas originales.
    sh.auto_filter.ref = f'B14:{get_column_letter(last_added_column)}{last_row}'
    output=BytesIO()
    wb.save(output)
    return output.getvalue()
