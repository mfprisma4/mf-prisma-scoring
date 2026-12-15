"""Pruebas sintéticas para los dos formatos de Scoring SOFICOP.

No utiliza documentos ni datos reales de socios.
"""
from io import BytesIO

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from src.consolidation import Result
from src.scoring_original import make_scoring_original
from src.sources import SourceMatch, detect_sources, read_source

DOC = '00123456'


def _make_template(detailed: bool):
    wb = Workbook()
    sh = wb.active
    sh.title = 'Hoja1'
    sh['B14'] = 'CÓDIGO'
    sh['B21'] = 'S001'
    sh['C21'] = 'AGENCIA FICTICIA'
    if detailed:
        sh['E21'] = 'SOCIO FICTICIO'
        sh['G14'] = 'DOCUMENTO IDENTIDAD'
        sh['G21'] = DOC
        sh['U21'] = 'ALTO'
        sh['V21'] = 30  # Campo PRODUCTO propio del detallado, nunca sobrescribir.
        sh['AR14'] = 'Nivel de Calificacion Global'
        sh['AR21'] = 'MUY ALTO'
    else:
        sh['E21'] = '18/11/2026'
        sh['F21'] = 'SOCIO FICTICIO'
        sh['H14'] = 'DOCUMENTO IDENTIDAD'
        sh['H21'] = DOC
        sh['J21'] = 'ALTO'
        sh['U14'] = 'Nivel de Calificacion Global'
        sh['U21'] = 'MUY ALTO'
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _result():
    socios = pd.DataFrame([{
        'clave': f'DNI|{DOC}',
        'documento': DOC,
        'nivel_global': 'MUY ALTO',
        'cartera_fecha_reciente': '05/11/2026',
        'ahorros_fecha_reciente': '27/11/2026',
        'revision_actualizacion': '',
        'vinculacion': 'Crédito y ahorro',
    }])
    return Result(socios=socios, coincidencias=pd.DataFrame(),
                  excepciones=pd.DataFrame(), resumen_fuentes=pd.DataFrame())


@pytest.mark.parametrize('detailed', [False, True], ids=['resumen', 'detallado'])
def test_identifica_ambos_scoring(detailed):
    original = _make_template(detailed)
    assert detect_sources(original, '10. Noviembre2026.xlsx') == (
        SourceMatch('scoring', 'Hoja1'),
    )
    df = read_source(original, 'scoring', '10. Noviembre2026.xlsx')
    assert df.loc[0, 'documento'] == DOC
    assert df.loc[0, 'nivel_cliente'] == 'ALTO'
    assert df.loc[0, 'nivel_global'] == 'MUY ALTO'
    assert 'fecha_scoring' in df.columns
    assert df.loc[0, 'fecha_scoring'] == ('' if detailed else '18/11/2026')


@pytest.mark.parametrize('detailed,expected_start,expected_end', [
    (False, 'V', 'AC'), (True, 'AS', 'AZ'),
], ids=['resumen', 'detallado'])
def test_exportacion_preserva_columnas_originales(detailed, expected_start, expected_end):
    original = _make_template(detailed)
    output = make_scoring_original(original, _result(), periodo='Noviembre')
    sh = load_workbook(BytesIO(output)).active
    assert sh[f'{expected_start}14'].value == 'PEP'
    assert sh[f'{expected_end}14'].value == 'Observaciones'
    assert sh[f'{expected_start}21'].border.left.style == 'thin'
    assert sh.auto_filter.ref == f'B14:{expected_end}21'
    if detailed:
        assert sh['V21'].value == 30
        assert sh['AR21'].value == 'MUY ALTO'
        assert sh['G21'].value == DOC
        assert sh['AX14'].value == 'Cartera Noviembre'
        assert sh['AY14'].value == 'Ahorros Noviembre'
    else:
        assert sh['U21'].value == 'MUY ALTO'
        assert sh['H21'].value == DOC
        assert sh['AA14'].value == 'Cartera Noviembre'
        assert sh['AB14'].value == 'Ahorros Noviembre'


def test_calificaciones_duplicadas_sin_fecha_quedan_en_conflicto():
    # El Scoring Detallado carece de fecha de evaluación individual.
    # No se debe elegir arbitrariamente ALTO frente a MUY ALTO.
    from src.consolidation import consolidate
    from src.sources import SPECS

    score = read_source(_make_template(True), 'scoring', '10. Noviembre2026.xlsx')
    conflicting = score.copy()
    conflicting.loc[0, 'nivel_global'] = 'ALTO'
    conflicting.loc[0, 'fila_origen'] = 22
    score = pd.concat([score, conflicting], ignore_index=True)
    empty_cartera = pd.DataFrame(columns=[*SPECS['cartera'].names, 'fila_origen'])
    empty_ahorros = pd.DataFrame(columns=[*SPECS['ahorros'].names, 'fila_origen'])
    result = consolidate({'cartera': empty_cartera, 'ahorros': empty_ahorros, 'scoring': score})
    assert result.socios.iloc[0]['nivel_global'] == 'EN CONFLICTO'
    assert (result.excepciones['categoria'] == 'SCORING_CONFLICTIVO').any()
    output = make_scoring_original(_make_template(True), result, periodo='Noviembre')
    worksheet = load_workbook(BytesIO(output)).active
    assert 'discordantes' in worksheet['AZ21'].value
