from datetime import datetime
from io import BytesIO

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook
from src.consolidation import Result
from src.scoring_original import make_scoring_original


def fake_template():
    b = Workbook()
    s = b.active
    s.title = 'Hoja1'
    s['B14'] = 'CÓDIGO'
    s['H14'] = 'DOCUMENTO IDENTIDAD'
    s['U14'] = 'Nivel de Calificacion Global'
    s.merge_cells('U14:U15')
    s['H21'] = '00123456'
    s['U21'] = 'MEDIO'
    buf = BytesIO(); b.save(buf)
    return buf.getvalue()


def fake_result():
    socios = pd.DataFrame([{
        'clave':'DNI|00123456', 'documento':'00123456',
        'nivel_global':'MEDIO','cartera_fecha_reciente':'10/10/2026',
        'ahorros_fecha_reciente':'18/10/2026',
        'revision_actualizacion':'REVISAR SCORING / VIGENCIA',
        'vinculacion':'Crédito y ahorro',
    }])
    matches = pd.DataFrame([
        {'clave':'DNI|00123456','categoria':'PEP_DIRECTO','tipo_lista':'PEP',
         'fecha_inicio':'01/09/2026','fecha_fin':'31/12/2026','fila_origen':3,'pep_referente':''},
        {'clave':'DNI|00123456','categoria':'PEP_RELACIONADO','tipo_lista':'PEP RELACIONADOS',
         'fecha_inicio':'','fecha_fin':'','fila_origen':5,'pep_referente':'00222222'},
    ])
    return Result(socios,matches,pd.DataFrame(),pd.DataFrame())


def test_edits_scoring_original_without_dropping_rows():
    b = load_workbook(BytesIO(make_scoring_original(fake_template(),fake_result(),periodo='Octubre')))
    s=b['Hoja1']
    assert s['U21'].value == 'MEDIO'
    assert s['H21'].value == '00123456'
    assert s['V14'].value == 'PEP'
    assert s['AA14'].value == 'Cartera Octubre'
    assert s['AB14'].value == 'Ahorros Octubre'
    assert s['V21'].value == 'PEP'
    assert s['W21'].value == datetime(2026,9,1)
    assert s['X21'].value == datetime(2026,12,31)
    assert s['Y21'].value == '00123456'
    assert s['Z21'].value == '00222222'
    assert s['AA21'].value == datetime(2026,10,10)
    assert s['AB21'].value == datetime(2026,10,18)
    assert s.auto_filter.ref.startswith('B14:AC')
    for coord in ('V21', 'AA21', 'AC21'):
        assert s[coord].border.left.style == 'thin'
        assert s[coord].border.right.style == 'thin'
        assert s[coord].border.top.style == 'thin'
        assert s[coord].border.bottom.style == 'thin'
    assert s['V14'].border.top.style == 'thin'
    assert s['V15'].border.bottom.style == 'thin'


def test_refuses_previous_additions():
    b = Workbook();s=b.active;s.title='Hoja1';s['B14']='CÓDIGO';s['H14']='DOCUMENTO IDENTIDAD';s['U14']='Nivel de Calificacion Global';s['V14']='PEP'
    buf=BytesIO();b.save(buf)
    with pytest.raises(ValueError,match='ya contiene columnas'):
        make_scoring_original(buf.getvalue(),fake_result())


def test_refuses_to_overwrite_data_in_the_added_columns():
    workbook = load_workbook(BytesIO(fake_template()))
    workbook.active['AC21'] = 'Revisión previa'
    output = BytesIO()
    workbook.save(output)
    with pytest.raises(ValueError, match='Hay datos en V:AC'):
        make_scoring_original(output.getvalue(), fake_result())


def test_1900_date_is_not_admitted():
    r=fake_result()
    r.coincidencias.loc[0,'fecha_fin']='01/01/1900'
    b=load_workbook(BytesIO(make_scoring_original(fake_template(),r)))
    assert b['Hoja1']['X21'].value is None
