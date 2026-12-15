from io import BytesIO

import pandas as pd

from src.consolidation import clean_doc, consolidate, key_for, type_doc
from src.reporting import make_report, _excel_safe


def frame(rows, role):
    d = pd.DataFrame(rows)
    d["fila_origen"] = range(2, len(d) + 2)
    d["fuente"] = role
    return d


def base_sources():
    cartera = frame([
        {"documento":"00123456", "tipo_documento":"DNI", "nombre":"ALFA", "agencia":"AG. 1", "codigo_socio":"A1", "credito_id":"CR1", "saldo_credito":"100", "situacion_contable":"VIGENTE", "marca_lista":"", "pep_socio":""},
        {"documento":"00123456", "tipo_documento":"DNI", "nombre":"ALFA", "agencia":"AG. 1", "codigo_socio":"A1", "credito_id":"CR2", "saldo_credito":"80", "situacion_contable":"VENCIDO", "marca_lista":"", "pep_socio":""},
        {"documento":"99999999", "tipo_documento":"DNI", "nombre":"BETA", "agencia":"AG. 2", "codigo_socio":"A2", "credito_id":"CR3", "saldo_credito":"50", "situacion_contable":"VIGENTE", "marca_lista":"", "pep_socio":""},
    ], "cartera")
    ahorros = frame([
        {"documento":"00123456", "nombre":"ALFA", "agencia":"AG. 1", "codigo_socio":"A1", "cuenta_numero":"AH1", "saldo_ahorros":"20", "es_inactiva":"SI", "caracteristica":"INACTIVA", "marca_lista":"PEP", "pep_socio":""},
        {"documento":"00000008", "nombre":"GAMMA", "agencia":"AG. 3", "codigo_socio":"A3", "cuenta_numero":"AH2", "saldo_ahorros":"40", "es_inactiva":"NO", "caracteristica":"ACTIVO", "marca_lista":"", "pep_socio":""},
    ], "ahorros")
    scoring = frame([
        {"documento":"00123456", "nombre":"ALFA", "agencia":"AG. 1", "codigo_scoring":"1", "fecha_scoring":"10-10-2026", "nivel_cliente":"MEDIO", "nivel_global":"ALTO"},
        {"documento":"99999999", "nombre":"BETA", "agencia":"AG. 2", "codigo_scoring":"2", "fecha_scoring":"12-10-2026", "nivel_cliente":"MUY ALTO", "nivel_global":"MEDIO"},
        {"documento":"00000008", "nombre":"GAMMA", "agencia":"AG. 3", "codigo_scoring":"3", "fecha_scoring":"12-10-2026", "nivel_cliente":"MEDIO", "nivel_global":"MUY ALTO"},
        {"documento":"88888888", "nombre":"DELTA", "agencia":"AG. 2", "codigo_scoring":"4", "fecha_scoring":"12-10-2026", "nivel_cliente":"BAJO", "nivel_global":"MUY ALTO"},
    ], "scoring")
    listas = frame([
        {"documento":"00123456", "tipo_documento":"DNI", "tipo_lista":"PEP", "nombre":"ALFA", "apellido_paterno":"A", "apellido_materno":"B", "cargo":"FUNCIONARIO", "entidad":"ENTIDAD X", "fecha_inicio":"", "fecha_fin":""},
        {"documento":"00000008", "tipo_documento":"DNI", "tipo_lista":"OFAC", "nombre":"GAMMA", "apellido_paterno":"", "apellido_materno":"", "cargo":"", "entidad":"", "fecha_inicio":"", "fecha_fin":""},
        {"documento":"22222222", "tipo_documento":"DNI", "tipo_lista":"PEP", "nombre":"NO SOCIO", "apellido_paterno":"", "apellido_materno":"", "cargo":"", "entidad":"", "fecha_inicio":"", "fecha_fin":""},
    ], "listas")
    relacionados = frame([
        {"documento_rel":"99999999", "tipo_documento_rel":"DNI", "documento_pep":"11223344", "nombre_pep":"PEP REFERENTE", "relacion":"HERMANO(A)", "fecha_informacion":""},
    ], "relacionados")
    return {"cartera": cartera, "ahorros": ahorros, "scoring": scoring, "listas": listas, "relacionados": relacionados}


def test_preserves_leading_zero_and_no_name_matching():
    assert clean_doc(" 00123456 ") == "00123456"
    assert key_for("00123456", type_doc("", "00123456")) == "DNI|00123456"
    assert type_doc("", "20600001234") == "SIN TIPO"
    assert type_doc("RUC", "20600001234") == "RUC"


def test_unique_universe_with_validated_global_and_pep_independent():
    result = consolidate(base_sources())
    assert len(result.socios) == 4
    keyed = result.socios.set_index("documento")
    assert keyed.loc["00123456", "creditos"] == 2
    assert keyed.loc["00123456", "saldo_credito_total"] == 180
    assert keyed.loc["00123456", "vinculacion"] == "Crédito y ahorro"
    assert bool(keyed.loc["00123456", "pep_directo_indicio"])
    assert not bool(keyed.loc["99999999", "scoring_muy_alto"]) # subtotal != global
    assert bool(keyed.loc["99999999", "pep_relacionado_indicio"])
    assert bool(keyed.loc["00000008", "otras_listas_indicio"])
    assert bool(keyed.loc["88888888", "scoring_muy_alto"])
    assert keyed.loc["88888888", "vinculacion"] == "Solo Scoring"
    assert set(result.coincidencias.categoria) == {"PEP_DIRECTO", "OTRA_LISTA", "PEP_RELACIONADO"}
    assert len(result.coincidencias) == 3 # No socio de la lista externa no ingresa al universo
    assert (result.socios.condicion_socio_oficial == "NO VERIFICADA").all()
    assert (result.socios.regimen_reforzado == "PENDIENTE DE DETERMINACION").all()


def test_scoring_conflict_is_not_auto_resolved():
    raw = base_sources()
    raw["scoring"] = pd.concat([
        raw["scoring"],
        frame([{"documento":"00000008", "nombre":"GAMMA", "agencia":"AG. 3", "codigo_scoring":"3b", "fecha_scoring":"12-10-2026", "nivel_cliente":"", "nivel_global":"BAJO"}], "scoring")
    ], ignore_index=True)
    result = consolidate(raw)
    assert result.socios.set_index("documento").loc["00000008", "nivel_global"] == "EN CONFLICTO"
    assert not bool(result.socios.set_index("documento").loc["00000008", "scoring_muy_alto"])
    assert "SCORING_CONFLICTIVO" in result.excepciones.categoria.tolist()


def test_no_crossing_pep_with_incompatible_document_type():
    raw = base_sources()
    raw["cartera"] = raw["cartera"].drop(columns=["marca_lista"])
    raw["listas"].loc[0, "tipo_documento"] = "RUC"
    result = consolidate(raw)
    assert result.coincidencias.query("categoria == 'PEP_DIRECTO'").empty
    socio = result.socios.set_index("documento").loc["00123456"]
    assert socio.marcas_cartera == "" and socio.marcas_ahorros == "PEP"
    assert bool(socio.pep_marca_operativa)
    assert not bool(socio.pep_lista_directa)


def test_report_has_five_sheets_and_escapes_spreadsheet_formulas():
    r = consolidate(base_sources())
    manifest = pd.DataFrame([{"Fuente":"PRUEBA", "SHA256":"0"*64}])
    b = make_report(r, manifest)
    with pd.ExcelFile(BytesIO(b)) as x:
        assert x.sheet_names == ["Scoring consolidado", "Alertas sin Scoring", "Coincidencias", "Incidencias", "Fuentes"]
        assert len(pd.read_excel(x, sheet_name="Scoring consolidado")) == 4
    unsafe = _excel_safe(pd.DataFrame({"nombre": ["=1+1", "+SUM(A1:A2)", "-X", "@IMPORT", "NORMAL"]}))
    assert all(s.startswith("'") for s in unsafe.nombre.iloc[:4])
    assert unsafe.nombre.iloc[4] == "NORMAL"


def test_duplicate_same_credit_is_not_double_counted():
    raw = base_sources()
    raw["cartera"] = pd.concat([raw["cartera"], raw["cartera"].iloc[[0]]], ignore_index=True)
    r = consolidate(raw)
    assert r.socios.set_index("documento").loc["00123456", "saldo_credito_total"] == 180
    assert "PRODUCTO_REPETIDO" in r.excepciones.categoria.tolist()


def test_conflicting_balance_same_credit_is_flagged_and_not_reported_as_fact():
    raw = base_sources()
    modified = raw["cartera"].iloc[[0]].copy()
    modified.loc[modified.index[0], "saldo_credito"] = "500"
    raw["cartera"] = pd.concat([raw["cartera"], modified], ignore_index=True)
    r = consolidate(raw)
    assert pd.isna(r.socios.set_index("documento").loc["00123456", "saldo_credito_total"])
    assert "SALDO_PRODUCTO_CONFLICTIVO" in r.excepciones.categoria.tolist()


def test_most_recent_dates_from_all_credits_and_savings_accounts():
    raw = base_sources()
    raw["cartera"]["fecha_desembolso"] = ["2024-03-15", "2026-10-10", "2025-08-20"]
    raw["ahorros"]["fecha_ultimo_mov"] = ["17/10/2026", "2026-10-27"]
    # Más reciente para 00123456 procede del segundo crédito y de la cuenta correspondiente.
    assert raw["ahorros"].loc[0, "documento"] == "00123456"
    out = consolidate(raw).socios.set_index("documento")
    assert out.loc["00123456", "cartera_fecha_reciente"] == "10/10/2026"
    assert out.loc["00123456", "ahorros_fecha_reciente"] == "17/10/2026"
    assert out.loc["00000008", "ahorros_fecha_reciente"] == "27/10/2026"


def test_invalid_date_1900_does_not_win_max_date():
    raw = base_sources()
    raw["cartera"]["fecha_desembolso"] = ["01/01/1900", "2023-12-30", ""]
    raw["ahorros"]["fecha_ultimo_mov"] = ["01/01/1900", "20/10/2026"]
    out = consolidate(raw).socios.set_index("documento")
    assert out.loc["00123456", "cartera_fecha_reciente"] == "30/12/2023"
    assert out.loc["00123456", "ahorros_fecha_reciente"] == ""

def test_scoring_export_contains_dates_and_pep_columns():
    from src.reporting import build_scoring_report
    raw = base_sources()
    raw["cartera"]["fecha_desembolso"] = ["2024-03-15", "2026-10-10", "2025-08-20"]
    raw["ahorros"]["fecha_ultimo_mov"] = ["17/10/2026", "2026-10-27"]
    r = consolidate(raw)
    report = build_scoring_report(r)
    one = report.set_index("Documento").loc["00123456"]
    assert one["Cartera: desembolso más reciente"] == "10/10/2026"
    assert one["Ahorros: último movimiento más reciente"] == "17/10/2026"
    assert one["PEP / tipo de lista"] == "PEP"
    assert one["Revisión requerida"] == "REVISAR SCORING / VIGENCIA"


def test_multiple_savings_accounts_pick_max_last_movement():
    raw = base_sources()
    extra = raw["ahorros"].iloc[[0]].copy()
    extra.loc[extra.index[0], "cuenta_numero"] = "AH3"
    raw["ahorros"]["fecha_ultimo_mov"] = ["2025-04-01", "2026-04-01"]
    extra["fecha_ultimo_mov"] = "2026-10-30"
    raw["ahorros"] = pd.concat([raw["ahorros"], extra], ignore_index=True)
    out = consolidate(raw).socios.set_index("documento")
    assert out.loc["00123456", "ahorros_fecha_reciente"] == "30/10/2026"
    assert out.loc["00123456", "cuentas_ahorro"] == 2
