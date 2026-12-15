"""Motor de cruces reproducibles para Scoring y listas PEP.

No determina condición formal de socio activo, vigencia PEP o inclusión
regulatoria definitiva: emite coincidencias e incidencias para Oficialía.
"""
from __future__ import annotations

from dataclasses import dataclass
import re
import unicodedata

import pandas as pd

from .sources import SPECS


@dataclass
class Result:
    socios: pd.DataFrame
    coincidencias: pd.DataFrame
    excepciones: pd.DataFrame
    resumen_fuentes: pd.DataFrame


def text_value(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def clean_doc(value: object) -> str:
    s = re.sub(r"\s+", "", text_value(value)).upper()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s if s not in {"NAN", "NAT", "NONE", "NULL", "#N/A", "-"} else ""


def normalized_token(value: object) -> str:
    t = unicodedata.normalize("NFKD", text_value(value).upper())
    return "".join(c for c in t if not unicodedata.combining(c)).strip()


def type_doc(value: object, document: str) -> str:
    v = normalized_token(value)
    if v in {"DNI", "DOC. NACIONAL DE IDENTIDAD", "DOCUMENTO NACIONAL DE IDENTIDAD"}:
        return "DNI"
    if v in {"RUC", "REGISTRO UNICO DE CONTRIBUYENTES"}:
        return "RUC"
    if v in {"PASAPORTE", "CARNET EXT.", "CARNET DE EXTRANJERIA", "CE", "CEDULA"}:
        return v
    if v and v not in {"OTROS", "OTRO", "#N/A"}:
        return v
    # Scoring/Ahorros no traen tipo de documento. Regla transparente:
    # inferencia de DNI únicamente cuando tiene exactamente 8 dígitos.
    if not v and re.fullmatch(r"\d{8}", document):
        return "DNI"
    return "SIN TIPO"


def key_for(document: str, type_string: str) -> str:
    return f"{type_string}|{document}" if document else ""


def _add_keys(df: pd.DataFrame, document_col: str, type_col: str | None = None) -> pd.DataFrame:
    f = df.copy()
    f["documento_norm"] = f[document_col].map(clean_doc)
    if type_col is not None:
        f["tipo_norm"] = [type_doc(t, d) for t, d in zip(f[type_col], f["documento_norm"])]
    else:
        f["tipo_norm"] = f["documento_norm"].map(lambda d: type_doc("", d))
    f["clave"] = [key_for(d, t) for d, t in zip(f["documento_norm"], f["tipo_norm"])]
    f["formato_doc_observado"] = [
        (t == "SIN TIPO") or (t == "DNI" and not bool(re.fullmatch(r"\d{8}", d)))
        for d, t in zip(f["documento_norm"], f["tipo_norm"])
    ]
    return f


def _one_value(values) -> str:
    vals = sorted({text_value(v) for v in values if text_value(v)})
    return " | ".join(vals[:8]) + (" | ..." if len(vals) > 8 else "")


def _last_date_by_socio(df: pd.DataFrame, date_field: str) -> pd.DataFrame:
    """La fecha mostrada es la máxima por socio, no la primera de BUSCARV.

    Filas inválidas / 1900 se omiten; no afectan la pertenencia al universo.
    """
    if date_field not in df.columns or df.empty:
        return pd.DataFrame(columns=["clave", "fecha"])
    dates = pd.to_datetime(df[date_field].replace({"": pd.NA, "#N/D": pd.NA}),
                           format="mixed", dayfirst=True, errors="coerce")
    dates = dates.where(dates.dt.year.gt(1900))
    table = pd.DataFrame({"clave": df["clave"], "fecha": dates})
    latest = table.groupby("clave", sort=False)["fecha"].max()
    return latest.dt.strftime("%d/%m/%Y").fillna("").rename("fecha").reset_index()


def _agg_base(df: pd.DataFrame, role: str) -> pd.DataFrame:
    if df.empty:
        fields = (["creditos", "saldo_credito_total", "estado_credito", "agencia_cartera", "socio_cartera", "nombre_cartera", "marcas_cartera"]
                  if role == "cartera" else
                  ["cuentas_ahorro", "saldo_ahorros_total", "estados_inactividad", "caracteristicas_ahorro", "agencia_ahorros", "socio_ahorros", "nombre_ahorros", "marcas_ahorros"])
        return pd.DataFrame(columns=["clave", *fields])
    g = df.groupby("clave", sort=False, dropna=False)
    if role == "cartera":
        out = g.agg(
            creditos=("credito_id", "nunique"),
            saldo_credito_total=("saldo_credito", lambda s: pd.to_numeric(s, errors="coerce").sum()),
            estado_credito=("situacion_contable", _one_value),
            agencia_cartera=("agencia", _one_value),
            socio_cartera=("codigo_socio", _one_value),
            nombre_cartera=("nombre", _one_value),
        )
    elif role == "ahorros":
        out = g.agg(
            cuentas_ahorro=("cuenta_numero", "nunique"),
            saldo_ahorros_total=("saldo_ahorros", lambda s: pd.to_numeric(s, errors="coerce").sum()),
            estados_inactividad=("es_inactiva", _one_value),
            caracteristicas_ahorro=("caracteristica", _one_value),
            agencia_ahorros=("agencia", _one_value),
            socio_ahorros=("codigo_socio", _one_value),
            nombre_ahorros=("nombre", _one_value),
        )
    else:
        raise ValueError("Rol desconocido")
    out[f"marcas_{role}"] = g["marca_lista"].agg(_one_value) if "marca_lista" in df else ""
    return out.reset_index()


def _empty_exceptions() -> list[dict]:
    return []


def _flag_issue(issues: list[dict], role: str, category: str, frame: pd.DataFrame, explanation: str):
    for r in frame.itertuples(index=False):
        issues.append({
            "fuente": SPECS[role].title,
            "categoria": category,
            "fila_origen": getattr(r, "fila_origen", ""),
            "documento": getattr(r, "documento_norm", ""),
            "detalle": explanation,
        })


def consolidate(raw: dict[str, pd.DataFrame]) -> Result:
    """Forma universo de Cartera, Ahorros y Scoring; nunca de listas externas.

    Coincidencias por clave compuesta tipo + documento. No relaciona por nombre.
    Las coincidencias PEP son indicios para contraste, no vigencia certificada.
    """
    mandatory = {"cartera", "ahorros", "scoring"}
    if not mandatory.issubset(raw):
        raise ValueError("Se requieren Cartera, Ahorros y Scoring como mínimo.")
    issues = _empty_exceptions()
    prepared: dict[str, pd.DataFrame] = {}
    for role, df in raw.items():
        if role == "relacionados":
            f = _add_keys(df, "documento_rel", "tipo_documento_rel")
        elif role == "listas":
            f = _add_keys(df, "documento", "tipo_documento")
        elif role == "cartera":
            f = _add_keys(df, "documento", "tipo_documento")
        else:
            f = _add_keys(df, "documento")
        # Los registros de listas externas que no coinciden con la cooperativa
        # no requieren alertas individuales; hay cientos de miles de ellos.
        if role in {"cartera", "ahorros", "scoring"}:
            _flag_issue(issues, role, "DOCUMENTO_VACIO", f[f.clave == ""], "Sin documento de enlace; no se cruza.")
            _flag_issue(issues, role, "DOCUMENTO_REVISAR", f[(f.clave != "") & f.formato_doc_observado], "Tipo o formato documental no verificable; comprobar manualmente.")
        prepared[role] = f[f.clave != ""].copy()

    c = prepared["cartera"]
    a = prepared["ahorros"]
    s = prepared["scoring"]
    # Múltiples filas por crédito / cuenta son válidas; solo se revisan IDs discordantes.
    agg_inputs = {}
    saldo_conflict_keys = {"cartera": set(), "ahorros": set()}
    for role, df, item, saldo in [
        ("cartera", c, "credito_id", "saldo_credito"),
        ("ahorros", a, "cuenta_numero", "saldo_ahorros")
    ]:
        nonempty = df[item].map(text_value).ne("")
        d = df[nonempty & df.duplicated(subset=["clave", item], keep=False)]
        if not d.empty:
            _flag_issue(issues, role, "PRODUCTO_REPETIDO", d, f"El mismo {item} aparece varias veces en Hoja1. Para totales no se duplica.")
            for (key, _), group in d.groupby(["clave", item]):
                if group[saldo].map(text_value).nunique() > 1:
                    saldo_conflict_keys[role].add(key)
                    _flag_issue(issues, role, "SALDO_PRODUCTO_CONFLICTIVO", group,
                                f"Saldo discordante para un mismo {item}; saldo agregado se deja pendiente.")
        _flag_issue(issues, role, "PRODUCTO_SIN_ID", df[~nonempty],
                    f"Sin {item}; no se puede descartar doble conteo de ese producto.")
        agg_inputs[role] = pd.concat([df[~nonempty], df[nonempty].drop_duplicates(["clave", item])], ignore_index=True)

    s = s.assign(fecha_dt=pd.to_datetime(s["fecha_scoring"], dayfirst=True, errors="coerce"))
    if s.fecha_dt.isna().all():
        issues.append({
            "fuente": SPECS["scoring"].title,
            "categoria": "FECHA_SCORING_NO_DISPONIBLE",
            "fila_origen": "", "documento": "",
            "detalle": "El Scoring detallado no trae fecha por registro; las calificaciones duplicadas se revisan sin elegir una fecha.",
        })
    else:
        _flag_issue(issues, "scoring", "FECHA_SCORING_INVALIDA", s[s.fecha_dt.isna()], "La fecha de Scoring no se puede ordenar.")
    for key, group in s.groupby("clave", sort=False):
        if len(group) > 1:
            recent = group[group.fecha_dt.eq(group.fecha_dt.max())] if group.fecha_dt.notna().any() else group
            if recent["nivel_global"].map(normalized_token).nunique() > 1:
                _flag_issue(issues, "scoring", "SCORING_CONFLICTIVO", recent, "Dos calificaciones globales distintas en la última fecha; no se decide automáticamente.")
    s = s.sort_values(["fecha_dt", "fila_origen"], ascending=[False, False], na_position="last")
    # Las claves en conflicto no reciben una calificación definitiva automática.
    conflicts = set()
    for key, group in s.groupby("clave"):
        recent = group[group.fecha_dt.eq(group.fecha_dt.max())] if group.fecha_dt.notna().any() else group
        if len(recent) > 1 and recent.nivel_global.map(normalized_token).nunique() > 1:
            conflicts.add(key)
    s1 = s.drop_duplicates("clave", keep="first").copy()
    s1["nivel_global"] = s1["nivel_global"].map(normalized_token)
    s1.loc[s1.clave.isin(conflicts), "nivel_global"] = "EN CONFLICTO"
    s1 = s1[["clave", "nivel_global", "nivel_cliente", "fecha_scoring", "nombre", "agencia", "codigo_scoring"]].rename(
        columns={"nombre": "nombre_scoring", "agencia": "agencia_scoring"}
    )

    universe = pd.DataFrame({"clave": sorted(set(c.clave) | set(a.clave) | set(s.clave))})
    universe["tipo_documento"] = universe.clave.str.split("|", n=1).str[0]
    universe["documento"] = universe.clave.str.split("|", n=1).str[1]
    universe = universe.merge(_agg_base(agg_inputs["cartera"], "cartera"), on="clave", how="left", validate="one_to_one")
    universe = universe.merge(_agg_base(agg_inputs["ahorros"], "ahorros"), on="clave", how="left", validate="one_to_one")
    for role, field in [("cartera", "saldo_credito_total"), ("ahorros", "saldo_ahorros_total")]:
        universe.loc[universe.clave.isin(saldo_conflict_keys[role]), field] = pd.NA
    # Las fechas se obtienen de TODOS los productos del socio, incluso si
    # varias filas representan el mismo crédito/cuenta.
    for role, col, target in [
        ("cartera", "fecha_desembolso", "cartera_fecha_reciente"),
        ("ahorros", "fecha_ultimo_mov", "ahorros_fecha_reciente"),
    ]:
        table = _last_date_by_socio(prepared[role], col).rename(columns={"fecha": target})
        universe = universe.merge(table, on="clave", how="left", validate="one_to_one")
        universe[target] = universe[target].fillna("")
    universe = universe.merge(s1, on="clave", how="left", validate="one_to_one")
    universe["en_cartera"] = universe["creditos"].notna()
    universe["en_ahorros"] = universe["cuentas_ahorro"].notna()
    universe["en_scoring"] = universe["nivel_global"].notna()
    universe["vinculacion"] = [
        ("Crédito y ahorro" if c0 and a0 else "Solo crédito" if c0 else "Solo ahorro" if a0 else "Solo Scoring")
        for c0, a0 in zip(universe.en_cartera, universe.en_ahorros)
    ]
    universe["nombre"] = universe[["nombre_cartera", "nombre_ahorros", "nombre_scoring"]].bfill(axis=1).iloc[:, 0].fillna("")
    universe["agencia"] = universe[["agencia_cartera", "agencia_ahorros", "agencia_scoring"]].bfill(axis=1).iloc[:, 0].fillna("")
    universe["scoring_muy_alto"] = universe.nivel_global.eq("MUY ALTO")

    # Los listados externos se filtran al universo de socios, para evitar
    # cargar 366k candidatos ajenos a la cooperativa en las pantallas.
    seen = set(universe.clave)
    for role in ("listas", "relacionados"):
        if role in prepared:
            subset = prepared[role]
            relevant = subset[subset.clave.isin(seen)]
            _flag_issue(issues, role, "DOCUMENTO_REVISAR", relevant[relevant.formato_doc_observado],
                        "Coincidencia con documento cuyo tipo o formato requiere revisión.")
            # Si el número aparece, pero su tipo declarado no es compatible,
            # nunca lo unimos silenciosamente: se documenta para revisión.
            known_docs = set(universe.documento)
            type_mismatch = subset[
                subset.documento_norm.isin(known_docs) & ~subset.clave.isin(seen)
            ]
            _flag_issue(issues, role, "TIPO_DOCUMENTO_DISCORDANTE", type_mismatch,
                        "Mismo número documental pero distinto tipo; NO se enlaza automáticamente.")
    matches: list[pd.DataFrame] = []
    if "listas" in prepared:
        l = prepared["listas"]
        l = l[l.clave.isin(seen)].copy()
        if not l.empty:
            l["tipo_lista"] = l.tipo_lista.map(normalized_token)
            direct = l[["clave", "tipo_lista", "documento_norm", "tipo_norm", "nombre", "apellido_paterno", "apellido_materno", "cargo", "entidad", "fecha_inicio", "fecha_fin", "fila_origen"]].copy()
            direct["categoria"] = direct.tipo_lista.map(lambda x: "PEP_DIRECTO" if x == "PEP" else "OTRA_LISTA")
            direct["fuente"] = SPECS["listas"].title
            direct["relacion"] = ""
            direct["pep_referente"] = ""
            matches.append(direct)
    if "relacionados" in prepared:
        p = prepared["relacionados"]
        p = p[p.clave.isin(seen)].copy()
        if not p.empty:
            rel = pd.DataFrame({
                "clave": p.clave,
                "tipo_lista": "PEP RELACIONADOS",
                "documento_norm": p.documento_norm,
                "tipo_norm": p.tipo_norm,
                "nombre": "",
                "apellido_paterno": "",
                "apellido_materno": "",
                "cargo": "",
                "entidad": "",
                "fecha_inicio": "",
                "fecha_fin": "",
                "fila_origen": p.fila_origen,
                "categoria": "PEP_RELACIONADO",
                "fuente": SPECS["relacionados"].title,
                "relacion": p.relacion.values,
                "pep_referente": p.documento_pep.values,
            })
            matches.append(rel)
    detail = pd.concat(matches, ignore_index=True) if matches else pd.DataFrame(columns=[
        "clave", "tipo_lista", "documento_norm", "tipo_norm", "nombre", "apellido_paterno", "apellido_materno", "cargo", "entidad", "fecha_inicio", "fecha_fin", "fila_origen", "categoria", "fuente", "relacion", "pep_referente",
    ])
    direct_keys = set(detail.loc[detail.categoria.eq("PEP_DIRECTO"), "clave"])
    related_keys = set(detail.loc[detail.categoria.eq("PEP_RELACIONADO"), "clave"])
    other_keys = set(detail.loc[detail.categoria.eq("OTRA_LISTA"), "clave"])

    # Marca operativa del reporte, no resultado confirmado de vigilancia PEP.
    marked = set()
    for role in ("cartera", "ahorros"):
        frame = prepared[role]
        if "marca_lista" in frame:
            marked.update(frame.loc[frame.marca_lista.map(normalized_token).eq("PEP"), "clave"].tolist())
    universe["pep_lista_directa"] = universe.clave.isin(direct_keys)
    universe["pep_marca_operativa"] = universe.clave.isin(marked)
    universe["pep_directo_indicio"] = universe.pep_lista_directa | universe.pep_marca_operativa
    universe["pep_relacionado_indicio"] = universe.clave.isin(related_keys)
    universe["otras_listas_indicio"] = universe.clave.isin(other_keys)
    universe["requiere_revision"] = (
        universe.scoring_muy_alto | universe.pep_directo_indicio |
        universe.pep_relacionado_indicio | universe.otras_listas_indicio
    )
    # Indicio operativo de gestión, nunca una instrucción para cambiar SOFICOP.
    flags = universe.pep_directo_indicio | universe.pep_relacionado_indicio | universe.otras_listas_indicio
    universe["revision_actualizacion"] = ""
    universe.loc[flags & (universe.en_cartera | universe.en_ahorros) & ~universe.scoring_muy_alto,
                 "revision_actualizacion"] = "REVISAR SCORING / VIGENCIA"
    universe["condicion_socio_oficial"] = "NO VERIFICADA"
    universe["vigencia_pep"] = "PENDIENTE DE VERIFICACION"
    universe["regimen_reforzado"] = "PENDIENTE DE DETERMINACION"
    universe = universe.sort_values(
        ["requiere_revision", "scoring_muy_alto", "pep_directo_indicio", "documento"],
        ascending=[False, False, False, True], kind="stable",
    ).reset_index(drop=True)

    # Excepciones de tipos/documentos no enlazables y faltantes relevantes.
    score_only = universe[universe.vinculacion.eq("Solo Scoring")]
    for r in score_only.itertuples(index=False):
        issues.append({"fuente": "Consolidación", "categoria": "SIN_PRODUCTO_EN_FUENTES", "fila_origen": "", "documento": r.documento,
                       "detalle": "Scoring sin crédito/ahorro en las fuentes cargadas; NO demuestra inactividad."})
    missing_score = universe[~universe.en_scoring & (universe.en_cartera | universe.en_ahorros)]
    # Registro agregado de cobertura, evita producir miles de excepciones irrelevantes.
    if not missing_score.empty:
        issues.append({"fuente": "Consolidación", "categoria": "COBERTURA_SCORING", "fila_origen": "", "documento": "",
                       "detalle": f"{len(missing_score)} perfiles operativos carecen de Scoring en la base recibida; verificar cobertura/corte."})
    exceptions = pd.DataFrame(issues, columns=["fuente", "categoria", "fila_origen", "documento", "detalle"])
    manifest = pd.DataFrame([
        {"Fuente": SPECS[role].title, "Filas fuente": df.attrs.get("filas_fuente", len(df)),
         "Filas analizadas": len(df), "Claves válidas": prepared[role].clave.nunique(),
         "Sin documento (analizadas)": len(df) - len(prepared[role])}
        for role, df in raw.items()
    ])
    return Result(socios=universe, coincidencias=detail, excepciones=exceptions, resumen_fuentes=manifest)
