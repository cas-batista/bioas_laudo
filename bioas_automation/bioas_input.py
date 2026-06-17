from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from .config import load_config
from .excel_utils import clear_row_values, clone_row
from .normalization import (
    best_choice,
    clean_text,
    format_decimal,
    is_blank,
    normalize_text,
    parse_date,
    pick_value,
    to_float,
)
from .table_io import read_lab_results, read_table, write_semicolon_csv


@dataclass
class BioASGenerationResult:
    xlsx_path: Path
    csv_path: Path
    log_path: Path
    validation_issues: list[dict[str, str]]
    sample_count: int


def prepare_samples(
    lab_path: str | Path,
    config: dict[str, Any],
    enzymes_path: str | Path | None = None,
    lab_sheet: str | int | None = None,
) -> list[dict[str, Any]]:
    lab, metadata = read_lab_results(lab_path, sheet_name=lab_sheet)
    lab = lab.dropna(how="all")
    enzymes = _load_enzyme_rows(enzymes_path, config) if enzymes_path else {}
    samples: list[dict[str, Any]] = []
    aliases = config["source_columns"]
    default_collection_date = parse_date(metadata.get("entrada") or metadata.get("data_de_entrada") or "")

    for idx, row in lab.iterrows():
        row_values = [clean_text(value) for value in row.tolist()]
        if any(value.startswith("*Inicio") or value.startswith("*Fim") for value in row_values):
            continue
        sample_code = clean_text(pick_value(row, aliases["sample_code"], ""))
        if not sample_code or not any(ch.isalnum() for ch in sample_code):
            continue
        enzyme_row = enzymes.get(normalize_text(sample_code), {})

        sample = {
            "sample_code": sample_code,
            "bioas_sample_code": _bioas_sample_code(sample_code),
            "identification": clean_text(pick_value(row, aliases["identification"], sample_code)),
            "pedido_code": clean_text(pick_value(row, aliases["pedido_code"], "")),
            "data_coleta": parse_date(pick_value(row, aliases["data_coleta"], default_collection_date)),
            "municipio": clean_text(pick_value(row, aliases["municipio"], "")),
            "uf": clean_text(pick_value(row, aliases["uf"], "")),
            "bioma": clean_text(pick_value(row, aliases["bioma"], "")),
            "ordem_solo": clean_text(pick_value(row, aliases["ordem_solo"], "")),
            "cultura": clean_text(pick_value(row, aliases["cultura"], "")),
            "profundidade": _depth_value(row, aliases, config),
            "latitude": to_float(pick_value(row, aliases["latitude"], None)),
            "longitude": to_float(pick_value(row, aliases["longitude"], None)),
            "altitude": to_float(pick_value(row, aliases["altitude"], None)),
            "arilsulfatase": _coalesce_float(
                pick_value(row, aliases["arilsulfatase"], None),
                pick_value(enzyme_row, aliases["arilsulfatase"], None),
            ),
            "beta_glicosidase": _coalesce_float(
                pick_value(row, aliases["beta_glicosidase"], None),
                pick_value(enzyme_row, aliases["beta_glicosidase"], None),
            ),
            "mos": to_float(pick_value(row, aliases["mos"], None)),
            "ctc": to_float(pick_value(row, aliases["ctc"], None)),
            "h_al": to_float(pick_value(row, aliases["h_al"], None)),
            "al": to_float(pick_value(row, aliases["al"], None)),
            "k": to_float(pick_value(row, aliases["k"], None)),
            "k_unidade": clean_text(pick_value(row, aliases["k_unidade"], "")),
            "ca": to_float(pick_value(row, aliases["ca"], None)),
            "mg": to_float(pick_value(row, aliases["mg"], None)),
            "v": to_float(pick_value(row, aliases["v"], None)),
            "m": to_float(pick_value(row, aliases["m"], None)),
            "ph": to_float(pick_value(row, aliases["ph"], None)),
            "ph_cacl2": to_float(pick_value(row, aliases["ph_cacl2"], None)),
            "sb": to_float(pick_value(row, aliases["sb"], None)),
            "p_mehlich": to_float(pick_value(row, aliases["p_mehlich"], None)),
            "p_resina": to_float(pick_value(row, aliases["p_resina"], None)),
        }
        sample.update(_texture_values(row, aliases))
        sample.update(_derived_chemistry(sample))
        samples.append(sample)
    return samples


def generate_bioas_input(
    lab_path: str | Path,
    template_path: str | Path,
    output_dir: str | Path,
    config_path: str | Path | None = None,
    enzymes_path: str | Path | None = None,
    pedido_code: str | None = None,
    lab_sheet: str | int | None = None,
) -> BioASGenerationResult:
    config = load_config(config_path)
    template = Path(template_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    samples = prepare_samples(lab_path, config, enzymes_path=enzymes_path, lab_sheet=lab_sheet)
    choices = load_template_choices(template)
    if pedido_code is None:
        pedido_code = _infer_pedido_code(samples, Path(lab_path))
    payloads = [build_bioas_payload(sample, config, choices) for sample in samples]
    issues = validate_payloads(payloads, config)

    safe_pedido = normalize_text(pedido_code).replace(" ", "_") or "PEDIDO"
    xlsx_path = out_dir / f"{safe_pedido}_entrada_bioas.xlsx"
    csv_path = out_dir / f"{safe_pedido}_entrada_bioas.csv"
    log_path = out_dir / f"{safe_pedido}_processamento.json"

    _write_input_workbook(template, xlsx_path, payloads, pedido_code, config)
    _write_input_csv(template, csv_path, payloads, pedido_code, config)
    log_path.write_text(
        json.dumps(
            {
                "pedido_code": pedido_code,
                "lab_path": str(lab_path),
                "template_path": str(template_path),
                "sample_count": len(samples),
                "validation_issues": issues,
                "outputs": {"xlsx": str(xlsx_path), "csv": str(csv_path)},
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    return BioASGenerationResult(
        xlsx_path=xlsx_path,
        csv_path=csv_path,
        log_path=log_path,
        validation_issues=issues,
        sample_count=len(samples),
    )


def load_template_choices(template_path: str | Path) -> dict[str, Any]:
    wb = load_workbook(template_path, read_only=False, data_only=True)
    if "Listas" not in wb.sheetnames:
        return {"municipios": [], "calculo": [], "bioma": [], "ordem_solo": [], "modelo": [], "cultura": [], "datum": []}
    ws = wb["Listas"]
    return {
        "calculo": _list_values(ws, 1),
        "bioma": _list_values(ws, 3),
        "datum": _list_values(ws, 5),
        "ordem_solo": _list_values(ws, 7),
        "modelo": _list_values(ws, 9),
        "cultura": _list_values(ws, 11),
        "municipios": _municipio_values(ws),
    }


def build_bioas_payload(sample: dict[str, Any], config: dict[str, Any], choices: dict[str, Any]) -> dict[str, Any]:
    defaults = config["defaults"]
    columns = config["bioas_columns"]
    ids = config["indicator_ids"]
    metodo = defaults["metodo_padrao"]
    municipio = _match_municipio(sample, choices.get("municipios", []), defaults)

    payload: dict[str, Any] = {}

    def set_field(field: str, value: Any) -> None:
        payload[columns[field]] = "" if value is None else value

    set_field("calculo_iqs", best_choice(defaults["calculo_iqs"], choices.get("calculo", []), defaults["calculo_iqs"]))
    set_field("bioma", best_choice(sample.get("bioma"), choices.get("bioma", []), defaults["bioma"]))
    set_field("ordem_solo", best_choice(sample.get("ordem_solo"), choices.get("ordem_solo", []), defaults["ordem_solo"]))
    set_field("modelo_calculo", best_choice(defaults["modelo_calculo"], choices.get("modelo", []), defaults["modelo_calculo"]))
    set_field("cultura", best_choice(sample.get("cultura"), choices.get("cultura", []), defaults["cultura"]))
    set_field("sample_code", sample.get("bioas_sample_code") or sample.get("sample_code"))
    set_field("identification", sample.get("identification"))
    set_field("data_coleta", sample.get("data_coleta"))
    set_field("municipio", municipio["municipio_l"])
    set_field("id_pais", municipio["id_pais"])
    set_field("sigla_estado", municipio["sigla_estado"])
    set_field("id_municipio", municipio["id_municipio"])
    set_field("datum", best_choice(defaults["datum"], choices.get("datum", []), defaults["datum"]))
    set_field("latitude", format_decimal(sample.get("latitude") if sample.get("latitude") is not None else municipio["latitude"], 6))
    set_field("longitude", format_decimal(sample.get("longitude") if sample.get("longitude") is not None else municipio["longitude"], 6))
    set_field("altitude", format_decimal(sample.get("altitude"), 2))
    set_field("silte", format_decimal(sample.get("silte"), 2))
    set_field("areia", format_decimal(sample.get("areia"), 2))
    set_field("argila", format_decimal(sample.get("argila"), 2))
    set_field("profundidade", sample.get("profundidade") or defaults["profundidade"])

    _set_indicator(payload, columns, ids, metodo, "arilsulfatase", sample.get("arilsulfatase"), 2)
    _set_indicator(payload, columns, ids, metodo, "beta_glicosidase", sample.get("beta_glicosidase"), 2)
    _set_indicator(payload, columns, ids, metodo, "mos", sample.get("mos"), 2)
    _set_indicator(payload, columns, ids, metodo, "ctc", sample.get("ctc"), 2)
    _set_indicator(payload, columns, ids, metodo, "h_al", sample.get("h_al"), 2)
    _set_indicator(payload, columns, ids, metodo, "al", sample.get("al"), 2)
    _set_indicator(payload, columns, ids, metodo, "k", sample.get("k"), 2)
    _set_indicator(payload, columns, ids, metodo, "ca", sample.get("ca"), 2)
    _set_indicator(payload, columns, ids, metodo, "mg", sample.get("mg"), 2)
    _set_indicator(payload, columns, ids, metodo, "v", sample.get("v"), 2)
    _set_indicator(payload, columns, ids, metodo, "m", sample.get("m"), 2)
    _set_indicator(payload, columns, ids, metodo, "ph", sample.get("ph"), 2)
    _set_indicator(payload, columns, ids, metodo, "ph_cacl2", sample.get("ph_cacl2"), 2)
    _set_indicator(payload, columns, ids, metodo, "sb", sample.get("sb"), 2)
    _set_indicator(payload, columns, ids, metodo, "p_mehlich", sample.get("p_mehlich"), 2)
    _set_indicator(payload, columns, ids, metodo, "p_resina", sample.get("p_resina"), 2)
    return payload


def validate_payloads(payloads: list[dict[str, Any]], config: dict[str, Any]) -> list[dict[str, str]]:
    columns = config["bioas_columns"]
    required = [
        "calculo_iqs",
        "bioma",
        "ordem_solo",
        "modelo_calculo",
        "cultura",
        "sample_code",
        "identification",
        "data_coleta",
        "municipio",
        "sigla_estado",
        "datum",
        "latitude",
        "longitude",
        "argila",
        "profundidade",
        "arilsulfatase",
        "beta_glicosidase",
        "mos",
        "ctc",
        "h_al",
        "al",
        "k",
        "ca",
        "mg",
        "sb",
    ]
    issues: list[dict[str, str]] = []
    for idx, payload in enumerate(payloads, start=1):
        sample = clean_text(payload.get(columns["sample_code"], f"Linha {idx}"))
        for field in required:
            if is_blank(payload.get(columns[field])):
                issues.append({"sample": sample, "field": field, "message": "Campo obrigatório vazio"})
        if is_blank(payload.get(columns["ph"])) and is_blank(payload.get(columns["ph_cacl2"])):
            issues.append({"sample": sample, "field": "ph/ph_cacl2", "message": "Informe pH ou pH CaCl2"})
        if is_blank(payload.get(columns["p_mehlich"])) and is_blank(payload.get(columns["p_resina"])):
            issues.append({"sample": sample, "field": "p_mehlich/p_resina", "message": "Informe P Mehlich ou P Resina"})
    return issues


def _write_input_workbook(
    template_path: Path,
    output_path: Path,
    payloads: list[dict[str, Any]],
    pedido_code: str,
    config: dict[str, Any],
) -> None:
    wb = load_workbook(template_path, read_only=False, data_only=False)
    sheet_name = config["template"]["input_sheet"]
    ws = wb[sheet_name]
    header_row = config["template"]["header_row"]
    data_start = config["template"]["data_start_row"]
    max_col = ws.max_column
    header_map = {normalize_text(ws.cell(header_row, col).value): col for col in range(1, max_col + 1)}
    ws.cell(config["template"]["pedido_row"], 1).value = pedido_code

    for offset, payload in enumerate(payloads):
        row = data_start + offset
        if row != data_start:
            clone_row(ws, data_start, row, max_col=max_col)
        for header, value in payload.items():
            col = header_map.get(normalize_text(header))
            if col:
                ws.cell(row, col).value = None if is_blank(value) else value

    marker_row = data_start + len(payloads)
    clone_row(ws, data_start, marker_row, max_col=max_col)
    clear_row_values(ws, marker_row, max_col=max_col)
    ws.cell(marker_row, 1).value = config["template"]["fim_marker"]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def _write_input_csv(
    template_path: Path,
    output_path: Path,
    payloads: list[dict[str, Any]],
    pedido_code: str,
    config: dict[str, Any],
) -> None:
    wb = load_workbook(template_path, read_only=False, data_only=True)
    ws = wb[config["template"]["input_sheet"]]
    max_col = ws.max_column
    top_rows = []
    for row_idx in range(1, config["template"]["inicio_row"] + 1):
        top_rows.append([_csv_value(ws.cell(row_idx, col).value) for col in range(1, max_col + 1)])
    top_rows[config["template"]["pedido_row"] - 1][0] = pedido_code
    top_rows[config["template"]["inicio_row"] - 1][0] = config["template"]["inicio_marker"]

    header_values = [_csv_value(ws.cell(config["template"]["header_row"], col).value) for col in range(1, max_col + 1)]
    data_rows = []
    for payload in payloads:
        normalized_payload = {normalize_text(key): value for key, value in payload.items()}
        data_rows.append([_csv_value(normalized_payload.get(normalize_text(header), "")) for header in header_values])
    end_row = [""] * max_col
    end_row[0] = config["template"]["fim_marker"]
    write_semicolon_csv(output_path, [*top_rows, *data_rows, end_row])


def _set_indicator(
    payload: dict[str, Any],
    columns: dict[str, str],
    ids: dict[str, str],
    method: str,
    field: str,
    value: Any,
    digits: int,
) -> None:
    payload[columns[f"id_{field}"]] = ids[field]
    payload[columns[field]] = format_decimal(value, digits)
    payload[columns[f"metodo_{field}"]] = method if not is_blank(value) else ""


def _load_enzyme_rows(path: str | Path | None, config: dict[str, Any]) -> dict[str, dict[str, Any]]:
    if not path:
        return {}
    df = read_table(path).dropna(how="all")
    aliases = config["source_columns"]
    rows: dict[str, dict[str, Any]] = {}
    for _, row in df.iterrows():
        code = clean_text(pick_value(row, aliases["sample_code"], ""))
        if code:
            rows[normalize_text(code)] = row.to_dict()
    return rows


def _texture_values(row: pd.Series, aliases: dict[str, list[str]]) -> dict[str, float | None]:
    silte = to_float(pick_value(row, aliases["silte"], None))
    areia = to_float(pick_value(row, aliases["areia"], None))
    argila = to_float(pick_value(row, aliases["argila"], None))
    values = [v for v in (silte, areia, argila) if v is not None]
    if len(values) == 3 and sum(values) > 150:
        silte = silte / 10 if silte is not None else None
        areia = areia / 10 if areia is not None else None
        argila = argila / 10 if argila is not None else None
    return {"silte": silte, "areia": areia, "argila": argila}


def _depth_value(row: pd.Series, aliases: dict[str, list[str]], config: dict[str, Any]) -> str:
    explicit = pick_value(row, aliases["profundidade"], None)
    if not is_blank(explicit):
        return format_decimal(explicit, 0)
    final_depth = pick_value(row, aliases["profundidade_fim"], None)
    if not is_blank(final_depth):
        return format_decimal(final_depth, 0)
    return config["defaults"]["profundidade"]


def _derived_chemistry(sample: dict[str, Any]) -> dict[str, float | None]:
    k = sample.get("k")
    k_cmol = None
    if k is not None:
        k_cmol = k / 391 if "MG" in normalize_text(sample.get("k_unidade")) else k
    ca = sample.get("ca")
    mg = sample.get("mg")
    al = sample.get("al")
    h_al = sample.get("h_al")
    sb = sample.get("sb")
    if sb is None and ca is not None and mg is not None and k_cmol is not None:
        sb = ca + mg + k_cmol
    ctc = sample.get("ctc")
    if ctc is None and sb is not None and h_al is not None:
        ctc = sb + h_al
    v = sample.get("v")
    if v is None and sb is not None and ctc:
        v = 100 * sb / ctc
    m = sample.get("m")
    if m is None and al is not None and sb is not None and (sb + al):
        m = 100 * al / (sb + al)
    return {"sb": sb, "ctc": ctc, "v": v, "m": m}


def _coalesce_float(*values: Any) -> float | None:
    for value in values:
        number = to_float(value)
        if number is not None:
            return number
    return None


def _list_values(ws, col: int) -> list[str]:
    values = []
    for row in range(2, ws.max_row + 1):
        value = clean_text(ws.cell(row, col).value)
        if value:
            values.append(value)
    return values


def _municipio_values(ws) -> list[dict[str, Any]]:
    rows = []
    for row in range(2, ws.max_row + 1):
        municipio_l = clean_text(ws.cell(row, 14).value)
        if not municipio_l:
            continue
        rows.append(
            {
                "cod_ibge": clean_text(ws.cell(row, 13).value),
                "municipio_l": municipio_l,
                "id_pais": clean_text(ws.cell(row, 15).value),
                "sigla_estado": clean_text(ws.cell(row, 16).value),
                "id_municipio": clean_text(ws.cell(row, 17).value),
                "latitude": to_float(ws.cell(row, 18).value),
                "longitude": to_float(ws.cell(row, 19).value),
            }
        )
    return rows


def _match_municipio(sample: dict[str, Any], municipios: list[dict[str, Any]], defaults: dict[str, Any]) -> dict[str, Any]:
    raw_municipio = normalize_text(sample.get("municipio"))
    raw_uf = normalize_text(sample.get("uf"))
    for item in municipios:
        full_name = normalize_text(_municipio_name(item["municipio_l"]))
        uf = normalize_text(item["sigla_estado"])
        if raw_municipio and raw_municipio == full_name and (not raw_uf or raw_uf == uf):
            return item
    for item in municipios:
        full_name = normalize_text(_municipio_name(item["municipio_l"]))
        uf = normalize_text(item["sigla_estado"])
        if raw_municipio and (raw_municipio in full_name or full_name in raw_municipio) and (not raw_uf or raw_uf == uf):
            return item
    fallback_name = clean_text(sample.get("municipio"))
    fallback_uf = clean_text(sample.get("uf"))
    return {
        "municipio_l": f"{fallback_name} - {fallback_uf}".strip(" -"),
        "id_pais": defaults["id_pais_brasil"],
        "sigla_estado": fallback_uf,
        "id_municipio": "",
        "latitude": sample.get("latitude"),
        "longitude": sample.get("longitude"),
    }


def _municipio_name(full_value: str) -> str:
    parts = [part.strip() for part in clean_text(full_value).split(" - ") if part.strip()]
    return parts[-1] if parts else clean_text(full_value)


def _infer_pedido_code(samples: list[dict[str, Any]], lab_path: Path) -> str:
    for sample in samples:
        if clean_text(sample.get("pedido_code")):
            return clean_text(sample["pedido_code"])
    return lab_path.stem.upper()


def lab_metadata_as_customer(lab_path: str | Path, lab_sheet: str | int | None = None) -> dict[str, str]:
    _, metadata = read_lab_results(lab_path, sheet_name=lab_sheet)
    return {
        "proprietario": metadata.get("proprietario", ""),
        "fazenda": metadata.get("fazenda", ""),
        "data_entrada": parse_date(metadata.get("entrada", "")),
        "data_emissao": parse_date(metadata.get("emissao", "")),
    }


def _bioas_sample_code(value: Any) -> str:
    return clean_text(value)


def _csv_value(value: Any) -> str:
    if is_blank(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.date().isoformat()
    return clean_text(value)
