from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from reportlab.graphics import renderPDF
from reportlab.graphics.barcode.qr import QrCodeWidget
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Image as PdfImage
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .bioas_input import lab_metadata_as_customer, prepare_samples
from .config import PROJECT_ROOT, load_config
from .excel_utils import clear_row_values, clone_row, fill_cell
from .html_pdf import export_pdf_from_html
from .html_report import write_html_report
from .normalization import clean_text, format_decimal, is_blank, normalize_text, pick_value, to_float
from .table_io import read_table


@dataclass
class ReportGenerationResult:
    xlsx_path: Path
    pdf_path: Path
    html_path: Path
    log_path: Path
    qr_dir: Path
    sample_count: int
    output_xlsx_path: Path | None = None


def generate_report(
    lab_path: str | Path,
    interpreted_path: str | Path | None,
    report_template_path: str | Path,
    output_dir: str | Path,
    config_path: str | Path | None = None,
    enzymes_path: str | Path | None = None,
    output_template_path: str | Path | None = None,
    pedido_code: str | None = None,
    customer: dict[str, Any] | None = None,
    solo_logo_path: str | Path | None = None,
    embrapa_logo_path: str | Path | None = None,
    signature_path: str | Path | None = None,
) -> ReportGenerationResult:
    config = load_config(config_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    _validate_phase2_sources(lab_path, interpreted_path, config)
    samples = prepare_samples(lab_path, config, enzymes_path=enzymes_path)
    interpreted = load_interpreted_table(interpreted_path, config) if interpreted_path else pd.DataFrame()
    rows = merge_report_rows(samples, interpreted, config)
    customer_data = _merge_customer(lab_metadata_as_customer(lab_path), customer or {})

    pedido = pedido_code or Path(lab_path).stem.upper()
    safe_pedido = normalize_text(pedido).replace(" ", "_") or "PEDIDO"
    xlsx_path = out_dir / f"{safe_pedido}_laudo_bioas.xlsx"
    pdf_path = out_dir / f"{safe_pedido}_laudo_bioas.pdf"
    html_path = out_dir / f"{safe_pedido}_laudo_bioas.html"
    output_xlsx_path = out_dir / f"{safe_pedido}_saida_interpretada.xlsx" if output_template_path and interpreted_path else None
    qr_dir = out_dir / "qrcodes"
    log_path = out_dir / f"{safe_pedido}_laudo_log.json"

    if output_xlsx_path:
        generate_interpreted_output_workbook(interpreted, output_template_path, output_xlsx_path, pedido, config)
    fill_report_workbook(report_template_path, xlsx_path, rows, config, customer_data, qr_dir)
    write_html_report(
        html_path,
        rows,
        customer_data,
        pedido,
        solo_logo_path=solo_logo_path,
        embrapa_logo_path=embrapa_logo_path,
        signature_path=signature_path,
    )
    pdf_from_html = export_pdf_from_html(html_path, pdf_path)
    if not pdf_from_html:
        write_pdf_report(
            pdf_path,
            rows,
            config,
            customer_data,
            pedido,
            solo_logo_path=solo_logo_path,
            embrapa_logo_path=embrapa_logo_path,
            signature_path=signature_path,
        )
    log_path.write_text(
        json.dumps(
            {
                "pedido_code": pedido,
                "lab_path": str(lab_path),
                "interpreted_path": str(interpreted_path) if interpreted_path else "",
                "report_template_path": str(report_template_path),
                "output_template_path": str(output_template_path) if output_template_path else "",
                "sample_count": len(rows),
                "pdf_from_html": pdf_from_html,
                "outputs": {
                    "xlsx": str(xlsx_path),
                    "pdf": str(pdf_path),
                    "html": str(html_path),
                    "qrcodes": str(qr_dir),
                    "saida_interpretada": str(output_xlsx_path) if output_xlsx_path else "",
                },
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return ReportGenerationResult(
        xlsx_path=xlsx_path,
        pdf_path=pdf_path,
        html_path=html_path,
        log_path=log_path,
        qr_dir=qr_dir,
        sample_count=len(rows),
        output_xlsx_path=output_xlsx_path,
    )


def load_interpreted_table(path: str | Path | None, config: dict[str, Any]) -> pd.DataFrame:
    if not path:
        return pd.DataFrame()
    source = Path(path)
    if source.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        return read_table(source).dropna(how="all")

    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = source.read_text(encoding=encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = source.read_text(encoding="latin-1")

    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;|\t")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ";"
    rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
    header_idx = _find_interpreted_header(rows, config)
    if header_idx is None:
        return read_table(source).dropna(how="all")
    header = [clean_text(value) for value in rows[header_idx]]
    data = rows[header_idx + 1 :]
    df = pd.DataFrame(data, columns=header)
    df = df.dropna(how="all")
    df = df.loc[:, [col for col in df.columns if clean_text(col)]]
    return df


def _validate_phase2_sources(
    lab_path: str | Path,
    interpreted_path: str | Path | None,
    config: dict[str, Any],
) -> None:
    if not interpreted_path:
        return
    lab = Path(lab_path)
    interpreted = Path(interpreted_path)
    try:
        same_file = lab.resolve() == interpreted.resolve()
    except OSError:
        same_file = str(lab) == str(interpreted)
    if same_file:
        raise ValueError(
            "Na Fase 2, use a planilha laboratorial original no primeiro campo "
            "(ex.: Resultados Solo.xlsx) e o CSV interpretado da Embrapa no segundo campo."
        )
    if _looks_like_interpreted_result(lab, config):
        raise ValueError(
            "O primeiro arquivo da Fase 2 parece ser o resultado interpretado da Embrapa. "
            "Informe ali a planilha laboratorial original para o laudo trazer pH, nutrientes e indicadores quimicos."
        )


def _looks_like_interpreted_result(path: str | Path, config: dict[str, Any]) -> bool:
    try:
        df = load_interpreted_table(path, config)
    except Exception:
        return False
    if df.empty:
        return False
    normalized_cols = {normalize_text(col) for col in df.columns}
    has_interpretation = any("INTERPRETACAO" in col for col in normalized_cols)
    has_bioas_cols = {"ARIL", "BETA", "IQS FERTBIO"}.issubset(normalized_cols)
    has_chem_cols = any(col in normalized_cols for col in {"PH CACL2", "FOSFORO MEHLICH", "POTASSIO", "CTC"})
    return has_interpretation and has_bioas_cols and not has_chem_cols


def merge_report_rows(samples: list[dict[str, Any]], interpreted: pd.DataFrame, config: dict[str, Any]) -> list[dict[str, Any]]:
    aliases = config["interpreted_columns"]
    lookup: dict[str, dict[str, Any]] = {}
    compact_lookup: dict[str, dict[str, Any]] = {}
    if not interpreted.empty:
        for _, row in interpreted.iterrows():
            code = clean_text(pick_value(row, aliases["sample_code"], ""))
            if code:
                lookup[normalize_text(code)] = row.to_dict()
                compact_lookup[_compact_code(code)] = row.to_dict()

    rows = []
    matched_count = 0
    for sample in samples:
        interpreted_row = _find_interpreted_row(sample.get("sample_code"), lookup, compact_lookup)
        if interpreted_row:
            matched_count += 1
        merged = _merged_row(sample, interpreted_row, aliases)
        merged["_matched_interpreted"] = bool(interpreted_row)
        rows.append(merged)
    if not interpreted.empty and matched_count > 0:
        rows = [row for row in rows if row.get("_matched_interpreted")]
    if not interpreted.empty and matched_count == 0:
        rows = []
        for _, row in interpreted.iterrows():
            interpreted_row = row.to_dict()
            rows.append(_merged_row(_sample_from_interpreted(interpreted_row, aliases), interpreted_row, aliases))
    for row in rows:
        row.pop("_matched_interpreted", None)
    return rows


def _find_interpreted_row(
    sample_code: Any,
    lookup: dict[str, dict[str, Any]],
    compact_lookup: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    normalized = normalize_text(sample_code)
    if normalized in lookup:
        return lookup[normalized]
    compact = _compact_code(sample_code)
    if compact in compact_lookup:
        return compact_lookup[compact]
    for key, row in compact_lookup.items():
        if compact and key.startswith(compact):
            return row
    return {}


def _compact_code(value: Any) -> str:
    return "".join(ch for ch in clean_text(value).upper() if ch.isalnum())


def _split_interpreted_sample(value: Any) -> tuple[str, str]:
    raw = clean_text(value)
    if not raw:
        return "", ""
    code_part = raw
    identification = ""
    if "_" in raw:
        code_part, identification = raw.split("_", 1)
    else:
        match = re.match(r"^(\d{8,})(?:[\s-]+(.+))?$", raw)
        if match:
            code_part = match.group(1)
            identification = clean_text(match.group(2) or "")
    return _display_sample_code(code_part), clean_text(identification)


def _display_sample_code(value: Any) -> str:
    text = clean_text(value)
    compact = _compact_code(text)
    if "/" in text:
        return text
    if len(compact) >= 8 and compact[:8].isdigit():
        return f"{compact[:4]}/{compact[4:8]}"
    return text


def generate_interpreted_output_workbook(
    interpreted: pd.DataFrame,
    template_path: str | Path,
    output_path: str | Path,
    pedido_code: str,
    config: dict[str, Any],
) -> None:
    wb = load_workbook(template_path, read_only=False, data_only=False)
    ws = wb["Resultados"] if "Resultados" in wb.sheetnames else wb.worksheets[0]
    ws["B2"] = pedido_code
    header_row = 4
    data_start = 5
    max_col = 23
    field_map = _output_template_field_map()
    aliases = config["interpreted_columns"]

    for idx, (_, source_row) in enumerate(interpreted.iterrows()):
        target_row = data_start + idx
        if target_row != data_start:
            clone_row(ws, data_start, target_row, max_col=max_col)
        source = source_row.to_dict()
        for col in range(1, max_col + 1):
            header = clean_text(ws.cell(header_row, col).value)
            field = field_map.get(normalize_text(header))
            value = pick_value(source, aliases[field], "") if field else ""
            ws.cell(target_row, col).value = value
            if field in {
                "level_aril",
                "level_beta",
                "level_mos",
                "score_fertbio",
                "score_biologico",
                "score_quimico",
                "score_ciclagem",
                "score_armazenamento",
                "score_suprimento",
            }:
                color = classification_color(value)
                if color:
                    fill_cell(ws.cell(target_row, col), color)

    for row in range(data_start + len(interpreted), min(ws.max_row, data_start + len(interpreted) + 20)):
        clear_row_values(ws, row, max_col=max_col)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def fill_report_workbook(
    template_path: str | Path,
    output_path: str | Path,
    rows: list[dict[str, Any]],
    config: dict[str, Any],
    customer: dict[str, Any],
    qr_dir: str | Path,
) -> None:
    wb = load_workbook(template_path, read_only=False, data_only=False)
    ws = wb[config["template"]["report_sheet"]]
    _fill_customer_cells(ws, customer)

    count = len(rows)
    bio_start = 13
    bio_slots = 5
    bio_extra = max(0, count - bio_slots)
    if bio_extra:
        ws.insert_rows(bio_start + bio_slots, amount=bio_extra)
        for row in range(bio_start + bio_slots, bio_start + bio_slots + bio_extra):
            clone_row(ws, bio_start + bio_slots - 1, row, max_col=12)

    chem_header = 19 + bio_extra
    chem_start = chem_header + 2
    chem_slots = 5
    chem_extra = max(0, count - chem_slots)
    if chem_extra:
        ws.insert_rows(chem_start + chem_slots, amount=chem_extra)
        for row in range(chem_start + chem_slots, chem_start + chem_slots + chem_extra):
            clone_row(ws, chem_start + chem_slots - 1, row, max_col=12)

    for idx, item in enumerate(rows):
        row = bio_start + idx
        bio_values = [
            item["sample_code"],
            item["identification"],
            item.get("aril") or format_decimal(item.get("arilsulfatase"), 2),
            item.get("beta") or format_decimal(item.get("beta_glicosidase"), 2),
            item.get("mos") or format_decimal(item.get("mos_source"), 2),
            item.get("argila") or format_decimal(item.get("argila_source"), 2),
            item.get("iqs_fertbio", "-"),
            item.get("iqs_biologico", ""),
            item.get("iqs_quimico", "-"),
            item.get("ciclagem", "-"),
            item.get("armazenamento", "-"),
            item.get("suprimento", "-"),
        ]
        for col, value in enumerate(bio_values, start=1):
            ws.cell(row, col).value = value
        _apply_report_colors(ws, row, item)

        chem_row = chem_start + idx
        chem_values = [
            item["sample_code"],
            item["identification"],
            format_decimal(item.get("ph_cacl2"), 2),
            format_decimal(item.get("p_mehlich"), 2),
            format_decimal(item.get("k"), 2),
            format_decimal(item.get("ca"), 2),
            format_decimal(item.get("mg"), 2),
            format_decimal(item.get("al"), 2),
            format_decimal(item.get("h_al"), 2),
            format_decimal(item.get("ctc"), 2),
            format_decimal(item.get("v"), 2),
            format_decimal(item.get("m"), 2),
        ]
        for col, value in enumerate(chem_values, start=1):
            ws.cell(chem_row, col).value = value

    for row in range(bio_start + count, bio_start + max(count, bio_slots)):
        clear_row_values(ws, row, max_col=12)
    for row in range(chem_start + count, chem_start + max(count, chem_slots)):
        clear_row_values(ws, row, max_col=12)

    if "Planilha2" in wb.sheetnames:
        _fill_summary_sheet(wb["Planilha2"], rows)
    _fill_qr_sheet(wb, rows, qr_dir)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def write_pdf_report(
    output_path: str | Path,
    rows: list[dict[str, Any]],
    config: dict[str, Any],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo_path: str | Path | None = None,
    embrapa_logo_path: str | Path | None = None,
) -> None:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(output),
        pagesize=landscape(A4),
        leftMargin=22,
        rightMargin=22,
        topMargin=22,
        bottomMargin=22,
    )
    styles = getSampleStyleSheet()
    story = []
    solo_logo = _resolve_logo(solo_logo_path, "logo_solo_companhia.png")
    embrapa_logo = _resolve_logo(embrapa_logo_path, "logo_tecnologia_embrapa.png")
    header = [
        _pdf_image(solo_logo, 58, 58),
        Paragraph(f"<b>Solo & Companhia</b><br/>Tecnologia BioAS<br/>Pedido: {pedido_code}", styles["Title"]),
        _pdf_image(embrapa_logo, 120, 65),
    ]
    story.append(Table([header], colWidths=[80, 500, 140], style=[("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    story.append(Spacer(1, 8))

    meta = [
        ["Proprietário", customer.get("proprietario", ""), "Solicitante", customer.get("solicitante", "")],
        ["Fazenda", customer.get("fazenda", ""), "Município/UF", f"{customer.get('municipio', '')} / {customer.get('estado', '')}".strip(" /")],
        ["Data de Entrada", customer.get("data_entrada", ""), "Data de Emissão", customer.get("data_emissao", date.today().isoformat())],
    ]
    story.append(_styled_table(meta, [82, 220, 92, 220]))
    story.append(Spacer(1, 10))

    bio_header = ["Amostra", "Identificação", "Aril", "Beta", "MOS", "Argila", "IQS FERT", "IQS Bio", "IQS Qui", "F1", "F2", "F3"]
    bio_data = [bio_header]
    for item in rows:
        bio_data.append(
            [
                item["sample_code"],
                item["identification"],
                item.get("aril") or format_decimal(item.get("arilsulfatase"), 2),
                item.get("beta") or format_decimal(item.get("beta_glicosidase"), 2),
                item.get("mos") or format_decimal(item.get("mos_source"), 2),
                item.get("argila") or format_decimal(item.get("argila_source"), 2),
                item.get("iqs_fertbio", "-"),
                item.get("iqs_biologico", ""),
                item.get("iqs_quimico", "-"),
                item.get("ciclagem", "-"),
                item.get("armazenamento", "-"),
                item.get("suprimento", "-"),
            ]
        )
    story.append(Paragraph("Resultados BioAS/FERTBIO", styles["Heading2"]))
    story.append(_styled_table(bio_data, [62, 130, 45, 45, 45, 45, 55, 55, 55, 55, 55, 55], header=True))
    story.append(Spacer(1, 10))

    chem_header = ["Amostra", "Identificação", "pH CaCl2", "P Mehlich", "K", "Ca", "Mg", "Al", "H+Al", "CTC", "V%", "m%"]
    chem_data = [chem_header]
    for item in rows:
        chem_data.append(
            [
                item["sample_code"],
                item["identification"],
                format_decimal(item.get("ph_cacl2"), 2),
                format_decimal(item.get("p_mehlich"), 2),
                format_decimal(item.get("k"), 2),
                format_decimal(item.get("ca"), 2),
                format_decimal(item.get("mg"), 2),
                format_decimal(item.get("al"), 2),
                format_decimal(item.get("h_al"), 2),
                format_decimal(item.get("ctc"), 2),
                format_decimal(item.get("v"), 2),
                format_decimal(item.get("m"), 2),
            ]
        )
    story.append(Paragraph("Resultados Químicos e Físicos", styles["Heading2"]))
    story.append(_styled_table(chem_data, [62, 130, 55, 60, 45, 45, 45, 45, 50, 50, 45, 45], header=True))
    story.append(Spacer(1, 10))

    qr_rows = [["Amostra", "Validação"]]
    for item in rows:
        link = clean_text(item.get("validation_link"))
        if link:
            qr_rows.append([item["sample_code"], _qr_drawing(link, 58)])
    if len(qr_rows) > 1:
        story.append(Paragraph("QR Codes de Validação", styles["Heading2"]))
        story.append(_styled_table(qr_rows, [90, 80], header=True))

    story.append(Spacer(1, 8))
    story.append(Paragraph("F1: ciclagem de nutrientes. F2: armazenamento de nutrientes. F3: suprimento de nutrientes.", styles["Normal"]))
    doc.build(story)


def write_pdf_report(
    output_path: str | Path,
    rows: list[dict[str, Any]],
    config: dict[str, Any],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo_path: str | Path | None = None,
    embrapa_logo_path: str | Path | None = None,
    signature_path: str | Path | None = None,
) -> None:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(output),
        pagesize=A4,
        leftMargin=24,
        rightMargin=24,
        topMargin=20,
        bottomMargin=20,
    )
    styles = _report_styles()
    solo_logo = _resolve_logo(solo_logo_path, "logo_solo_companhia_trim.png")
    embrapa_logo = _resolve_logo(None, "logo_embrapa_seal.png") or _resolve_logo(embrapa_logo_path, "logo_tecnologia_embrapa_trim.png")
    signature = _resolve_logo(signature_path, "assinatura_laercia_trim.png")

    story: list[Any] = []
    result_chunks = _chunks(rows, 5)
    for index, chunk in enumerate(result_chunks):
        if index:
            story.append(PageBreak())
        story.extend(_result_page(chunk, customer, pedido_code, solo_logo, embrapa_logo, styles, index + 1, len(result_chunks)))

    validation_chunks = _chunks(rows, 5)
    for index, chunk in enumerate(validation_chunks):
        story.append(PageBreak())
        story.extend(
            _validation_page(
                chunk,
                customer,
                pedido_code,
                solo_logo,
                embrapa_logo,
                signature,
                styles,
                index + 1,
                len(validation_chunks),
                include_info=index == len(validation_chunks) - 1,
            )
        )
    doc.build(story)


def _report_styles() -> dict[str, ParagraphStyle]:
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle("BioASTitle", parent=base["Title"], fontName="Helvetica-Bold", fontSize=24, leading=28, textColor=colors.HexColor("#004B22"), alignment=TA_CENTER),
        "section": ParagraphStyle("BioASSection", parent=base["Heading2"], fontName="Helvetica-Bold", fontSize=10, leading=12, textColor=colors.HexColor("#005B28"), spaceAfter=5),
        "small": ParagraphStyle("BioASSmall", parent=base["Normal"], fontName="Helvetica", fontSize=7, leading=9),
        "small_center": ParagraphStyle("BioASSmallCenter", parent=base["Normal"], fontName="Helvetica", fontSize=7, leading=9, alignment=TA_CENTER),
        "meta_label": ParagraphStyle("BioASMetaLabel", parent=base["Normal"], fontName="Helvetica", fontSize=7, leading=8, textColor=colors.HexColor("#333333")),
        "meta_value": ParagraphStyle("BioASMetaValue", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=8, leading=10, textColor=colors.black),
        "white": ParagraphStyle("BioASWhite", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=11, textColor=colors.white),
        "card_title": ParagraphStyle("BioASCardTitle", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=11, textColor=colors.HexColor("#005B28")),
        "card_text": ParagraphStyle("BioASCardText", parent=base["Normal"], fontName="Helvetica", fontSize=5.8, leading=6.8),
        "link": ParagraphStyle("BioASLink", parent=base["Normal"], fontName="Helvetica", fontSize=7, leading=9, textColor=colors.HexColor("#005DE8")),
    }


def _result_page(
    rows: list[dict[str, Any]],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo: Path | None,
    embrapa_logo: Path | None,
    styles: dict[str, ParagraphStyle],
    page_number: int,
    total_pages: int,
) -> list[Any]:
    flow: list[Any] = [
        _visual_header(solo_logo, embrapa_logo, styles),
        Spacer(1, 7),
        _metadata_panel(customer, styles),
        Spacer(1, 7),
        Paragraph(f"RESULTADOS BIOAS - ATIVIDADE BIOLOGICA E INDICES ({page_number}/{total_pages})", styles["section"]),
        _bioas_result_table(rows, styles),
        Spacer(1, 6),
        Paragraph("INDICADORES QUIMICOS", styles["section"]),
        _chemical_result_table(rows, styles),
        Spacer(1, 8),
        _function_and_legend_panel(styles),
        Spacer(1, 8),
        _soil_condition_panel(styles),
    ]
    return flow


def _validation_page(
    rows: list[dict[str, Any]],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo: Path | None,
    embrapa_logo: Path | None,
    signature: Path | None,
    styles: dict[str, ParagraphStyle],
    page_number: int,
    total_pages: int,
    include_info: bool,
) -> list[Any]:
    flow: list[Any] = [
        _visual_header(solo_logo, embrapa_logo, styles),
        Spacer(1, 8),
        _green_band("VALIDACAO DOS RESULTADOS", styles),
        Spacer(1, 8),
        _qr_validation_table(rows, styles),
    ]
    if include_info:
        flow.extend(
            [
                Spacer(1, 10),
                _validation_note(styles),
                Spacer(1, 8),
                _green_band("INFORMACOES IMPORTANTES", styles),
                Spacer(1, 8),
                _info_signature_panel(signature, styles),
                Spacer(1, 8),
                _footer_band(styles),
            ]
        )
    else:
        flow.append(Spacer(1, 4))
        flow.append(Paragraph(f"Validacao dos resultados - pagina {page_number}/{total_pages}", styles["small_center"]))
    return flow


def _visual_header(solo_logo: Path | None, embrapa_logo: Path | None, styles: dict[str, ParagraphStyle]) -> Table:
    title = Paragraph("Tecnologia BioAS", styles["title"])
    row = [
        _pdf_image_box(solo_logo, 185, 68),
        Paragraph("|", ParagraphStyle("HeaderDivider", fontSize=34, textColor=colors.HexColor("#0B5E2A"), alignment=TA_CENTER)),
        title,
        _pdf_image_box(embrapa_logo, 92, 52),
    ]
    table = Table([row], colWidths=[190, 20, 230, 92], rowHeights=[72])
    table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    return table


def _metadata_panel(customer: dict[str, Any], styles: dict[str, ParagraphStyle]) -> Table:
    municipio = clean_text(customer.get("municipio"))
    estado = clean_text(customer.get("estado"))
    municipio_estado = f"{municipio} - {estado}".strip(" -")
    cells = [
        _meta_cell("Proprietario:", customer.get("proprietario", ""), styles),
        _meta_cell("Estado:", estado, styles),
        _meta_cell("Solicitante:", customer.get("solicitante", "PARTICULAR"), styles),
        _meta_cell("Fazenda:", customer.get("fazenda", ""), styles),
        _meta_cell("Data de Entrada:", _date_display(customer.get("data_entrada")), styles),
        _meta_cell("CEP:", customer.get("cep", ""), styles),
        _meta_cell("Municipio:", municipio_estado, styles),
        _meta_cell("Data de Emissao:", _date_display(customer.get("data_emissao") or date.today().isoformat()), styles),
        _meta_cell("", "", styles),
    ]
    table = Table([cells[:3], cells[3:6], cells[6:9]], colWidths=[176, 176, 176], rowHeights=[34, 34, 34])
    table.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (-1, -1), 0.55, colors.HexColor("#D7DED7")),
                ("INNERGRID", (0, 0), (-1, -1), 0.2, colors.HexColor("#E8EEE8")),
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FBFDFB")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    return table


def _meta_cell(label: str, value: Any, styles: dict[str, ParagraphStyle]) -> list[Any]:
    return [Paragraph(label, styles["meta_label"]), Paragraph(clean_text(value) or "-", styles["meta_value"])]


def _bioas_result_table(rows: list[dict[str, Any]], styles: dict[str, ParagraphStyle]) -> Table:
    headers = [
        "Cod.<br/>Amostra",
        "Identificacao",
        "Arilsulfatase<br/><font size='5'>p-nitrofenol/kg de solo/h</font>",
        "Betaglicosidase<br/><font size='5'>p-nitrofenol/kg de solo/h</font>",
        "Materia<br/>Organica<br/><font size='5'>g/kg</font>",
        "Argila<br/><font size='5'>%</font>",
        "IQS<br/>Fertbio",
        "IQS<br/>Biologico",
        "IQS<br/>Quimico",
        "Ciclagem de<br/>Nutrientes - F1",
        "Armaz. de<br/>Nutrientes - F2",
        "Suprimento de<br/>Nutrientes - F3",
    ]
    data = [[Paragraph(header, styles["small_center"]) for header in headers]]
    color_levels: list[dict[int, Any]] = []
    for item in rows:
        data.append(
            [
                item.get("sample_code", ""),
                item.get("identification", ""),
                _report_value(item.get("aril") or item.get("arilsulfatase")),
                _report_value(item.get("beta") or item.get("beta_glicosidase")),
                _report_value(item.get("mos") or item.get("mos_source")),
                _report_value(item.get("argila") or item.get("argila_source")),
                _report_value(item.get("iqs_fertbio")),
                _report_value(item.get("iqs_biologico")),
                _report_value(item.get("iqs_quimico")),
                _report_value(item.get("ciclagem")),
                _report_value(item.get("armazenamento")),
                _report_value(item.get("suprimento")),
            ]
        )
        color_levels.append(
            {
                2: item.get("level_aril"),
                3: item.get("level_beta"),
                4: item.get("level_mos"),
                6: item.get("score_fertbio"),
                7: item.get("score_biologico"),
                8: item.get("score_quimico"),
                9: item.get("score_ciclagem"),
                10: item.get("score_armazenamento"),
                11: item.get("score_suprimento"),
            }
        )
    table = Table(data, colWidths=[42, 57, 57, 57, 46, 32, 36, 36, 36, 48, 48, 48], rowHeights=[32] + [18] * len(rows), repeatRows=1)
    _apply_main_table_style(table, color_levels)
    return table


def _chemical_result_table(rows: list[dict[str, Any]], styles: dict[str, ParagraphStyle]) -> Table:
    headers = [
        "Cod.<br/>Amostra",
        "Identificacao",
        "pH CaCl2",
        "Fosforo<br/>Mehlich (1)<br/><font size='5'>mg/dm3</font>",
        "Potassio<br/><font size='5'>mg/dm3</font>",
        "Calcio<br/><font size='5'>cmolc/dm3</font>",
        "Magnesio<br/><font size='5'>cmolc/dm3</font>",
        "Aluminio<br/><font size='5'>cmolc/dm3</font>",
        "Acidez Total<br/><font size='5'>cmolc/dm3</font>",
        "CTC<br/><font size='5'>cmolc/dm3</font>",
        "Sat. Bases<br/><font size='5'>%</font>",
        "Sat. Aluminio<br/><font size='5'>%</font>",
    ]
    data = [[Paragraph(header, styles["small_center"]) for header in headers]]
    for item in rows:
        data.append(
            [
                item.get("sample_code", ""),
                item.get("identification", ""),
                _report_value(item.get("ph_cacl2")),
                _report_value(item.get("p_mehlich")),
                _report_value(item.get("k")),
                _report_value(item.get("ca")),
                _report_value(item.get("mg")),
                _report_value(item.get("al")),
                _report_value(item.get("h_al")),
                _report_value(item.get("ctc")),
                _report_value(item.get("v")),
                _report_value(item.get("m")),
            ]
        )
    table = Table(data, colWidths=[42, 63, 40, 51, 41, 41, 41, 43, 47, 43, 45, 45], rowHeights=[30] + [18] * len(rows), repeatRows=1)
    _apply_main_table_style(table, [])
    return table


def _apply_main_table_style(table: Table, color_levels: list[dict[int, Any]]) -> None:
    style: list[tuple[Any, ...]] = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#006B2B")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 6.5),
        ("FONTSIZE", (0, 1), (-1, -1), 6.4),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7FAF7")]),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]
    for row_offset, levels in enumerate(color_levels, start=1):
        for col, level in levels.items():
            color = classification_color(level)
            if color:
                style.append(("BACKGROUND", (col, row_offset), (col, row_offset), colors.HexColor(f"#{color}")))
                if color in {"00843D", "C00000"}:
                    style.append(("TEXTCOLOR", (col, row_offset), (col, row_offset), colors.white))
    table.setStyle(TableStyle(style))


def _function_and_legend_panel(styles: dict[str, ParagraphStyle]) -> Table:
    cards = [
        _function_card("F1: Ciclar nutrientes", "Avalia a atividade biologica e os processos derivados dela, como a ciclagem de nutrientes e a formacao e decomposicao da materia organica do solo (MOS).", "#EAF6E7", styles),
        _function_card("F2: Armazenar nutrientes", "Quantifica o reservatorio de nutrientes do solo, relacionado a textura, qualidade das argilas e conteudo da MOS.", "#FFF4DB", styles),
        _function_card("F3: Suprir nutrientes", "Avalia a qualidade do conteudo do reservatorio de nutrientes, como acidez e capacidade de disponibilizar macronutrientes.", "#EAF4FF", styles),
        _legend_table(styles),
    ]
    table = Table([cards], colWidths=[132, 132, 132, 132])
    table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]))
    return table


def _function_card(title: str, text: str, bg: str, styles: dict[str, ParagraphStyle]) -> Table:
    table = Table([[Paragraph(title, styles["card_title"])], [Paragraph(text, styles["card_text"])]], colWidths=[126], rowHeights=[18, 48])
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(bg)), ("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E4D9")), ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    return table


def _legend_table(styles: dict[str, ParagraphStyle]) -> Table:
    data = [["LEGENDA - INDICES", ""], ["muito alto", "0,81 a 1"], ["alto", "0,61 a 0,80"], ["medio", "0,41 a 0,60"], ["baixo", "0,21 a 0,40"], ["muito baixo", "0 a 0,20"]]
    table = Table(data, colWidths=[70, 52])
    style = [
        ("SPAN", (0, 0), (1, 0)),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 6.5),
        ("GRID", (0, 0), (-1, -1), 0.2, colors.white),
        ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E4D9")),
    ]
    for idx, color in enumerate(["#00843D", "#92D050", "#FFD966", "#F4B183", "#C00000"], start=1):
        style.append(("BACKGROUND", (0, idx), (0, idx), colors.HexColor(color)))
        if color in {"#00843D", "#C00000"}:
            style.append(("TEXTCOLOR", (0, idx), (0, idx), colors.white))
    table.setStyle(TableStyle(style))
    return table


def _soil_condition_panel(styles: dict[str, ParagraphStyle]) -> Table:
    data = [
        ["CONDICAO DO SOLO", "LAUDO DA BioAS", "", "", "OBSERVACAO"],
        ["Solo doente/<br/>baixa qualidade", "", "", "", "Todas as tres funcoes em nivel baixo."],
        ["Solo em recuperacao<br/>(inicial)", "", "", "", "Correcao da fertilidade e boas praticas em implantacao."],
        ["Solo em recuperacao<br/>(intermediario)", "", "", "", "Fertilidade em melhoria e biologia em reativacao."],
        ["Solo em recuperacao<br/>(avancado)", "", "", "", "Atividade biologica elevada e estrutura em melhoria."],
        ["Solo saudavel/<br/>alta qualidade", "", "", "", "Funcoes em condicao otima."],
    ]
    data = [[Paragraph(str(cell), styles["small_center" if col < 4 else "small"]) for col, cell in enumerate(row)] for row in data]
    table = Table(data, colWidths=[150, 52, 52, 52, 222], rowHeights=[18, 24, 24, 24, 24, 24])
    style = [
        ("SPAN", (1, 0), (3, 0)),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#006B2B")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    gradient_rows = [
        ["#FF696A", "#FF696A", "#FF696A"],
        ["#F4B183", "#F4B183", "#FFD966"],
        ["#FFD966", "#FFD966", "#92D050"],
        ["#92D050", "#FFD966", "#92D050"],
        ["#00843D", "#00843D", "#00843D"],
    ]
    for row_idx, colors_row in enumerate(gradient_rows, start=1):
        for offset, color in enumerate(colors_row, start=1):
            style.append(("BACKGROUND", (offset, row_idx), (offset, row_idx), colors.HexColor(color)))
    table.setStyle(TableStyle(style))
    return table


def _green_band(title: str, styles: dict[str, ParagraphStyle]) -> Table:
    table = Table([[Paragraph(title, styles["white"])]], colWidths=[528], rowHeights=[30])
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#006B2B")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 14)]))
    return table


def _qr_validation_table(rows: list[dict[str, Any]], styles: dict[str, ParagraphStyle]) -> Table:
    data = [[Paragraph("Amostra", styles["card_title"]), Paragraph("Identificacao", styles["card_title"]), Paragraph("Link de Validacao", styles["card_title"]), Paragraph("QR Code", styles["card_title"])]]
    for item in rows:
        link = clean_text(item.get("validation_link"))
        link_flow = Paragraph(f"<u>{link}</u>", styles["link"]) if link else Paragraph("-", styles["small_center"])
        data.append([Paragraph(clean_text(item.get("sample_code")), styles["meta_value"]), Paragraph(clean_text(item.get("identification")), styles["small_center"]), link_flow, _qr_drawing(link or clean_text(item.get("sample_code")), 46)])
    table = Table(data, colWidths=[72, 120, 256, 80], rowHeights=[22] + [50] * len(rows))
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EFF7EF")), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")), ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return table


def _validation_note(styles: dict[str, ParagraphStyle]) -> Table:
    text = Paragraph("<b>Validacao online do laudo BioAS</b><br/>Acesse o link ou utilize o QR Code da amostra para validar este laudo. A validacao confirma a autenticidade e integridade do documento.", styles["small"])
    table = Table([[text]], colWidths=[528])
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F1F8F1")), ("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")), ("TOPPADDING", (0, 0), (-1, -1), 10), ("BOTTOMPADDING", (0, 0), (-1, -1), 10), ("LEFTPADDING", (0, 0), (-1, -1), 14)]))
    return table


def _info_signature_panel(signature: Path | None, styles: dict[str, ParagraphStyle]) -> Table:
    left = _important_info_panel(styles)
    right = Table([[_lab_data_panel(styles)], [_signature_panel(signature, styles)]], colWidths=[250])
    right.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    table = Table([[left, right]], colWidths=[268, 260])
    table.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return table


def _important_info_panel(styles: dict[str, ParagraphStyle]) -> Table:
    blocks = [
        ("Metodologia", "As analises foram realizadas conforme metodologias oficiais e validadas para a Tecnologia BioAS."),
        ("Amostragem", "A coleta de amostras deve seguir orientacoes tecnicas para garantir a representatividade dos resultados."),
        ("Interpretacao", "Os indices e funcoes sao interpretados em conjunto com as melhores praticas de manejo."),
        ("Validade", "Este laudo e valido para a amostra analisada e data de emissao."),
        ("Contato", "Em caso de duvidas, entre em contato com o laboratorio."),
    ]
    data = [[Paragraph(f"<b>{title}</b><br/>{text}", styles["small"]) ] for title, text in blocks]
    table = Table(data, colWidths=[258], rowHeights=[40] * len(blocks))
    table.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")), ("INNERGRID", (0, 0), (-1, -1), 0.2, colors.HexColor("#E5EAE5")), ("BACKGROUND", (0, 0), (-1, -1), colors.white), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 14)]))
    return table


def _lab_data_panel(styles: dict[str, ParagraphStyle]) -> Table:
    text = Paragraph("<b>DADOS DO LABORATORIO</b><br/>Laboratorio Solo & Companhia<br/>A Companhia Certa do Produtor Rural<br/><br/><b>Website:</b> www.soloecia.com.br<br/><b>E-mail:</b> comercial@soloecia.com.br<br/><b>Telefones:</b> (62) 3261-4562 / (62) 4018-4562 / (77) 99860-4562<br/><b>Unidades:</b> GOIANIA | BARREIRAS | LUIS EDUARDO MAGALHAES", styles["small"])
    table = Table([[text]], colWidths=[250], rowHeights=[106])
    table.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")), ("BACKGROUND", (0, 0), (-1, -1), colors.white), ("TOPPADDING", (0, 0), (-1, -1), 12), ("LEFTPADDING", (0, 0), (-1, -1), 16)]))
    return table


def _signature_panel(signature: Path | None, styles: dict[str, ParagraphStyle]) -> Table:
    image = _pdf_image_box(signature, 170, 48)
    data = [[Paragraph("<b>Responsavel Tecnica</b>", styles["card_title"])], [image], [Paragraph("Laercia Moura<br/>CREA-GO 8903/D", styles["small_center"])]]
    table = Table(data, colWidths=[250], rowHeights=[22, 52, 28])
    table.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#D6DED6")), ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BACKGROUND", (0, 0), (-1, -1), colors.white)]))
    return table


def _footer_band(styles: dict[str, ParagraphStyle]) -> Table:
    text = Paragraph("Laboratorio Solo & Companhia | (62) 3261-4562 | comercial@soloecia.com.br | www.soloecia.com.br | GOIANIA - BARREIRAS - LUIS EDUARDO MAGALHAES", styles["white"])
    table = Table([[text]], colWidths=[528], rowHeights=[34])
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#006B2B")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    return table


def _chunks(items: list[dict[str, Any]], size: int) -> list[list[dict[str, Any]]]:
    return [items[index : index + size] for index in range(0, len(items), size)] or [[]]


def _report_value(value: Any) -> str:
    if is_blank(value):
        return "-"
    number = to_float(value)
    if number is not None:
        return format_decimal(number, 2)
    return clean_text(value)


def _date_display(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return "-"
    try:
        year, month, day = text[:10].split("-")
        if len(year) == 4:
            return f"{day}/{month}/{year}"
    except ValueError:
        return text
    return text


def _pdf_image_box(path: Path | None, max_width: int, max_height: int):
    if not path:
        return ""
    try:
        from PIL import Image

        with Image.open(path) as image:
            width, height = image.size
        scale = min(max_width / width, max_height / height)
        return PdfImage(str(path), width=width * scale, height=height * scale)
    except Exception:
        return _pdf_image(path, max_width, max_height)


def _find_interpreted_header(rows: list[list[str]], config: dict[str, Any]) -> int | None:
    known = {normalize_text(alias) for aliases in config["interpreted_columns"].values() for alias in aliases}
    best_idx = None
    best_score = 0
    for idx, row in enumerate(rows[:25]):
        score = sum(1 for cell in row if normalize_text(cell) in known)
        if score > best_score:
            best_idx = idx
            best_score = score
    return best_idx if best_score >= 2 else None


def _merged_row(sample: dict[str, Any], interpreted_row: dict[str, Any], aliases: dict[str, list[str]]) -> dict[str, Any]:
    def get(field: str) -> Any:
        return pick_value(interpreted_row, aliases[field], "")

    return {
        **sample,
        "mos_source": sample.get("mos"),
        "argila_source": sample.get("argila"),
        "aril": get("aril"),
        "level_aril": get("level_aril"),
        "beta": get("beta"),
        "level_beta": get("level_beta"),
        "mos": get("mos") or sample.get("mos"),
        "level_mos": get("level_mos"),
        "argila": get("argila") or sample.get("argila"),
        "iqs_fertbio": get("iqs_fertbio"),
        "score_fertbio": get("score_fertbio"),
        "iqs_biologico": get("iqs_biologico"),
        "score_biologico": get("score_biologico"),
        "iqs_quimico": get("iqs_quimico"),
        "score_quimico": get("score_quimico"),
        "ciclagem": get("ciclagem"),
        "score_ciclagem": get("score_ciclagem"),
        "armazenamento": get("armazenamento"),
        "score_armazenamento": get("score_armazenamento"),
        "suprimento": get("suprimento"),
        "score_suprimento": get("score_suprimento"),
        "validation_link": get("validation_link"),
        "modelo": get("modelo"),
        "observacao": get("observacao"),
    }


def _sample_from_interpreted(interpreted_row: dict[str, Any], aliases: dict[str, list[str]]) -> dict[str, Any]:
    raw_sample_code = clean_text(pick_value(interpreted_row, aliases["sample_code"], ""))
    sample_code, parsed_identification = _split_interpreted_sample(raw_sample_code)
    identification = clean_text(pick_value(interpreted_row, aliases["identification"], "")) or parsed_identification
    return {
        "sample_code": sample_code,
        "identification": identification,
        "profundidade": "",
        "cultura": "",
        "arilsulfatase": None,
        "beta_glicosidase": None,
        "mos": None,
        "argila": None,
        "ph_cacl2": None,
        "p_mehlich": None,
        "k": None,
        "ca": None,
        "mg": None,
        "al": None,
        "h_al": None,
        "ctc": None,
        "v": None,
        "m": None,
    }


def _fill_customer_cells(ws, customer: dict[str, Any]) -> None:
    mapping = {
        "C6": "proprietario",
        "I6": "solicitante",
        "C7": "fazenda",
        "C8": "municipio",
        "H8": "estado",
        "K8": "cep",
        "C9": "data_entrada",
        "H9": "data_emissao",
    }
    for cell, key in mapping.items():
        if key in customer and not is_blank(customer[key]):
            ws[cell] = customer[key]


def _apply_report_colors(ws, row: int, item: dict[str, Any]) -> None:
    color_by_col = {
        3: item.get("level_aril"),
        4: item.get("level_beta"),
        5: item.get("level_mos"),
        7: item.get("score_fertbio") or item.get("iqs_fertbio"),
        8: item.get("score_biologico") or item.get("iqs_biologico"),
        9: item.get("score_quimico") or item.get("iqs_quimico"),
        10: item.get("score_ciclagem") or item.get("ciclagem"),
        11: item.get("score_armazenamento") or item.get("armazenamento"),
        12: item.get("score_suprimento") or item.get("suprimento"),
    }
    for col, level in color_by_col.items():
        color = classification_color(level)
        if color:
            fill_cell(ws.cell(row, col), color)


def classification_color(level: Any) -> str:
    normalized = normalize_text(level)
    if not normalized:
        return ""
    if "MUITO BAIXO" in normalized:
        return "C00000"
    if "MUITO ALTO" in normalized or "MUITO ELEVADO" in normalized:
        return "00843D"
    if "BAIXO" in normalized:
        return "F4B183"
    if "ALTO" in normalized or "ELEVADO" in normalized:
        return "92D050"
    if "MEDIO" in normalized:
        return "FFD966"
    return ""


def _fill_summary_sheet(ws, rows: list[dict[str, Any]]) -> None:
    start = 13
    slots = 5
    extra = max(0, len(rows) - slots)
    if extra:
        ws.insert_rows(start + slots, amount=extra)
        for row in range(start + slots, start + slots + extra):
            clone_row(ws, start + slots - 1, row, max_col=11)
    for idx, item in enumerate(rows):
        row = start + idx
        ws.cell(row, 1).value = item["sample_code"]
        ws.cell(row, 2).value = item["identification"]
        ws.cell(row, 3).value = item.get("cultura", "")
        ws.cell(row, 5).value = item.get("profundidade", "")
        ws.cell(row, 7).value = "Fert/BioAS"
        ws.cell(row, 9).value = item.get("validation_link", "")
    for row in range(start + len(rows), start + max(len(rows), slots)):
        clear_row_values(ws, row, max_col=11)


def _fill_qr_sheet(wb, rows: list[dict[str, Any]], qr_dir: str | Path) -> None:
    qr_dir = Path(qr_dir)
    qr_dir.mkdir(parents=True, exist_ok=True)
    if "QR Codes" in wb.sheetnames:
        wb.remove(wb["QR Codes"])
    ws = wb.create_sheet("QR Codes")
    ws["A1"] = "Amostra"
    ws["B1"] = "Identificação"
    ws["C1"] = "Link de validação"
    ws["D1"] = "QR Code"
    for idx, item in enumerate(rows, start=2):
        ws.cell(idx, 1).value = item["sample_code"]
        ws.cell(idx, 2).value = item["identification"]
        ws.cell(idx, 3).value = item.get("validation_link", "")
        png = _generate_qr_png(item.get("validation_link"), qr_dir / f"{normalize_text(item['sample_code']).replace(' ', '_')}.png")
        if png:
            image = ExcelImage(str(png))
            image.width = 90
            image.height = 90
            ws.add_image(image, f"D{idx}")
            ws.row_dimensions[idx].height = 70
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 16


def _generate_qr_png(link: Any, target: Path) -> Path | None:
    link_text = clean_text(link)
    if not link_text:
        return None
    try:
        import qrcode
    except ImportError:
        return None
    image = qrcode.make(link_text)
    image.save(target)
    return target


def _merge_customer(metadata: dict[str, Any], explicit: dict[str, Any]) -> dict[str, Any]:
    merged = dict(metadata)
    for key, value in explicit.items():
        if not is_blank(value):
            merged[key] = value
    return merged


def _output_template_field_map() -> dict[str, str]:
    return {
        "AMOSTRA": "sample_code",
        "ARIL": "aril",
        "NIVEL ARIL": "level_aril",
        "BETA": "beta",
        "NIVEL BETA": "level_beta",
        "MOS": "mos",
        "NIVEL MOS": "level_mos",
        "ARGILA": "argila",
        "IQS FERTBIO": "iqs_fertbio",
        "SCORE FERTBIO": "score_fertbio",
        "IQS BIOLOGICO": "iqs_biologico",
        "SCORE BIOLOGICO": "score_biologico",
        "IQS QUIMICO": "iqs_quimico",
        "SCORE QUIMICO": "score_quimico",
        "CICLAGEM NUTRIENTES": "ciclagem",
        "SCORE CICLAGEM": "score_ciclagem",
        "ARMAZ NUTRIENTES": "armazenamento",
        "SCORE ARMAZ": "score_armazenamento",
        "SUPRIMENTO NUTRIENTES": "suprimento",
        "SCORE SUPRIMENTO": "score_suprimento",
        "LINK VALIDACAO": "validation_link",
        "MODELO": "modelo",
        "OBS": "observacao",
    }


def _resolve_logo(path: str | Path | None, default_name: str) -> Path | None:
    if path and Path(path).exists():
        return Path(path)
    default = PROJECT_ROOT / "assets" / default_name
    return default if default.exists() else None


def _pdf_image(path: Path | None, width: int, height: int):
    if not path:
        return ""
    image = PdfImage(str(path), width=width, height=height)
    image.hAlign = "CENTER"
    return image


def _qr_drawing(link: str, size: int) -> Drawing:
    qr = QrCodeWidget(link)
    bounds = qr.getBounds()
    width = bounds[2] - bounds[0]
    height = bounds[3] - bounds[1]
    drawing = Drawing(size, size, transform=[size / width, 0, 0, size / height, 0, 0])
    drawing.add(qr)
    return drawing


def _styled_table(data: list[list[Any]], widths: list[int], header: bool = False) -> Table:
    table = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    style = [
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#9BBF9A")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
    ]
    if header:
        style.extend(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#3F7F3B")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ]
        )
    else:
        style.extend([("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E2F0D9")), ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold")])
    table.setStyle(TableStyle(style))
    return table
