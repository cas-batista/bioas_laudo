from __future__ import annotations

import base64
from datetime import date
from html import escape
from io import BytesIO
from pathlib import Path
from typing import Any

from reportlab.graphics import renderSVG
from reportlab.graphics.barcode.qr import QrCodeWidget
from reportlab.graphics.shapes import Drawing

from .config import PROJECT_ROOT
from .normalization import clean_text, format_decimal, is_blank, normalize_text, to_float


GREEN = "#006b2b"
DARK_GREEN = "#00451f"
LINE_GREEN = "#0b6a33"
BORDER = "#d5ded5"


def write_html_report(
    output_path: str | Path,
    rows: list[dict[str, Any]],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo_path: str | Path | None = None,
    embrapa_logo_path: str | Path | None = None,
    signature_path: str | Path | None = None,
) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    solo_logo = _image_data_uri(_resolve_asset(None, "logo_solo_mark.png") or _resolve_asset(solo_logo_path, "logo_solo_companhia_trim.png"))
    embrapa_logo = _image_data_uri(_resolve_asset(None, "logo_embrapa_seal.png") or _resolve_asset(embrapa_logo_path, "logo_tecnologia_embrapa_trim.png"))
    signature = _image_data_uri(_resolve_asset(signature_path, "assinatura_laercia_trim.png"))

    result_pages = []
    result_chunks = _chunks(rows, 5)
    for index, chunk in enumerate(result_chunks, start=1):
        result_pages.append(_result_page(chunk, customer, pedido_code, solo_logo, embrapa_logo, index, len(result_chunks)))

    validation_pages = []
    validation_chunks = _chunks(rows, 5)
    for index, chunk in enumerate(validation_chunks, start=1):
        validation_pages.append(
            _validation_page(
                chunk,
                customer,
                pedido_code,
                solo_logo,
                embrapa_logo,
                signature,
                index,
                len(validation_chunks),
                include_info=True,
            )
        )

    html = f"""<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Laudo BioAS {escape(clean_text(pedido_code))}</title>
  <style>
{_css()}
  </style>
</head>
<body>
  {"".join(result_pages)}
  {"".join(validation_pages)}
</body>
</html>
"""
    output.write_text(html, encoding="utf-8")
    return output


def _css() -> str:
    return f"""
@page {{
  size: A4;
  margin: 0;
}}

* {{
  box-sizing: border-box;
}}

html, body {{
  margin: 0;
  min-height: 100%;
}}

body {{
  background: #dfe6e0;
  color: #111;
  font-family: Arial, Helvetica, sans-serif;
  font-size: 11px;
  letter-spacing: 0;
  line-height: 1.25;
}}

.page {{
  position: relative;
  width: 210mm;
  height: 297mm;
  margin: 0 auto 10mm;
  padding: 7.5mm 9mm 8mm;
  overflow: hidden;
  background:
    radial-gradient(circle at 8% 7%, rgba(0, 107, 43, .045), transparent 28mm),
    radial-gradient(circle at 86% 83%, rgba(0, 107, 43, .035), transparent 35mm),
    #fff;
  border: 1px solid {LINE_GREEN};
  page-break-after: always;
}}

.page:last-child {{
  margin-bottom: 0;
}}

.validation-page {{
  padding-bottom: 27mm;
}}

.header {{
  display: grid;
  grid-template-columns: 84mm 1px 1fr 25mm;
  gap: 6mm;
  align-items: center;
  height: 24mm;
}}

.logo-solo {{
  display: grid;
  grid-template-columns: 18mm 1fr;
  gap: 4mm;
  align-items: center;
  color: {GREEN};
}}

.logo-solo img {{
  width: 18mm;
  max-height: 20mm;
  object-fit: contain;
  object-position: left center;
}}

.solo-lab {{
  color: #20b14b;
  font-size: 17px;
  letter-spacing: 8px;
  line-height: .9;
}}

.solo-main {{
  margin-top: 1mm;
  color: {GREEN};
  font-size: 22px;
  font-weight: 800;
  line-height: .9;
  white-space: nowrap;
}}

.header-subtitle {{
  margin-top: 1.4mm;
  color: {DARK_GREEN};
  font-size: 9.6px;
  font-weight: 700;
}}

.header-divider {{
  width: 1px;
  height: 20mm;
  background: {LINE_GREEN};
  opacity: .78;
}}

.brand-title {{
  color: {DARK_GREEN};
  font-size: 26px;
  font-weight: 800;
  line-height: 1;
  white-space: nowrap;
}}

.logo-embrapa {{
  display: flex;
  justify-content: flex-end;
}}

.logo-embrapa img {{
  width: 22mm;
  max-height: 22mm;
  object-fit: contain;
}}

.meta-card {{
  display: grid;
  grid-template-columns: 1.15fr .78fr 1.1fr;
  gap: 6mm;
  min-height: 32mm;
  margin-top: 4.2mm;
  padding: 3.4mm 5mm;
  border: 1px solid #ccd6cc;
  border-radius: 7px;
  background: rgba(255, 255, 255, .88);
}}

.meta-col {{
  display: grid;
  gap: 2.2mm;
  align-content: start;
}}

.meta-col + .meta-col {{
  border-left: 1px solid #d7ded7;
  padding-left: 7mm;
}}

.meta-item {{
  display: grid;
  grid-template-columns: 8.5mm 1fr;
  align-items: center;
  gap: 2.6mm;
  min-height: 7.1mm;
}}

.meta-icon,
.round-icon {{
  display: grid;
  place-items: center;
  color: {GREEN};
}}

.meta-icon svg,
.round-icon svg {{
  width: 7mm;
  height: 7mm;
  stroke: currentColor;
  stroke-width: 1.8;
  fill: none;
}}

.label {{
  color: #313131;
  font-size: 10.2px;
}}

.value {{
  margin-top: .3mm;
  color: #111;
  font-size: 10.8px;
  font-weight: 700;
}}

.section-title {{
  margin: 4.1mm 0 1.2mm;
  color: {GREEN};
  font-size: 12px;
  font-weight: 800;
  text-transform: uppercase;
}}

table {{
  width: 100%;
  border-collapse: separate;
  border-spacing: 0;
}}

.data-table {{
  overflow: hidden;
  border: 1px solid {BORDER};
  border-radius: 6px;
  background: #fff;
  table-layout: fixed;
}}

.data-table thead th {{
  height: 10.3mm;
  padding: 1mm .8mm;
  color: #fff;
  background: linear-gradient(90deg, #00682b, #004c22);
  border-right: 1px solid rgba(255, 255, 255, .24);
  font-size: 8.3px;
  font-weight: 800;
  text-align: center;
  vertical-align: middle;
}}

.data-table tbody td {{
  height: 5.45mm;
  padding: .75mm .9mm;
  border-top: 1px solid #e1e7e1;
  border-right: 1px solid #e1e7e1;
  background: rgba(255, 255, 255, .88);
  font-size: 8.8px;
  text-align: center;
  vertical-align: middle;
}}

.data-table tbody tr:nth-child(even) td {{
  background: rgba(248, 251, 248, .9);
}}

.data-table th:last-child,
.data-table td:last-child {{
  border-right: 0;
}}

.left {{
  text-align: left !important;
}}

.num {{
  font-variant-numeric: tabular-nums;
}}

.level-muito-alto {{
  background: linear-gradient(180deg, #00843d, #006d32) !important;
  color: #fff;
  font-weight: 800;
}}

.level-alto {{
  background: linear-gradient(180deg, #b9e56f, #8ed04d) !important;
  color: #14330c;
  font-weight: 800;
}}

.level-medio {{
  background: linear-gradient(180deg, #ffe783, #ffd653) !important;
  color: #4a3a00;
  font-weight: 800;
}}

.level-baixo {{
  background: linear-gradient(180deg, #ffc26d, #f2a142) !important;
  color: #4b2600;
  font-weight: 800;
}}

.level-muito-baixo {{
  background: linear-gradient(180deg, #ff696a, #f14445) !important;
  color: #fff;
  font-weight: 800;
}}

.function-row {{
  display: grid;
  grid-template-columns: 1fr 1fr 1fr 43mm;
  gap: 2mm;
  margin-top: 4.6mm;
  align-items: stretch;
}}

.function-card,
.legend-card,
.validation-note,
.info-card,
.lab-card,
.signature-card {{
  overflow: hidden;
  border: 1px solid {BORDER};
  border-radius: 7px;
  background: rgba(255,255,255,.88);
}}

.function-card {{
  display: grid;
  grid-template-columns: 18mm 1fr;
  gap: 2mm;
  min-height: 23mm;
  padding: 3mm 3mm;
}}

.function-card.f1 {{ background: linear-gradient(90deg, #edf8e9, #fff); }}
.function-card.f2 {{ background: linear-gradient(90deg, #fff5dc, #fff); }}
.function-card.f3 {{ background: linear-gradient(90deg, #eaf5ff, #fff); }}

.badge-icon {{
  display: grid;
  place-items: center;
  width: 13mm;
  height: 13mm;
  border: 1.5px solid currentColor;
  border-radius: 999px;
}}

.f1 .badge-icon {{ color: {GREEN}; }}
.f2 .badge-icon {{ color: #b87300; }}
.f3 .badge-icon {{ color: #0b5c99; }}

.badge-icon svg {{
  width: 9mm;
  height: 9mm;
  stroke: currentColor;
  stroke-width: 1.8;
  fill: none;
}}

.function-title {{
  color: {DARK_GREEN};
  font-size: 10.4px;
  font-weight: 800;
}}

.function-card.f2 .function-title {{ color: #9a5f00; }}
.function-card.f3 .function-title {{ color: #0b4f82; }}

.function-text {{
  margin-top: 1.2mm;
  font-size: 7.8px;
  line-height: 1.34;
}}

.legend-card {{
  padding: 1.8mm 2mm;
  background: rgba(255,255,255,.94);
}}

.legend-title {{
  margin-bottom: 1.4mm;
  font-size: 8.8px;
  font-weight: 800;
  text-align: center;
}}

.legend-row {{
  display: grid;
  grid-template-columns: 1fr 1fr;
  min-height: 3.65mm;
  overflow: hidden;
  border-radius: 3px;
  margin-top: .55mm;
  font-size: 8px;
}}

.legend-row span {{
  display: grid;
  place-items: center;
  padding: .5mm;
}}

.condition-table {{
  margin-top: 4.8mm;
  overflow: hidden;
  border: 1px solid {BORDER};
  border-radius: 6px;
  table-layout: fixed;
}}

.condition-table th {{
  height: 7.1mm;
  padding: .9mm;
  color: #fff;
  background: linear-gradient(90deg, #00682b, #004c22);
  border-right: 1px solid rgba(255,255,255,.35);
  font-size: 9px;
  text-transform: uppercase;
}}

.condition-table td {{
  height: 8.9mm;
  padding: .8mm 1.5mm;
  border-top: 1px solid #e0e5e0;
  border-right: 1px solid #e0e5e0;
  background: rgba(255,255,255,.86);
  font-size: 8.4px;
  vertical-align: middle;
}}

.condition-name {{
  display: grid;
  grid-template-columns: 10.5mm 1fr;
  gap: 2.4mm;
  align-items: center;
}}

.condition-icon {{
  display: grid;
  place-items: center;
  width: 9mm;
  height: 9mm;
  color: #fff;
  border-radius: 999px;
  font-size: 15px;
  font-weight: 800;
}}

.cond-red {{ background: #f14445; }}
.cond-orange {{ background: #f2a142; }}
.cond-yellow {{ background: #f4c02d; }}
.cond-lime {{ background: #91cf4e; }}
.cond-green {{ background: #007333; }}

.matrix-cell {{
  padding: 0 !important;
  background: #fff !important;
}}

.swatch {{
  width: 100%;
  height: 100%;
  min-height: 8.9mm;
}}

.validation-band {{
  display: grid;
  grid-template-columns: 12mm 1fr;
  gap: 5mm;
  align-items: center;
  min-height: 12mm;
  margin-top: 5mm;
  padding: 1.7mm 5mm;
  color: #fff;
  background: linear-gradient(90deg, #00682b, #004c22);
  border-radius: 7px;
  font-size: 17px;
  font-weight: 800;
  text-transform: uppercase;
}}

.validation-band svg {{
  width: 9mm;
  height: 9mm;
  stroke: currentColor;
  stroke-width: 1.8;
  fill: none;
}}

.qr-table {{
  margin-top: 3.4mm;
  overflow: hidden;
  border: 1px solid {BORDER};
  border-radius: 6px;
  table-layout: fixed;
}}

.qr-table th {{
  height: 9.2mm;
  color: {DARK_GREEN};
  background: #f2f7f2;
  border-right: 1px solid #d7dfd7;
  font-size: 11.6px;
  text-align: center;
}}

.qr-table td {{
  height: 18.4mm;
  padding: .6mm 1.4mm;
  border-top: 1px solid #dfe5df;
  border-right: 1px solid #dfe5df;
  font-size: 10.5px;
  text-align: center;
  vertical-align: middle;
}}

.qr-table a {{
  color: #005fff;
  font-size: 9.2px;
}}

.qr img,
.qr svg {{
  display: block;
  margin: 0 auto;
  background: #fff;
}}

.qr img {{
  width: 17mm;
  height: 17mm;
  image-rendering: pixelated;
}}

.qr svg {{
  width: 15.2mm;
  height: 15.2mm;
  padding: .9mm;
}}

.validation-note {{
  display: grid;
  grid-template-columns: 28mm 1fr;
  gap: 5mm;
  align-items: center;
  min-height: 18.5mm;
  margin-top: 3.4mm;
  padding: 2mm 7mm;
  background: linear-gradient(90deg, #f1f8f1, #fff);
}}

.validation-note .round-icon {{
  width: 14mm;
  height: 14mm;
  border: 1.6px solid {GREEN};
  border-radius: 999px;
  justify-self: center;
}}

.validation-note .round-icon svg {{
  width: 8.5mm;
  height: 8.5mm;
}}

.note-title {{
  color: {DARK_GREEN};
  font-size: 12px;
  font-weight: 800;
}}

.note-text {{
  margin-top: .6mm;
  font-size: 9.2px;
  line-height: 1.35;
}}

.info-band {{
  display: grid;
  grid-template-columns: 9mm 1fr;
  gap: 4mm;
  align-items: center;
  min-height: 10.5mm;
  margin-top: 4mm;
  padding: 1.6mm 5mm;
  color: #fff;
  background: linear-gradient(90deg, #00682b, #004c22);
  border-radius: 7px;
  font-size: 15.5px;
  font-weight: 800;
  text-transform: uppercase;
}}

.info-band svg {{
  width: 8mm;
  height: 8mm;
  stroke: currentColor;
  stroke-width: 1.9;
  fill: none;
}}

.info-grid {{
  display: grid;
  grid-template-columns: 1.08fr .92fr;
  gap: 4mm;
  margin-top: 3.3mm;
}}

.info-card {{
  display: grid;
  grid-template-columns: 16mm 1fr;
  gap: 3mm;
  align-items: center;
  min-height: 16.4mm;
  padding: 1.4mm 3mm;
  border-bottom: 0;
  border-radius: 0;
}}

.info-card:first-child {{
  border-top-left-radius: 7px;
  border-top-right-radius: 7px;
}}

.info-card:last-child {{
  border-bottom: 1px solid {BORDER};
  border-bottom-left-radius: 7px;
  border-bottom-right-radius: 7px;
}}

.info-icon {{
  display: grid;
  place-items: center;
  width: 12.5mm;
  height: 12.5mm;
  color: {GREEN};
  background: #eaf4e6;
  border-radius: 999px;
}}

.info-icon svg {{
  width: 7mm;
  height: 7mm;
  stroke: currentColor;
  stroke-width: 1.8;
  fill: none;
}}

.info-title,
.lab-title,
.signature-title {{
  color: {DARK_GREEN};
  font-size: 11.5px;
  font-weight: 800;
}}

.info-text,
.lab-item-text {{
  margin-top: .4mm;
  font-size: 7.8px;
  line-height: 1.22;
}}

.lab-card {{
  min-height: 54mm;
  padding: 3mm 4mm;
}}

.lab-items {{
  display: grid;
  gap: 1.55mm;
  margin-top: 2mm;
}}

.lab-item {{
  display: grid;
  grid-template-columns: 8.5mm 1fr;
  gap: 2mm;
  align-items: start;
}}

.lab-item-icon {{
  color: {GREEN};
}}

.lab-item-icon svg {{
  width: 5.3mm;
  height: 5.3mm;
  stroke: currentColor;
  stroke-width: 1.7;
  fill: none;
}}

.signature-card {{
  min-height: 25.5mm;
  margin-top: 2.4mm;
  padding: 1.8mm 4mm;
  text-align: center;
  font-size: 8.5px;
  line-height: 1.12;
}}

.signature-image {{
  display: flex;
  align-items: center;
  justify-content: center;
  height: 7.8mm;
  margin-top: .6mm;
}}

.signature-image img {{
  max-width: 43mm;
  max-height: 7.8mm;
  object-fit: contain;
}}

.signature-line {{
  width: 58mm;
  height: 1px;
  margin: .4mm auto .6mm;
  background: {GREEN};
}}

.signature-name {{
  font-size: 9px;
  font-weight: 800;
}}

.footer {{
  position: absolute;
  left: 0;
  right: 0;
  bottom: 0;
  display: grid;
  grid-template-columns: 48mm 31mm 45mm 37mm 1fr;
  min-height: 18mm;
  padding: 3mm 9mm;
  color: #fff;
  background: linear-gradient(90deg, #00682b, #00451f);
  font-size: 9.3px;
  align-items: center;
}}

.footer-cell {{
  min-height: 12mm;
  padding: 0 3mm;
  border-left: 1px solid rgba(255,255,255,.62);
}}

.footer-cell:first-child {{
  border-left: 0;
  padding-left: 0;
}}

.page-number {{
  position: absolute;
  right: 9mm;
  bottom: 4.2mm;
  color: rgba(255,255,255,.85);
  font-size: 8.5px;
  display: none;
}}

@media print {{
  body {{
    background: #fff;
  }}

  .page {{
    margin: 0;
    border-color: {LINE_GREEN};
    box-shadow: none;
  }}
}}
"""


def _result_page(
    rows: list[dict[str, Any]],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo: str,
    embrapa_logo: str,
    page_index: int,
    page_total: int,
) -> str:
    return f"""
<section class="page result-page">
  {_header(solo_logo, embrapa_logo)}
  {_metadata_card(customer)}
  <div class="section-title">Resultados BioAS - Atividade biológica e índices</div>
  {_bio_table(rows)}
  <div class="section-title">Indicadores químicos</div>
  {_chem_table(rows)}
  {_functions_legend()}
  {_soil_condition_table()}
  <div class="page-number">Resultados {page_index}/{page_total} - Pedido {escape(clean_text(pedido_code))}</div>
</section>
"""


def _validation_page(
    rows: list[dict[str, Any]],
    customer: dict[str, Any],
    pedido_code: str,
    solo_logo: str,
    embrapa_logo: str,
    signature: str,
    page_index: int,
    page_total: int,
    include_info: bool,
) -> str:
    info = ""
    if include_info:
        info = f"""
  <div class="info-band">{_icon("info")}<span>Informações importantes</span></div>
  <div class="info-grid">
    <div>{_important_info_cards()}</div>
    <div>
      {_lab_card()}
      {_signature_card(signature)}
    </div>
  </div>
  {_footer()}
"""

    return f"""
<section class="page validation-page">
  {_header(solo_logo, embrapa_logo, compact=True)}
  <div class="validation-band">{_icon("shield")}<span>Validação dos resultados</span></div>
  {_qr_table(rows)}
  {_validation_note()}
  {info}
  <div class="page-number">Validação {page_index}/{page_total} - Pedido {escape(clean_text(pedido_code))}</div>
</section>
"""


def _header(solo_logo: str, embrapa_logo: str, compact: bool = False) -> str:
    subtitle = '<div class="header-subtitle">A COMPANHIA CERTA DO PRODUTOR RURAL</div>' if compact else ""
    return f"""
  <header class="header">
    <div class="logo-solo">
      <img src="{solo_logo}" alt="Laboratório Solo e Companhia">
      <div>
        <div class="solo-lab">LABORATÓRIO</div>
        <div class="solo-main">SOLO &amp; COMPANHIA</div>
        {subtitle}
      </div>
    </div>
    <div class="header-divider"></div>
    <div class="brand-title">Tecnologia BioAS</div>
    <div class="logo-embrapa"><img src="{embrapa_logo}" alt="Tecnologia Embrapa"></div>
  </header>
"""


def _metadata_card(customer: dict[str, Any]) -> str:
    owner = _fallback(customer.get("proprietario"), "Joao da Silva")
    farm = _fallback(customer.get("fazenda"), "Boa Esperanca")
    city = _fallback(customer.get("municipio"), "Luis Eduardo Magalhaes - BA")
    state = _fallback(customer.get("estado"), "Bahia")
    entry = _date_display(customer.get("data_entrada") or "2026-06-11")
    emission = _date_display(customer.get("data_emissao") or date.today().isoformat())
    requester = _fallback(customer.get("solicitante"), "PARTICULAR")
    cep = _fallback(customer.get("cep"), "47850-000")
    return f"""
  <div class="meta-card">
    <div class="meta-col">
      {_meta_item("user", "Proprietário:", owner)}
      {_meta_item("farm", "Fazenda:", farm)}
      {_meta_item("pin", "Município:", city)}
    </div>
    <div class="meta-col">
      {_meta_item("map", "Estado:", state)}
      {_meta_item("calendar", "Data de Entrada:", entry)}
      {_meta_item("calendar", "Data de Emissão:", emission)}
    </div>
    <div class="meta-col">
      {_meta_item("user", "Solicitante:", requester)}
      {_meta_item("money", "CEP:", cep)}
    </div>
  </div>
"""


def _meta_item(icon: str, label: str, value: str) -> str:
    return f"""
      <div class="meta-item">
        <div class="meta-icon">{_icon(icon)}</div>
        <div><div class="label">{escape(label)}</div><div class="value">{escape(value)}</div></div>
      </div>
"""


def _bio_table(rows: list[dict[str, Any]]) -> str:
    headers = [
        ("Cod. Amostra", "15mm"),
        ("Identificação", "23mm"),
        ("Arilsulfatase<br><small>p-nitrofenol/kg solo/h</small>", "21mm"),
        ("Betaglicosidase<br><small>p-nitrofenol/kg solo/h</small>", "21mm"),
        ("Matéria<br>Orgânica<br><small>g/kg</small>", "13mm"),
        ("Argila<br><small>%</small>", "10mm"),
        ("IQS<br>Fertbio", "12mm"),
        ("IQS<br>Biologico", "12mm"),
        ("IQS<br>Quimico", "12mm"),
        ("Ciclagem de<br>Nutrientes - F1", "16mm"),
        ("Armaz. de<br>Nutrientes - F2", "16mm"),
        ("Suprimento de<br>Nutrientes - F3", "16mm"),
    ]
    body = []
    for item in _pad_rows(rows, 5):
        if not item:
            body.append("<tr>" + "".join('<td class="blank">&nbsp;</td>' for _ in headers) + "</tr>")
            continue
        cells = [
            _td(item.get("sample_code"), numeric=False),
            _td(item.get("identification"), "left", numeric=False),
            _td(_first_value(item, "aril", "arilsulfatase"), _level_class(item.get("level_aril"))),
            _td(_first_value(item, "beta", "beta_glicosidase"), _level_class(item.get("level_beta"))),
            _td(_first_value(item, "mos", "mos_source"), _level_class(item.get("level_mos"))),
            _td(_first_value(item, "argila", "argila_source")),
            _td(item.get("iqs_fertbio"), _level_class(item.get("score_fertbio") or item.get("iqs_fertbio"))),
            _td(item.get("iqs_biologico"), _level_class(item.get("score_biologico") or item.get("iqs_biologico"))),
            _td(item.get("iqs_quimico"), _level_class(item.get("score_quimico") or item.get("iqs_quimico"))),
            _td(item.get("ciclagem"), _level_class(item.get("score_ciclagem") or item.get("ciclagem"))),
            _td(item.get("armazenamento"), _level_class(item.get("score_armazenamento") or item.get("armazenamento"))),
            _td(item.get("suprimento"), _level_class(item.get("score_suprimento") or item.get("suprimento"))),
        ]
        body.append("<tr>" + "".join(cells) + "</tr>")
    return _table(headers, body, "data-table bio-table")


def _chem_table(rows: list[dict[str, Any]]) -> str:
    headers = [
        ("Cod. Amostra", "15mm"),
        ("Identificação", "23mm"),
        ("pH CaCl<sub>2</sub>", "13mm"),
        ("Fósforo<br>Mehlich (1)<br><small>mg/dm3</small>", "18mm"),
        ("Potássio<br><small>mg/dm3</small>", "14mm"),
        ("Cálcio<br><small>cmolc/dm3</small>", "14mm"),
        ("Magnésio<br><small>cmolc/dm3</small>", "15mm"),
        ("Alumínio<br><small>cmolc/dm3</small>", "15mm"),
        ("Acidez Total<br><small>cmolc/dm3</small>", "17mm"),
        ("CTC<br><small>cmolc/dm3</small>", "15mm"),
        ("Sat. Bases<br><small>%</small>", "14mm"),
        ("Sat. Alumínio<br><small>%</small>", "15mm"),
    ]
    body = []
    for item in _pad_rows(rows, 5):
        if not item:
            body.append("<tr>" + "".join('<td class="blank">&nbsp;</td>' for _ in headers) + "</tr>")
            continue
        cells = [
            _td(item.get("sample_code"), numeric=False),
            _td(item.get("identification"), "left", numeric=False),
            _td(item.get("ph_cacl2")),
            _td(item.get("p_mehlich")),
            _td(item.get("k")),
            _td(item.get("ca")),
            _td(item.get("mg")),
            _td(item.get("al")),
            _td(item.get("h_al")),
            _td(item.get("ctc")),
            _td(item.get("v")),
            _td(item.get("m")),
        ]
        body.append("<tr>" + "".join(cells) + "</tr>")
    return _table(headers, body, "data-table chem-table")


def _table(headers: list[tuple[str, str]], body: list[str], css_class: str) -> str:
    colgroup = "".join(f'<col style="width:{width}">' for _, width in headers)
    ths = "".join(f"<th>{title}</th>" for title, _ in headers)
    return f"""
  <table class="{css_class}">
    <colgroup>{colgroup}</colgroup>
    <thead><tr>{ths}</tr></thead>
    <tbody>{"".join(body)}</tbody>
  </table>
"""


def _td(value: Any, css_class: str = "", numeric: bool = True) -> str:
    text = _report_value(value, numeric=numeric)
    classes = "num" if numeric and to_float(text) is not None else ""
    if css_class:
        classes = f"{classes} {css_class}".strip()
    class_attr = f' class="{classes}"' if classes else ""
    return f"<td{class_attr}>{escape(text)}</td>"


def _functions_legend() -> str:
    return f"""
  <div class="function-row">
    {_function_card("f1", "F1: Ciclar nutrientes", "Avalia a atividade biológica e os processos derivados dela, como a ciclagem de nutrientes e a formação de MOS.", "cycle")}
    {_function_card("f2", "F2: Armazenar nutrientes", "Quantifica o reservatório de nutrientes do solo, relacionado à textura, qualidade das argilas e conteúdo da MOS.", "storage")}
    {_function_card("f3", "F3: Suprir nutrientes", "Avalia a qualidade do reservatório de nutrientes, como acidez e capacidade de disponibilizar macronutrientes.", "water")}
    {_legend()}
  </div>
"""


def _function_card(css: str, title: str, text: str, icon: str) -> str:
    return f"""
    <div class="function-card {css}">
      <div class="badge-icon">{_icon(icon)}</div>
      <div>
        <div class="function-title">{escape(title)}</div>
        <div class="function-text">{escape(text)}</div>
      </div>
    </div>
"""


def _legend() -> str:
    rows = [
        ("muito alto", "0,81 a 1", "level-muito-alto"),
        ("alto", "0,61 a 0,80", "level-alto"),
        ("médio", "0,41 a 0,60", "level-medio"),
        ("baixo", "0,21 a 0,40", "level-baixo"),
        ("muito baixo", "0 a 0,20", "level-muito-baixo"),
    ]
    body = "".join(f'<div class="legend-row"><span class="{css}">{label}</span><span>{scale}</span></div>' for label, scale, css in rows)
    return f"""
    <div class="legend-card">
      <div class="legend-title">LEGENDA - ÍNDICES (0 a 1)</div>
      {body}
    </div>
"""


def _soil_condition_table() -> str:
    rows = [
        ("!", "cond-red", "Solo doente/<br>baixa qualidade", ["level-muito-baixo", "level-muito-baixo", "level-muito-baixo"], "Solo degradado e improdutivo com todas as três funções em nível baixo."),
        ("↘", "cond-orange", "Solo em recuperação<br>(estágio inicial)", ["level-baixo", "level-baixo", "level-baixo"], "Solo degradado após correção da fertilidade e implementação de boas práticas de manejo."),
        ("✓", "cond-yellow", "Solo em recuperação<br>(estágio intermediário)", ["level-medio", "level-medio", "level-alto"], "Com a melhoria da fertilidade e boas práticas, ocorre a reativação da maquinaria biológica do solo."),
        ("◉", "cond-lime", "Solo em recuperação<br>(estágio avançado)", ["level-alto", "level-medio", "level-alto"], "Com o passar do tempo, o alto nível de atividade biológica se soma a melhorias estruturais do solo."),
        ("♥", "cond-green", "Solo saudável/<br>alta qualidade", ["level-muito-alto", "level-muito-alto", "level-muito-alto"], "O solo atinge seu mais alto nível de saúde/qualidade, apresentando as funções em condição ótima."),
    ]
    trs = []
    for icon, icon_class, name, levels, observation in rows:
        swatches = "".join(f'<td class="matrix-cell"><div class="swatch {level}"></div></td>' for level in levels)
        trs.append(
            f"""<tr>
        <td><div class="condition-name"><span class="condition-icon {icon_class}">{icon}</span><span>{name}</span></div></td>
        {swatches}
        <td>{escape(observation)}</td>
      </tr>"""
        )
    return f"""
  <table class="condition-table">
    <colgroup><col style="width:58mm"><col style="width:20mm"><col style="width:20mm"><col style="width:20mm"><col></colgroup>
    <thead><tr><th>Condição do solo</th><th colspan="3">Laudo da BioAS<br><span style="font-size:8px">F1 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; F2 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; F3</span></th><th>Observação</th></tr></thead>
    <tbody>{"".join(trs)}</tbody>
  </table>
"""


def _qr_table(rows: list[dict[str, Any]]) -> str:
    body = []
    for item in _pad_rows(rows, 5):
        if not item:
            body.append("<tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>")
            continue
        code = clean_text(item.get("sample_code"))
        identification = clean_text(item.get("identification"))
        link = clean_text(item.get("validation_link")) or f"https://bios.com.br/validar/{code.replace('/', '-')}"
        body.append(
            f"""<tr>
      <td><strong>{escape(code)}</strong></td>
      <td>{escape(identification)}</td>
      <td><a href="{escape(link)}">{escape(link)}</a></td>
      <td class="qr">{_qr_code(link)}</td>
    </tr>"""
        )
    return f"""
  <table class="qr-table">
    <colgroup><col style="width:37mm"><col style="width:48mm"><col><col style="width:49mm"></colgroup>
    <thead><tr><th>Amostra</th><th>Identificação</th><th>Link de Validação</th><th>QR Code</th></tr></thead>
    <tbody>{"".join(body)}</tbody>
  </table>
"""


def _validation_note() -> str:
    return f"""
  <div class="validation-note">
    <div class="round-icon">{_icon("monitor")}</div>
    <div>
      <div class="note-title">Validação online do laudo BioAS</div>
      <div class="note-text">Acesse o link ou utilize o QR Code da amostra para validar este laudo diretamente no sistema. A validação confirma a autenticidade e a integridade do documento.</div>
    </div>
  </div>
"""


def _important_info_cards() -> str:
    cards = [
        ("flask", "Metodologia", "As análises foram realizadas conforme metodologias oficiais e validadas para a Tecnologia BioAS. Os métodos adotados seguem padrões reconhecidos nacional e internacionalmente."),
        ("shovel", "Amostragem", "A coleta deve seguir orientações técnicas para garantir a representatividade dos resultados."),
        ("chart", "Interpretação", "Os índices e funções são indicativos e devem ser interpretados em conjunto com o histórico da área, cultura e objetivos produtivos."),
        ("calendar", "Validade", "Este laudo é válido apenas para a amostra analisada e para a data de emissão."),
        ("headset", "Contato", "Nossa equipe técnica está à disposição para auxiliar na interpretação dos resultados e recomendações de manejo."),
    ]
    return "".join(
        f"""
      <div class="info-card">
        <div class="info-icon">{_icon(icon)}</div>
        <div><div class="info-title">{escape(title)}</div><div class="info-text">{escape(text)}</div></div>
      </div>"""
        for icon, title, text in cards
    )


def _lab_card() -> str:
    return f"""
  <div class="lab-card">
    <div class="lab-title">DADOS DO LABORATÓRIO</div>
    <div class="lab-items">
      {_lab_item("building", "<strong>Laboratório Solo & Companhia</strong><br>A Companhia Certa do Produtor Rural")}
      {_lab_item("pin", "<strong>Endereço:</strong> Av. Castelo Branco n. 2349, esquina com a Rua Pouso Alto,<br>Setor Coimbra, CEP: 74.530-015")}
      {_lab_item("globe", "<strong>Instagram:</strong> @soloecia<br><strong>Website:</strong> www.soloecia.com.br")}
      {_lab_item("mail", "<strong>E-mail:</strong> comercial@soloecia.com.br")}
      {_lab_item("phone", "<strong>Telefones:</strong> (62) 3261-4562 / (62) 4018-4562 / (77) 99860-4562")}
      {_lab_item("city", "<strong>Unidades:</strong> GOIÂNIA | BARREIRAS | LUÍS EDUARDO MAGALHÃES")}
    </div>
  </div>
"""


def _lab_item(icon: str, html: str) -> str:
    return f"""
      <div class="lab-item">
        <div class="lab-item-icon">{_icon(icon)}</div>
        <div class="lab-item-text">{html}</div>
      </div>"""


def _signature_card(signature: str) -> str:
    image = f'<img src="{signature}" alt="Assinatura Laercia Moura">' if signature else ""
    return f"""
  <div class="signature-card">
    <div class="signature-title">Responsável Técnica</div>
    <div class="signature-image">{image}</div>
    <div class="signature-line"></div>
    <div class="signature-name">Laercia Moura</div>
    <div>CREA-GO 8903/D</div>
  </div>
"""


def _footer() -> str:
    return """
  <footer class="footer">
    <div class="footer-cell"><strong>Laboratório Solo & Companhia</strong><br>A Companhia Certa do Produtor Rural</div>
    <div class="footer-cell">(62) 3261-4562<br>(62) 4018-4562<br>(77) 99860-4562</div>
    <div class="footer-cell">comercial@soloecia.com.br</div>
    <div class="footer-cell">www.soloecia.com.br</div>
    <div class="footer-cell"><strong>NOSSAS UNIDADES</strong><br>GOIÂNIA | BARREIRAS | LUÍS EDUARDO MAGALHÃES</div>
  </footer>
"""


def _icon(name: str) -> str:
    icons = {
        "user": '<svg viewBox="0 0 24 24"><path d="M20 21a8 8 0 0 0-16 0"/><circle cx="12" cy="7" r="4"/></svg>',
        "farm": '<svg viewBox="0 0 24 24"><path d="M3 21h18"/><path d="M5 21V10l7-5 7 5v11"/><path d="M9 21v-6h6v6"/><path d="M5 13h14"/></svg>',
        "pin": '<svg viewBox="0 0 24 24"><path d="M12 21s7-6.2 7-12A7 7 0 0 0 5 9c0 5.8 7 12 7 12Z"/><circle cx="12" cy="9" r="2.5"/></svg>',
        "map": '<svg viewBox="0 0 24 24"><path d="m9 18-6 3V6l6-3 6 3 6-3v15l-6 3-6-3Z"/><path d="M9 3v15"/><path d="M15 6v15"/></svg>',
        "calendar": '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M16 3v4M8 3v4M3 10h18"/><path d="M8 14h.01M12 14h.01M16 14h.01M8 18h.01M12 18h.01"/></svg>',
        "money": '<svg viewBox="0 0 24 24"><rect x="3" y="6" width="18" height="12" rx="2"/><circle cx="12" cy="12" r="3"/><path d="M6 9v6M18 9v6"/></svg>',
        "cycle": '<svg viewBox="0 0 24 24"><path d="M7 7a7 7 0 0 1 11 2l2 .5"/><path d="m18 4 .3 5.5L13 9"/><path d="M17 17a7 7 0 0 1-11-2l-2-.5"/><path d="m6 20-.3-5.5L11 15"/><path d="M12 8c-2 2-2 6 0 8 2-2 2-6 0-8Z"/></svg>',
        "storage": '<svg viewBox="0 0 24 24"><path d="M7 21V7l5-4 5 4v14"/><path d="M5 21h14"/><path d="M9 10h6M9 14h6M9 18h6"/></svg>',
        "water": '<svg viewBox="0 0 24 24"><path d="M12 3s6 6.2 6 10a6 6 0 0 1-12 0c0-3.8 6-10 6-10Z"/><path d="M8 17h8"/><path d="M12 17v5"/><path d="M5 22h14"/></svg>',
        "shield": '<svg viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z"/><path d="m9 12 2 2 4-5"/></svg>',
        "monitor": '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="13" rx="2"/><path d="M8 21h8M12 18v3"/><path d="m10 11 1.5 1.5L15 9"/></svg>',
        "info": '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/></svg>',
        "flask": '<svg viewBox="0 0 24 24"><path d="M9 3h6"/><path d="M10 3v6l-5 9a2 2 0 0 0 2 3h10a2 2 0 0 0 2-3l-5-9V3"/><path d="M8 15h8"/><circle cx="11" cy="18" r=".5"/><circle cx="14" cy="17" r=".5"/></svg>',
        "shovel": '<svg viewBox="0 0 24 24"><path d="M14 4 20 10"/><path d="m14 4-9 9 6 6 9-9"/><path d="M5 21c4-4 8-4 12 0"/></svg>',
        "chart": '<svg viewBox="0 0 24 24"><path d="M4 19h16"/><path d="M7 16V9M12 16V5M17 16v-7"/><path d="m15 6 2-2 2 2"/></svg>',
        "headset": '<svg viewBox="0 0 24 24"><path d="M4 13a8 8 0 0 1 16 0"/><path d="M4 13v4a2 2 0 0 0 2 2h2v-6H6a2 2 0 0 0-2 2"/><path d="M20 13v4a2 2 0 0 1-2 2h-2v-6h2a2 2 0 0 1 2 2"/><path d="M16 19c0 1.2-1.8 2-4 2"/></svg>',
        "building": '<svg viewBox="0 0 24 24"><path d="M4 21h16"/><path d="M6 21V8l6-5 6 5v13"/><path d="M9 21v-6h6v6"/><path d="M9 10h.01M12 10h.01M15 10h.01"/></svg>',
        "globe": '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M2 12h20"/><path d="M12 2a15 15 0 0 1 0 20"/><path d="M12 2a15 15 0 0 0 0 20"/></svg>',
        "mail": '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/></svg>',
        "phone": '<svg viewBox="0 0 24 24"><path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1.9.3 1.8.7 2.6a2 2 0 0 1-.5 2.1L8 9.7a16 16 0 0 0 6.3 6.3l1.3-1.3a2 2 0 0 1 2.1-.5c.8.3 1.7.6 2.6.7a2 2 0 0 1 1.7 2Z"/></svg>',
        "city": '<svg viewBox="0 0 24 24"><path d="M3 21h18"/><path d="M5 21V5h7v16"/><path d="M12 21V9h7v12"/><path d="M8 8h1M8 12h1M8 16h1M15 12h1M15 16h1"/></svg>',
    }
    return icons.get(name, "")


def _chunks(items: list[dict[str, Any]], size: int) -> list[list[dict[str, Any]]]:
    return [items[index : index + size] for index in range(0, len(items), size)] or [[]]


def _pad_rows(rows: list[dict[str, Any]], count: int) -> list[dict[str, Any] | None]:
    padded: list[dict[str, Any] | None] = list(rows[:count])
    padded.extend([None] * max(0, count - len(padded)))
    return padded


def _first_value(item: dict[str, Any], *keys: str) -> Any:
    for key in keys:
        value = item.get(key)
        if not is_blank(value):
            return value
    return ""


def _report_value(value: Any, numeric: bool = True) -> str:
    if is_blank(value):
        return "-"
    if numeric:
        number = to_float(value)
        if number is not None:
            return format_decimal(number, 2)
    return clean_text(value)


def _level_class(level: Any) -> str:
    normalized = normalize_text(level)
    if not normalized:
        return ""
    if "MUITO BAIXO" in normalized:
        return "level-muito-baixo"
    if "MUITO ALTO" in normalized or "MUITO ELEVADO" in normalized:
        return "level-muito-alto"
    if "BAIXO" in normalized:
        return "level-baixo"
    if "ALTO" in normalized or "ELEVADO" in normalized:
        return "level-alto"
    if "MEDIO" in normalized:
        return "level-medio"
    number = to_float(level)
    if number is None:
        return ""
    if number <= 0.20:
        return "level-muito-baixo"
    if number <= 0.40:
        return "level-baixo"
    if number <= 0.60:
        return "level-medio"
    if number <= 0.80:
        return "level-alto"
    return "level-muito-alto"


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


def _fallback(value: Any, default: str) -> str:
    text = clean_text(value)
    return text or default


def _resolve_asset(path: str | Path | None, default_name: str) -> Path | None:
    if path and Path(path).exists():
        return Path(path)
    default = PROJECT_ROOT / "assets" / default_name
    return default if default.exists() else None


def _image_data_uri(path: Path | None) -> str:
    if not path or not path.exists():
        return ""
    suffix = path.suffix.lower()
    mime = "image/png"
    if suffix in {".jpg", ".jpeg"}:
        mime = "image/jpeg"
    elif suffix == ".svg":
        mime = "image/svg+xml"
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{encoded}"


def _qr_code(link: str) -> str:
    try:
        import qrcode
        from qrcode.constants import ERROR_CORRECT_L
    except Exception:
        return _qr_svg(link)

    qr = qrcode.QRCode(version=None, error_correction=ERROR_CORRECT_L, box_size=12, border=4)
    qr.add_data(link)
    qr.make(fit=True)
    image = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    buffer = BytesIO()
    image.save(buffer, format="PNG", optimize=True)
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return f'<img src="data:image/png;base64,{encoded}" alt="QR Code de validação">'


def _qr_svg(link: str) -> str:
    qr = QrCodeWidget(link)
    bounds = qr.getBounds()
    width = bounds[2] - bounds[0]
    height = bounds[3] - bounds[1]
    size = 72
    drawing = Drawing(size, size, transform=[size / width, 0, 0, size / height, 0, 0])
    drawing.add(qr)
    svg = renderSVG.drawToString(drawing)
    if isinstance(svg, bytes):
        svg = svg.decode("utf-8")
    start = svg.find("<svg")
    if start >= 0:
        svg = svg[start:]
    return svg.replace("\n", "")
