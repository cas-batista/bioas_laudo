from __future__ import annotations

import argparse
import json
from pathlib import Path

from .bioas_input import generate_bioas_input
from .report import generate_report


def main() -> None:
    parser = argparse.ArgumentParser(description="Automação local BioAS/FERTBIO")
    sub = parser.add_subparsers(dest="command", required=True)

    phase1 = sub.add_parser("phase1", help="Gerar XLSX e CSV de entrada BioAS")
    phase1.add_argument("--lab", required=True, help="Planilha/CSV de resultados laboratoriais")
    phase1.add_argument("--template", required=True, help="Template de entrada BioAS/FERTBIO em XLSX")
    phase1.add_argument("--enzymes", help="CSV/XLSX opcional com Arilsulfatase e Beta-glicosidase")
    phase1.add_argument("--out", required=True, help="Pasta de saída")
    phase1.add_argument("--pedido", help="Código do pedido")
    phase1.add_argument("--config", help="Arquivo JSON de mapeamento")
    phase1.add_argument("--lab-sheet", help="Aba da planilha de resultados, se o arquivo for XLSX")

    phase2 = sub.add_parser("phase2", help="Importar CSV interpretado e gerar laudo")
    phase2.add_argument("--lab", required=True, help="Planilha/CSV de resultados laboratoriais")
    phase2.add_argument("--interpreted", help="CSV/XLSX interpretado baixado da Embrapa")
    phase2.add_argument("--report-template", required=True, help="Modelo de laudo final em XLSX")
    phase2.add_argument("--output-template", help="Template_saida_dados_v1400_5s.xlsx")
    phase2.add_argument("--enzymes", help="CSV/XLSX opcional com enzimas")
    phase2.add_argument("--out", required=True, help="Pasta de saída")
    phase2.add_argument("--pedido", help="Código do pedido")
    phase2.add_argument("--config", help="Arquivo JSON de mapeamento")
    phase2.add_argument("--proprietario", default="")
    phase2.add_argument("--fazenda", default="")
    phase2.add_argument("--municipio", default="")
    phase2.add_argument("--estado", default="")
    phase2.add_argument("--cep", default="")
    phase2.add_argument("--solicitante", default="")
    phase2.add_argument("--data-entrada", default="")
    phase2.add_argument("--data-emissao", default="")
    phase2.add_argument("--solo-logo", help="Logo Solo & Companhia em PNG")
    phase2.add_argument("--embrapa-logo", help="Logo Tecnologia BioAS/Embrapa em PNG")
    phase2.add_argument("--signature", help="Assinatura da responsavel tecnica em PNG")

    args = parser.parse_args()
    if args.command == "phase1":
        result = generate_bioas_input(
            lab_path=args.lab,
            template_path=args.template,
            output_dir=args.out,
            config_path=args.config,
            enzymes_path=args.enzymes,
            pedido_code=args.pedido,
            lab_sheet=args.lab_sheet,
        )
        print(
            json.dumps(
                {
                    "xlsx": str(result.xlsx_path),
                    "csv": str(result.csv_path),
                    "log": str(result.log_path),
                    "sample_count": result.sample_count,
                    "validation_issues": result.validation_issues,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    customer = {
        "proprietario": args.proprietario,
        "fazenda": args.fazenda,
        "municipio": args.municipio,
        "estado": args.estado,
        "cep": args.cep,
        "solicitante": args.solicitante,
        "data_entrada": args.data_entrada,
        "data_emissao": args.data_emissao,
    }
    result = generate_report(
        lab_path=args.lab,
        interpreted_path=args.interpreted,
        report_template_path=args.report_template,
        output_dir=args.out,
        config_path=args.config,
        enzymes_path=args.enzymes,
        output_template_path=args.output_template,
        pedido_code=args.pedido,
        customer=customer,
        solo_logo_path=args.solo_logo,
        embrapa_logo_path=args.embrapa_logo,
        signature_path=args.signature,
    )
    print(
        json.dumps(
            {
                "xlsx": str(result.xlsx_path),
                "pdf": str(result.pdf_path),
                "html": str(result.html_path),
                "saida_interpretada": str(result.output_xlsx_path) if result.output_xlsx_path else "",
                "qrcodes": str(result.qr_dir),
                "log": str(result.log_path),
                "sample_count": result.sample_count,
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
