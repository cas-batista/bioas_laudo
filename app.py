from __future__ import annotations

import tempfile
from pathlib import Path

import streamlit as st

from bioas_automation.bioas_input import generate_bioas_input
from bioas_automation.report import generate_report


st.set_page_config(page_title="Solo & Companhia - BioAS", layout="wide")
st.title("Solo & Companhia - Automação BioAS/FERTBIO")

output_dir = Path(st.sidebar.text_input("Pasta de saída", "outputs/run_bioas")).resolve()
config_path = st.sidebar.text_input("Configuração JSON", "")

tab1, tab2 = st.tabs(["Gerar CSV BioAS", "Gerar Laudo"])


def save_upload(uploaded_file, suffix: str) -> Path | None:
    if uploaded_file is None:
        return None
    target = Path(tempfile.mkdtemp()) / f"upload{suffix}"
    target.write_bytes(uploaded_file.getvalue())
    return target


with tab1:
    st.subheader("Fase 1 - XLSX e CSV de entrada")
    lab_file = st.file_uploader("Resultados laboratoriais", type=["csv", "xlsx", "xlsm"], key="lab1")
    template_file = st.file_uploader("Template_entrada_dados.xlsx", type=["xlsx", "xlsm"], key="template1")
    enzymes_file = st.file_uploader("Enzimas (opcional)", type=["csv", "xlsx", "xlsm"], key="enz1")
    pedido = st.text_input("Código do pedido", key="pedido1")
    if st.button("Gerar entrada BioAS"):
        if not lab_file or not template_file:
            st.error("Carregue a planilha de resultados e o template de entrada.")
        else:
            lab_path = save_upload(lab_file, Path(lab_file.name).suffix)
            template_path = save_upload(template_file, Path(template_file.name).suffix)
            enzymes_path = save_upload(enzymes_file, Path(enzymes_file.name).suffix) if enzymes_file else None
            result = generate_bioas_input(
                lab_path=lab_path,
                template_path=template_path,
                output_dir=output_dir,
                config_path=config_path or None,
                enzymes_path=enzymes_path,
                pedido_code=pedido or None,
            )
            st.success(f"{result.sample_count} amostra(s) processada(s).")
            st.write("XLSX:", str(result.xlsx_path))
            st.write("CSV:", str(result.csv_path))
            if result.validation_issues:
                st.warning("Há pendências de validação.")
                st.dataframe(result.validation_issues, use_container_width=True)

with tab2:
    st.subheader("Fase 2 - Laudo final")
    lab_file = st.file_uploader("Resultados laboratoriais originais", type=["csv", "xlsx", "xlsm"], key="lab2")
    interpreted_file = st.file_uploader("CSV interpretado da Embrapa", type=["csv", "xlsx", "xlsm"], key="interp2")
    output_template = st.file_uploader("Template_saida_dados_v1400_5s.xlsx", type=["xlsx", "xlsm"], key="output_template2")
    report_template = st.file_uploader("MODELO LAUDO BIOAS.xlsx", type=["xlsx", "xlsm"], key="report2")
    enzymes_file = st.file_uploader("Enzimas (opcional)", type=["csv", "xlsx", "xlsm"], key="enz2")
    solo_logo = st.file_uploader("Logo Solo & Companhia (opcional)", type=["png"], key="solo_logo2")
    embrapa_logo = st.file_uploader("Logo Tecnologia BioAS/Embrapa (opcional)", type=["png"], key="embrapa_logo2")
    signature = st.file_uploader("Assinatura responsável técnica (opcional)", type=["png"], key="signature2")

    col1, col2, col3 = st.columns(3)
    with col1:
        proprietario = st.text_input("Proprietário")
        fazenda = st.text_input("Fazenda")
        municipio = st.text_input("Município")
    with col2:
        estado = st.text_input("Estado")
        cep = st.text_input("CEP")
        solicitante = st.text_input("Solicitante", "PARTICULAR")
    with col3:
        data_entrada = st.text_input("Data de entrada")
        data_emissao = st.text_input("Data de emissão")
        pedido = st.text_input("Código do pedido", key="pedido2")

    if st.button("Gerar laudo"):
        if not lab_file or not report_template:
            st.error("Carregue os resultados laboratoriais originais e o modelo de laudo.")
        elif interpreted_file and lab_file.name == interpreted_file.name and lab_file.getvalue() == interpreted_file.getvalue():
            st.error("Use a planilha laboratorial original no primeiro campo e o CSV interpretado da Embrapa no segundo.")
        else:
            lab_path = save_upload(lab_file, Path(lab_file.name).suffix)
            interpreted_path = save_upload(interpreted_file, Path(interpreted_file.name).suffix) if interpreted_file else None
            output_template_path = save_upload(output_template, Path(output_template.name).suffix) if output_template else None
            report_template_path = save_upload(report_template, Path(report_template.name).suffix)
            enzymes_path = save_upload(enzymes_file, Path(enzymes_file.name).suffix) if enzymes_file else None
            solo_logo_path = save_upload(solo_logo, Path(solo_logo.name).suffix) if solo_logo else None
            embrapa_logo_path = save_upload(embrapa_logo, Path(embrapa_logo.name).suffix) if embrapa_logo else None
            signature_path = save_upload(signature, Path(signature.name).suffix) if signature else None
            result = generate_report(
                lab_path=lab_path,
                interpreted_path=interpreted_path,
                report_template_path=report_template_path,
                output_dir=output_dir,
                config_path=config_path or None,
                enzymes_path=enzymes_path,
                output_template_path=output_template_path,
                pedido_code=pedido or None,
                customer={
                    "proprietario": proprietario,
                    "fazenda": fazenda,
                    "municipio": municipio,
                    "estado": estado,
                    "cep": cep,
                    "solicitante": solicitante,
                    "data_entrada": data_entrada,
                    "data_emissao": data_emissao,
                },
                solo_logo_path=solo_logo_path,
                embrapa_logo_path=embrapa_logo_path,
                signature_path=signature_path,
            )
            st.success(f"{result.sample_count} amostra(s) no laudo.")
            st.write("XLSX:", str(result.xlsx_path))
            st.write("PDF:", str(result.pdf_path))
            st.write("HTML:", str(result.html_path))
            if result.output_xlsx_path:
                st.write("Saída interpretada:", str(result.output_xlsx_path))
