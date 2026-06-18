# MVP BioAS/FERTBIO - Solo & Companhia

Automacao local em Python para gerar o CSV de entrada BioAS/FERTBIO, importar o CSV interpretado da Embrapa, preencher o template de saida, montar o modelo de laudo e gerar HTML/PDF A4 com o visual das referencias.

## Arquivos Reais Analisados

- `Template_entrada_dados.xlsx`: template oficial de entrada, aba `Pedido`, BioAS v1400.8s.
- `Template_saida_dados_v1400_5s.xlsx`: template oficial de saida, aba `Resultados`, BioAS v1400.5s.
- `amostras_pedido_4567.xlsx`: planilha laboratorial com metadados no topo, cabecalho real na linha 7 e unidades na linha 8.
- `PEDIDO 2026_0005.csv`: CSV de entrada ja aceito pelo BioAS, com 40 amostras.
- `2026_0005_resultado (1).csv`: CSV interpretado da Embrapa, com 40 amostras.
- `MODELO LAUDO BIOAS.xlsx` e `MODELO LAUDO BIOAS.pdf`: modelo editavel e referencia visual do laudo.
- `Logo Solo e Companhia (3).png` e `Logo Tecnologia Embrapa.png`: logos usadas no PDF.
- `Assinatura LAERCIA 2.png`: assinatura da responsavel tecnica usada na pagina de validacao.

## Diagnostico

O fluxo agora fica semiautomatico:

1. O sistema le a planilha laboratorial e gera XLSX/CSV de entrada no layout BioAS.
2. O usuario faz o upload manual no site da Embrapa.
3. O sistema importa o CSV interpretado.
4. O sistema gera:
   - template de saida interpretada preenchido e colorido;
   - laudo XLSX no modelo da Solo & Companhia;
   - laudo HTML em visual A4 vertical, com paginas de resultados, paginas de validacao, logos, QR Codes e assinatura;
   - laudo PDF impresso a partir do mesmo HTML, preservando cores, icones e layout.

Nao ha tentativa de automatizar o site da Embrapa, porque o prompt preve restricoes como login, API ausente ou CAPTCHA.

## Mapeamento Principal

### Planilha laboratorial -> Entrada BioAS

| Origem real | Campo interno | BioAS |
|---|---|---|
| `ID` | `sample_code` | `CODIGO DA AMOSTRA *` |
| `LAB` | `identification` | `IDENTIFICACAO DA AMOSTRA *` |
| `Entrada` | `data_coleta` | `DATA DE COLETA *` |
| `pH CaCl2` | `ph_cacl2` | `pH (CaCl2) ^` |
| `pH H2O` | `ph` | `pH ^` |
| `Ca`, `Mg`, `Al`, `H+Al` | quimica | `Ca **`, `Mg **`, `Al **`, `H+Al **` |
| `K mg/dm3` | `k` | `K **` |
| `PMELICH 1` | `p_mehlich` | `P (Mehlich) ^^` |
| `P RESINA` | `p_resina` | `P (Resina) ^^` |
| `Mat. Org.` | `mos` | `MOS **` |
| `Argila`, `Silte`, `Areia` | textura | `TEOR DE ARGILA *`, `TEOR DE SILTE`, `TEOR DE AREIA` |
| `CTC`, `V`, `m`, `Soma de bases` | indices | `CTC (T) **`, `V%`, `m%`, `SB` |

Observacao: `amostras_pedido_4567.xlsx` nao contem municipio/UF/coordenadas nem enzimas. A Fase 1 gera os arquivos, mas registra essas pendencias no log.

### Resultado Embrapa -> Saida/Laudo

| CSV interpretado | Destino |
|---|---|
| `Amostra` | amostra no template de saida e match com `2026/665` pelo prefixo `2026665` |
| `ARIL`, `Interpretacao ARIL` | Arilsulfatase e cor |
| `BETA`, `Interpretacao BETA` | Betaglicosidase e cor |
| `MOS`, `Interpretacao MOS` | Materia organica e cor |
| `Argila` | Argila |
| `IQS FertBIO`, `Interpretacao IQS FertBIO` | IQS FertBIO e cor |
| `IQS Biologico`, `Interpretacao IQS Biologico` | IQS Biologico e cor |
| `IQS Quimico`, `Interpretacao IQS Quimico` | IQS Quimico e cor |
| `CICLAGEM Nutrientes` | F1 |
| `ARMAZ. Nutrientes` | F2 |
| `SUPRIMENTO Nutrientes` | F3 |
| `Link validacao` | links e QR Codes no PDF |

## Estrutura

```text
INICIAR_BIOAS.bat   iniciador Windows por duplo clique
desktop_app.py       interface desktop simples em Tkinter
examples/
  Template_resultados_laboratoriais_BioAS.xlsx
  Template_resultados_laboratoriais_BioAS.csv
bioas_automation/
  bioas_input.py      Fase 1: gera XLSX/CSV BioAS
  report.py           Fase 2: saida interpretada, laudo XLSX/PDF/HTML, QR Codes
  html_pdf.py         exporta PDF a partir do HTML com Edge/Chrome headless
  html_report.py      template HTML/CSS A4 inspirado no visual anexado
  table_io.py         leitura robusta de CSV/XLSX com cabecalho detectado
  normalization.py    numeros, datas, acentos e aliases
  excel_utils.py      copia de linhas, estilos e formulas
config/
  column_mapping.json aliases e campos oficiais
assets/
  logo_solo_companhia.png
  logo_tecnologia_embrapa.png
app.py                interface Streamlit
```

## Uso com Duplo Clique

No Windows, abra a pasta do projeto e de dois cliques em:

```text
INICIAR_BIOAS.bat
```

Na primeira execucao ele cria o ambiente `.venv`, instala as dependencias e abre uma janela desktop do BioAS Laudo.

Depois da primeira execucao, normalmente basta dar dois cliques no mesmo arquivo. Para encerrar o sistema, feche a janela que ficou aberta.

Se o Windows SmartScreen perguntar, escolha `Mais informacoes` e depois `Executar assim mesmo`, desde que o arquivo esteja na pasta deste projeto.

## Instalacao Manual

```powershell
cd C:\Users\comer\Documents\Codex\2026-06-16\files-mentioned-by-the-user-prompt\outputs\solo_bioas_mvp
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Uso por CLI

Fase 1, com a planilha laboratorial:

```powershell
python -m bioas_automation.cli phase1 `
  --lab "C:\Users\comer\Downloads\amostras_pedido_4567.xlsx" `
  --template "C:\Users\comer\Downloads\Template_entrada_dados.xlsx" `
  --pedido 2026_0005 `
  --out ".\outputs\real_2026_0005"
```

Fase 2, com os resultados laboratoriais originais ou CSV aceito da Fase 1 e o retorno interpretado:

```powershell
python -m bioas_automation.cli phase2 `
  --lab "C:\Users\comer\Downloads\Resultados Solo.xlsx" `
  --interpreted "C:\Users\comer\Downloads\2026_0005_resultado (1).csv" `
  --output-template "C:\Users\comer\Downloads\Template_saida_dados_v1400_5s.xlsx" `
  --report-template "C:\Users\comer\OneDrive\Documentos\BIOAS\MODELO LAUDO BIOAS.xlsx" `
  --pedido 2026_0005 `
  --solo-logo "C:\Users\comer\Downloads\Logo Solo e Companhia (3).png" `
  --embrapa-logo "C:\Users\comer\Downloads\Logo Tecnologia Embrapa.png" `
  --signature "C:\Users\comer\Downloads\Assinatura LAERCIA 2.png" `
  --out ".\outputs\real_2026_0005"
```

Importante: `--lab` deve conter os dados laboratoriais originais, como pH, fosforo, potassio, calcio, magnesio, CTC, MOS e argila. O CSV interpretado da Embrapa entra somente em `--interpreted`.

## Separacao de Pedidos

Na Fase 2, quando `--interpreted` e informado, o laudo usa esse CSV interpretado como recorte do pedido. Ou seja: a planilha laboratorial pode conter muitas amostras, mas o laudo inclui apenas as amostras que casarem com a coluna `Amostra` do arquivo interpretado da Embrapa.

Para novas cargas laboratoriais, use `examples/Template_resultados_laboratoriais_BioAS.xlsx` ou `examples/Template_resultados_laboratoriais_BioAS.csv`.

## Interface Desktop

Para abrir manualmente a janela desktop:

```powershell
python desktop_app.py
```

## Interface Web Opcional

```powershell
streamlit run app.py
```

## Saidas Validadas

Na pasta `outputs/real_2026_0005`:

- `2026_0005_entrada_bioas.xlsx`
- `2026_0005_entrada_bioas.csv`
- `2026_0005_saida_interpretada.xlsx`
- `2026_0005_laudo_bioas.xlsx`
- `2026_0005_laudo_bioas.pdf`
- `2026_0005_laudo_bioas.html`
- `2026_0005_processamento.json`
- `2026_0005_laudo_log.json`

Validacoes executadas:

- compilacao Python com `compileall`;
- Fase 1 com `amostras_pedido_4567.xlsx`;
- Fase 2 com 40 amostras do CSV aceito e 40 amostras do CSV interpretado;
- leitura estrutural do PDF com `pypdf`, confirmando 16 paginas, secoes principais, assinatura e primeira/ultima amostra;
- inspeção do XLSX de saida interpretada e do laudo preenchido.

## Limitacoes Conhecidas

- A planilha laboratorial anexada nao traz municipio/UF/coordenadas nem enzimas; esses campos precisam vir em arquivo complementar ou ser preenchidos na interface.
- O PDF principal e exportado do HTML com Edge/Chrome headless. Se nenhum navegador compativel estiver disponivel, o sistema usa o PDF antigo em `reportlab` como fallback.
- PNG de QR dentro do XLSX depende de `qrcode[pil]`. O PDF gera QR Codes mesmo sem esse pacote.
