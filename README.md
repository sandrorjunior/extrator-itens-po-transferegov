# Extrator de Itens de PO — TransfereGov

Extrai itens detalhados de **Planilhas Orçamentárias (PO)** do sistema
[TransfereGov](https://transferegov.sistema.gov.br) por estado (UF) e ano,
gerando uma planilha Excel com custos de referência, BDI, preços licitados e dados de composição.

Combina três fontes:
- **CSVs públicos do SICONV** — identifica os convênios com PO na UF
- **API REST do TransfereGov** — extrai os itens das POs com VRPL (licitação)
- **Automação Playwright** — captura o token JWT necessário para a API

## Colunas geradas (18)

| # | Coluna | Descrição |
|---|---|---|
| 1 | NR_CONVENIO | Número do convênio |
| 2 | VRPL | Passou por licitação (SIM / NÃO) |
| 3 | Referência | Base de preços: SINAPI, SICRO, outro |
| 4 | Data Base | Data base da PO (YYYY-MM-DD) |
| 5 | Nome Submeta | Descrição da submeta |
| 6 | Macrosserviço | Agrupamento de serviços |
| 7 | Nr Item | Número do item na PO |
| 8 | Codigo | Código do serviço |
| 9 | Descricao | Descrição do serviço |
| 10 | Und | Unidade de medida |
| 11 | Qtd | Quantidade |
| 12 | Custo Ref. Unit. (R$) | Custo unitário de referência |
| 13 | BDI Ref. (%) | BDI de referência |
| 14 | Preco Unit. Ref. (R$) | Custo × (1 + BDI/100) |
| 15 | Preco Total Ref. (R$) | Preço unitário × quantidade |
| 16 | BDI Licit. (%) | BDI praticado na licitação |
| 17 | Preco Unit. Licit. (R$) | Preço unitário licitado |
| 18 | Preco Total Licit. (R$) | Preço total licitado |

## Pré-requisitos

- Python 3.10+
- Conexão com a internet

## Instalação

```bash
pip install -r requirements.txt
playwright install chromium
```

## Uso

```bash
# Modo interativo — pergunta UF e ano
python extrator_itens_po.py

# Passando argumentos direto
python extrator_itens_po.py --uf DF --ano-base 2024

# Convênio específico (sem filtro de ano)
python extrator_itens_po.py --convenio 902403

# Arquivo de saída personalizado
python extrator_itens_po.py --uf GO --ano-base 2023 --saida minha_saida.xlsx
```

O arquivo Excel é gerado no diretório atual com o nome `po_itens_UF_ANO.xlsx`
(ex: `po_itens_DF_2024.xlsx`).

## Como funciona

```
Fase 1 — CSVs públicos (~48 MB, cache 24h):
  siconv_convenio.csv
  siconv_meta_submeta_itens_licitacao_vrpl.csv  →  identifica convênios com VRPL
  siconv_meta_submeta_itens_projeto_basico.csv  →  identifica convênios PB-only

Fase 2 — Filtro interativo:
  Exibe anos disponíveis → usuário escolhe o ano da data base

Fase 3 — Extração por convênio:
  VRPL: Playwright captura JWT → chamadas REST à API interna
  PB:   Playwright raspa a tela do Projeto Básico
```

## Fontes de dados públicas

- `repositorio.dados.gov.br` — dados abertos do SICONV
- `transferegov.sistema.gov.br` — acesso via conta guest pública (`guest/guest`)

## Notas

- O Playwright abre um Chromium em segundo plano para capturar o token de sessão.
- Os CSVs do governo são baixados automaticamente e mantidos em cache por 24 horas
  na pasta `csv_cache/` (não incluída no repositório, em torno de 48 MB).
- A API do TransfereGov pode mudar sem aviso — abra uma
  [Issue](../../issues) se encontrar erros de conexão ou campos ausentes.

## Licença

[MIT](LICENSE)
