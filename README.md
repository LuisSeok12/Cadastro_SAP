# SAP + CNPJ Automation

Automação que **integra a API pública de CNPJ** com **SAP GUI Scripting** para acelerar cadastros, além de um utilitário para **preencher planilhas Excel** com dados oficiais de CNPJ.

> **Objetivo (pitch curto):** reduzir tempo operacional e erros de digitação, conectando fontes oficiais a sistemas corporativos via automação confiável.

## Projetos no repo
- `src/cadastro.py` — UI simples (ttkbootstrap) para login e fluxo **exemplo** na transação `XD01` (criar cliente), parametrizado via `.env` (sem dados sensíveis).
- `src/consulta_cnpj.py` — consulta **API pública de CNPJ** e preenche `teste.xlsx` (coluna A com CNPJs) com IE/Razão/Endereço/etc.

## Stack
- Python 3.10+
- pywin32 (SAP GUI Scripting), ttkbootstrap (UI), requests, openpyxl, python-dotenv

## Como rodar (Windows, SAP GUI instalado e Scripting habilitado)
```bash
python -m venv .venv
. .venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env   # edite valores
python src/cadastro.py   # abre UI de login e executa fluxo exemplo
