# Comparador de Vendas (Streamlit)

Este webapp compara **"Minhas vendas"** com **"Movimento diário"**:

- **Número da venda**: `A` (Minhas vendas) ↔️ `C` (Movimento diário)
- **Valor**: `G` (Minhas vendas) ↔️ `H` (Movimento diário — Valor do Documento)
- **Vendedor**: detectado por linhas no Movimento iniciando com **"Vendedor: "**

## Como executar

```powershell
cd "C:\Users\Carlos\VScode\compara-vendas-webapp"
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```

> Se aparecer o erro **'streamlit' não é reconhecido**: significa que o ambiente não está ativado ou as dependências não foram instaladas. Ative o venv e rode `pip install -r requirements.txt`.

## Uso
1. Faça upload dos dois arquivos (.xlsx ou .csv).
2. Ajuste a tolerância (padrão R$ 0,02).
3. Veja o **Resumo por vendedor**, as **vendas que bateram** e as **que não bateram**.
4. Baixe o Excel consolidado (**comparacao_vendas.xlsx**).

## Observações
- O app aceita formatos brasileiros de moeda (ex.: `R$ 1.234,56`).
- Linhas de título com **"Vendedor:"** no Movimento são descartadas e servem para marcar o vendedor das linhas seguintes.
- CSV tem separador auto-detectado.