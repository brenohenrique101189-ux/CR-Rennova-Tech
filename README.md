# Contas a Receber — Rennova Tech · Gerador de Apresentação

App web (Streamlit) que lê a planilha padrão de Contas a Receber e gera automaticamente:

1. **Apresentação executiva atualizada** (.pptx) — Panorama Financeiro, Saldo em Aberto por
   Status, Status dos Contratos, Aging da Inadimplência, Cobertura de Cobrança e Visão
   Gerencial. Não inclui Projeto Hitech, Equipamento Não Faturado nem Plano de Ação.
2. **Relatório de inconsistências** (.pptx) — duplicidades, buracos na sequência de parcelas,
   parcelas pagas sem data de baixa, cobertura de cobrança incompleta, contratos com
   cliente/código divergente e colunas numéricas com texto solto, cada uma com prioridade e
   ação recomendada.

## Como rodar

```bash
pip install -r requirements.txt
streamlit run app.py
```

O navegador abre automaticamente em `http://localhost:8501`. Envie o arquivo `.xlsx`
(mesmo modelo de sempre: cabeçalho na 3ª linha, 26 colunas) e baixe os dois PowerPoints.

## Estrutura dos arquivos

- `app.py` — interface Streamlit (upload, resumo em tela, botões de download).
- `data_processing.py` — leitura da planilha, cálculo de todas as métricas e detecção das
  inconsistências. Pode ser reaproveitado fora do Streamlit: `process(caminho_ou_arquivo)`
  devolve `(metrics, issues)`.
- `pptx_builder.py` — monta os dois `.pptx` com `python-pptx`, a partir de `metrics`/`issues`.
  `build_main_pptx(metrics)` e `build_errors_pptx(issues, metrics)`.

## Premissas da planilha

- Estrutura fixa de 26 colunas, cabeçalho na linha 3 (como no arquivo original).
- Contas a Receber = contratos com status ATIVO, BLOQUEADO ou DISTRATO.
- Projeto Hitech e Equipamento Não Faturado são excluídos do cálculo financeiro (não geram
  direito de recebimento) e não aparecem na apresentação principal.
- Data-base do aging/inadimplência é inferida a partir da coluna DIAS DE ATRASO das parcelas
  vencidas (vencimento + dias de atraso, valor mais frequente).

## Reprocessar sem o Streamlit (opcional)

```python
from data_processing import process
from pptx_builder import build_main_pptx, build_errors_pptx

metrics, issues = process("CR_RENNOVA_TECH.xlsx")

with open("apresentacao.pptx", "wb") as f:
    f.write(build_main_pptx(metrics).read())

with open("erros.pptx", "wb") as f:
    f.write(build_errors_pptx(issues, metrics).read())
```
