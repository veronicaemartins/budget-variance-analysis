
# Budget Variance Analysis Automation

Projeto de automação de FP&A que transforma uma base Excel com Budget, Actual e Forecast em análises de variação, gráficos executivos, insights e uma apresentação PowerPoint automatizada.

## Objetivo
Automatizar o processo de análise orçamentária e responder:

- Quanto foi planejado?
- Quanto foi realizado?
- Qual é o Forecast?
- Quais pacotes geram os principais desvios?
- Quais são as causas, ações, responsáveis e prazos?
## Tecnologias
- Python
- Pandas
- Matplotlib
- OpenPyXL
- Node.js
- PptxGenJS
- Excel
- PowerPoint

## Fluxo da solução
-> Excel 
-> tratamento e validação
-> análise de variação
-> gráficos executivos
-> insights
-> plano de ação
-> PowerPoint Premium

## Regra financeira

O Actual de despesas é recebido com sinal negativo e convertido para visão gerencial.

Variância:

Actual - Budget

valor negativo: economia ou subexecução;
valor positivo: estouro.

## Estrutura do projeto
BudgetVarianceAnalysis/
data/
output/
src/
.gitignore
package.json
package-lock.json
README.md
requirements.txt


## Instalação
```powershell
python -m pip install -r requirements.txt 
npm install
```

## Execução
Antes de executar, feche o Excel e o PowerPoint para evitar bloqueio dos arquivos.

Execute o pipeline completo:

python src/run_pipeline.py

## Resultado

### Budget vs Actual
docs/image.png

### Análise de variação
docs/image-1.png

## Outputs gerados
-> budget_vs_actual.png
-> variance_chart.png
-> executive_insights.txt
-> action_plan.xlsx
-> executive_summary.xlsx
-> executive_deck_premium_v2.pptx

## Observação
Os dados disponibilizados neste repositório foram anonimizados e são utilizados exclusivamente para fins de demonstração.