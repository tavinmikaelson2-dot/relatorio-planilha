# Relatório automático de vendas em Excel

Transforma uma planilha bruta de vendas (Excel ou CSV) num **relatório pronto e formatado**, em segundos. Acaba com o trabalho manual de montar tabela dinâmica e gráfico todo mês.

## O que ela faz

- Aceita `.xlsx` ou `.csv` (detecta sozinha se o separador é `;` ou `,`)
- Entende números no formato brasileiro (`R$ 1.234,50`) e datas `dd/mm/aaaa`
- Aceita nomes de coluna com acento, maiúscula ou espaço (`Preço Unitário` = `preco_unitario`)
- Avisa e ignora linhas com dados inválidos, sem travar
- Gera um Excel com 4 abas:
  - **Resumo**: faturamento por categoria, período, total geral e gráfico de barras
  - **Por mês**: evolução do faturamento
  - **Top produtos**: os 10 que mais venderam
  - **Dados**: base limpa, com a coluna de total calculada
- Cabeçalhos coloridos, formato de moeda, larguras ajustadas e linha de cabeçalho congelada

## Como usar

```bash
pip install -r requirements.txt
python relatorio.py exemplo_vendas.csv -o relatorio.xlsx
```

Colunas esperadas: `data`, `produto`, `categoria`, `quantidade`, `preco_unitario`.
O arquivo `exemplo_vendas.csv` serve pra testar.

## Tecnologias

Python 3.10+, pandas, openpyxl
