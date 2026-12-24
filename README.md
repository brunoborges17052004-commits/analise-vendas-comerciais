# Análise de Vendas Comerciais | Excel + Power BI

Projeto de análise de vendas feito para praticar o fluxo completo de dados: organizar a base no Excel, calcular os indicadores com fórmulas e transformar tudo em um dashboard no Power BI.

A base tem 36 pedidos de janeiro a junho de 2026, 6 vendedores, 4 cidades e 5 produtos. É pequena de propósito, para eu conseguir conferir cada número da planilha com o que aparece no dashboard.

## Resultado

| Indicador | Valor |
|---|---|
| Faturamento total | R$ 163.955,00 |
| Unidades vendidas | 341 |
| Ticket médio por pedido | R$ 4.554,31 |
| Melhor vendedora | Ana (R$ 36.590) |
| Melhor cidade | Campinas (R$ 59.005) |

---

## 1. Planilha no Excel

### Registros de vendas
Base com os 36 pedidos, formatada como tabela do Excel (`Tabela1`). A coluna *Faturamento* é calculada por fórmula.

![Planilha - registros de vendas](imagens/01_planilha_registros.png)

### Resumo geral
Indicadores consolidados com `SUM`, `AVERAGE`, `SUMIF` e `AVERAGEIF`, por vendedor e por cidade. No fim da aba há uma conferência: a soma por vendedor e por cidade menos o total precisa dar zero.

![Planilha - resumo geral](imagens/02_planilha_resumo.png)

---

## 2. Dashboard no Power BI

### Visão geral
Faturamento total, unidades vendidas, ticket médio, evolução mensal e faturamento por categoria e por produto.

![Dashboard - visão geral](imagens/03_dashboard_visao_geral.png)

### Vendedores
Maior vendedor(a), faturamento por vendedor e unidades vendidas, com filtro por vendedor.

![Dashboard - vendedores](imagens/04_dashboard_vendedores.png)

### Cidades
Cidade líder em faturamento, faturamento por cidade e unidades vendidas, com filtro por cidade.

![Dashboard - cidades](imagens/05_dashboard_cidades.png)

---

## O que os dados mostram

- **Informática concentra 65% do faturamento** (R$ 107 mil de R$ 164 mil). O Notebook sozinho responde por 42%, com apenas 21 unidades vendidas.
- **Mouse e Teclado vendem muito, mas faturam pouco**: juntos são 243 das 341 unidades e só 16% da receita.
- **Campinas lidera em faturamento, mas São Paulo lidera em volume** (134 unidades contra 71). Campinas tem ticket médio bem maior (R$ 5,9 mil contra R$ 3,7 mil), porque vende mais notebooks.
- **Juliana é quem mais vende em unidades (93) e a que menos fatura** (R$ 16,7 mil), porque o mix dela é de periféricos.
- O faturamento mensal sobe de R$ 18 mil em janeiro para R$ 38 mil em junho, com uma queda em abril (R$ 21 mil).

## Estrutura do repositório

```
dados/Relatorio_vendas.xlsx                  base de pedidos e aba de resumo com fórmulas
dashboard/Dashboard_vendascomerciais.pbix    dashboard em 3 páginas
imagens/                                     prints do projeto
```

### Dicionário da base

| Coluna | Descrição |
|---|---|
| Pedido | Número do pedido (único) |
| Data | Data da venda |
| Vendedores | Quem fez a venda |
| Cidade | Cidade da venda |
| Produto / Categoria | Item vendido e sua categoria |
| Quantidade | Unidades no pedido |
| Valor_Unitario | Preço de tabela de uma unidade (R$) |
| Desconto | Desconto do pedido, em pontos percentuais (5 = 5%) |
| Faturamento | `Quantidade × Valor_Unitario × (1 − Desconto/100)` |

### Medidas DAX

```dax
Faturamento Total = SUM(Folha1[Faturamento])

Ticket Médio = DIVIDE([Faturamento Total], DISTINCTCOUNT(Folha1[Pedido]))

Melhor Vendedor =
VAR Ranking =
    TOPN(
        1,
        ADDCOLUMNS(VALUES(Folha1[Vendedor]), "Total", CALCULATE(SUM(Folha1[Faturamento]))),
        [Total], DESC,
        Folha1[Vendedor], ASC
    )
RETURN CONCATENATEX(Ranking, Folha1[Vendedor], ", ")
```

A medida `Melhor Cidade` segue a mesma lógica, agrupando por cidade.

## Como abrir

1. Abra `dados/Relatorio_vendas.xlsx` no Excel.
2. Abra o `.pbix` no Power BI Desktop. Os dados já vêm carregados, então os visuais funcionam sem configurar nada.
3. Para atualizar os dados a partir da planilha, vá em *Transformar dados → Folha1 → Editor Avançado* e ajuste a variável `CaminhoArquivo`, na primeira linha, para o caminho da planilha no seu computador.

## Ferramentas

Excel (tabelas, fórmulas, SUMIF/AVERAGEIF) · Power BI Desktop (Power Query, modelagem de dados, DAX)
