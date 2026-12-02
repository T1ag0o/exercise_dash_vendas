# 📊 Dashboard de KPIs · Assinaturas Xbox

Dashboard executivo em Excel (`.xlsx`) para análise de uma base de assinantes de planos Xbox (**Core, Standard e Ultimate**) com add-ons **EA Play** e **Minecraft**. O projeto aplica técnicas de KPI: indicadores com **meta, atingimento e semáforo de status**, análise por segmento, evolução temporal e leitura executiva gerada automaticamente por fórmulas.

![Dashboard](dashboard.png)

---

## Sumário

- [📊 Dashboard de KPIs · Assinaturas Xbox](#-dashboard-de-kpis--assinaturas-xbox)
  - [Sumário](#sumário)
  - [Visão geral](#visão-geral)
  - [Estrutura do arquivo](#estrutura-do-arquivo)
    - [Fluxo de dados](#fluxo-de-dados)
    - [Blocos da aba Cálculos](#blocos-da-aba-cálculos)
    - [Composição do Dashboard](#composição-do-dashboard)
  - [Dicionário de dados](#dicionário-de-dados)
  - [KPIs e fórmulas](#kpis-e-fórmulas)
  - [Metas e semáforo de status](#metas-e-semáforo-de-status)
  - [Principais resultados](#principais-resultados)
  - [Como usar e atualizar](#como-usar-e-atualizar)
  - [Qualidade dos dados e limitações](#qualidade-dos-dados-e-limitações)
  - [Tecnologias](#tecnologias)
  - [Estrutura sugerida do repositório](#estrutura-sugerida-do-repositório)

---

## Visão geral

| Item | Detalhe |
|---|---|
| Arquivo | `Dashboard_KPI_Assinaturas.xlsx` |
| Registros | 295 assinantes (IDs 3231 a 3525) |
| Período | 01/01/2024 a 16/12/2024 |
| Fórmulas | 402, sem erros |
| Gráficos | 6 (combo, rosca, colunas empilhadas e colunas simples) |

O dashboard é **100% baseado em fórmulas**: nenhum resultado foi digitado à mão. Alterar a base ou as metas recalcula tudo.

---

## Estrutura do arquivo

O workbook tem quatro abas (os nomes originais, com sublinhado na primeira letra, foram mantidos):

| Aba | Função |
|---|---|
| **A̳ssets** | Paleta de cores, logos (Xbox, Xbox One, EA Play, Minecraft) e ícones usados no visual |
| **B̳ases** | Dados brutos em tabela (`Tabela1`, A1:M296) |
| **C̳álculos** | Premissas, metas, KPIs, indicadores de apoio e tabelas que alimentam o dashboard |
| **D̳ashboard** | Painel visual com cards, gráficos, tabelas e leitura executiva |

### Fluxo de dados

```
B̳ases (dados brutos)  →  C̳álculos (fórmulas + metas)  →  D̳ashboard (visual)
                                   ↑
                         Premissas editáveis (C6:C15)
```

### Blocos da aba Cálculos

| Linhas | Bloco |
|---|---|
| 5–15 | Premissas e metas (editáveis) |
| 17–26 | KPIs principais: realizado × meta |
| 28–43 | Indicadores de apoio |
| 46–51 | Análise por plano |
| 53–58 | Análise por tipo de assinatura |
| 60–74 | Evolução mensal de novos assinantes |
| 76–81 | Matriz plano × tipo (assinantes e receita) |
| 83–89 | Distribuição de cupons por faixa |
| 91–97 | Composição da receita (bruta → líquida) |
| 99–108 | Notas metodológicas |

### Composição do Dashboard

1. **Cabeçalho** com logo e período da base.
2. **8 cards de KPI** com valor, meta e status.
3. **6 cards de apoio** (receita bruta, cupons, add-ons, receita sem auto-renovação, assinantes com cupom, receita do Ultimate).
4. **6 gráficos**: novos assinantes e receita por mês, receita por plano, assinantes por tipo e plano, composição da receita, assinantes por faixa de cupom e auto-renovação por tipo.
5. **Detalhamento**: resumo por plano (com barras de dados) e mapa de calor plano × tipo.
6. **Leitura executiva**: 6 frases geradas por fórmula.

---

## Dicionário de dados

Aba **B̳ases**, tabela `Tabela1`:

| Coluna | Campo | Tipo | Descrição |
|---|---|---|---|
| A | Subscriber ID | Inteiro | Identificador único do assinante |
| B | Name | Texto | Nome do assinante |
| C | Plan | Texto | `Core`, `Standard` ou `Ultimate` |
| D | Start Date | Data | Data de início da assinatura |
| E | Auto Renewal | Texto | `Yes` ou `No` |
| F | Subscription Price | Moeda | Preço do plano (Core 5, Standard 10, Ultimate 15) |
| G | Subscription Type | Texto | `Monthly`, `Quarterly` ou `Annual` |
| H | EA Play Season Pass | Texto | `Yes` ou `No` |
| I | EA Play Season Pass Price | Moeda | 30 se contratado; `-` (texto) se não |
| J | Minecraft Season Pass | Texto | `Yes` ou `No` |
| K | Minecraft Season Pass Price | Moeda | 20 se contratado; 0 se não |
| L | Coupon Value | Moeda | Valor do cupom aplicado |
| M | Total Value | Moeda | `F + I + K − L` |

---

## KPIs e fórmulas

Todas as fórmulas usam colunas inteiras da aba B̳ases (por exemplo `B̳ases!$M:$M`), então linhas novas entram automaticamente.

| KPI | Definição | Fórmula (resumo) |
|---|---|---|
| Receita líquida | Soma do valor líquido dos assinantes | `SUM(Total Value)` |
| Assinantes | Quantidade de registros | `COUNTA(Subscriber ID) − 1` |
| ARPU | Receita líquida por assinante | `Receita líquida ÷ Assinantes` |
| Taxa de auto-renovação | % de assinantes com renovação automática | `COUNTIF(Auto Renewal,"Yes") ÷ Assinantes` |
| Attach rate EA Play | % de assinantes com EA Play | `COUNTIF(EA Play,"Yes") ÷ Assinantes` |
| Attach rate Minecraft | % de assinantes com Minecraft | `COUNTIF(Minecraft,"Yes") ÷ Assinantes` |
| Taxa de desconto | Peso dos cupons na receita bruta | `Cupons ÷ Receita bruta` |
| Novos assinantes (último mês completo) | Entradas do último mês fechado | `LOOKUP` sobre a coluna de situação do mês |

Indicadores de apoio: receita bruta (plano + add-ons), receita de add-ons e seu peso na bruta, receita sem auto-renovação (proxy de receita em risco), % de assinantes com cupom e cupom médio.

**Conferência de integridade:** a célula `C̳álculos!C36` compara a receita recalculada (bruta − cupons) com a soma de `Total Value` e exibe `OK` ou `DIVERGENTE`. A linha de total da evolução mensal também valida que todas as datas caem nos 12 meses analisados.

---

## Metas e semáforo de status

> ⚠️ **As metas abaixo são premissas de partida criadas na análise.** A base não traz metas. Substitua pelos valores do planejamento real em `C̳álculos!C6:C15`.

| Premissa | Valor inicial |
|---|---|
| Meta de receita líquida | R$ 8.000 |
| Meta de assinantes | 280 |
| Meta de ARPU | R$ 28,00 |
| Meta de auto-renovação | 60% |
| Meta de attach rate EA Play | 30% |
| Meta de attach rate Minecraft | 70% |
| Teto da taxa de desconto | 15% |
| Meta de novos assinantes (último mês completo) | 30 |
| Limite do status "No alvo" | atingimento ≥ 100% |
| Limite do status "Atenção" | atingimento ≥ 90% |

**Atingimento:**
- Para KPIs em que maior é melhor: `Realizado ÷ Meta`.
- Para a taxa de desconto (menor é melhor): `Teto ÷ Realizado`.

| Status | Condição | Cor |
|---|---|---|
| ● No alvo | atingimento ≥ 100% | Verde |
| ● Atenção | atingimento ≥ 90% e < 100% | Amarelo |
| ● Abaixo da meta | atingimento < 90% | Vermelho |

---

## Principais resultados

Com os dados e as metas iniciais:

| KPI | Realizado | Meta | Status |
|---|---|---|---|
| Receita líquida | R$ 7.633 | R$ 8.000 | Atenção (95%) |
| Assinantes | 295 | 280 | No alvo (105%) |
| ARPU | R$ 25,87 | R$ 28,00 | Atenção (92%) |
| Auto-renovação | 50,2% | 60% | Abaixo da meta (84%) |
| Attach EA Play | 33,2% | 30% | No alvo (111%) |
| Attach Minecraft | 65,8% | 70% | Atenção (94%) |
| Taxa de desconto | 21,8% | 15% (teto) | Abaixo da meta (69%) |
| Novos assinantes (último mês completo) | 30 | 30 | No alvo (100%) |

**Destaques:**

- **Concentração de receita:** o plano Ultimate gera 71% da receita líquida com 33% dos assinantes (ARPU de R$ 54,98, contra R$ 4,40 no Core).
- **Dependência de cupons:** os cupons somam R$ 2.122 (21,8% da receita bruta) e 83% dos assinantes usam algum cupom. O Standard é o mais afetado, com 37% de desconto.
- **Periodicidade e retenção:** a auto-renovação é de 85% no Annual, 71% no Quarterly e 20% no Monthly. R$ 3.847 (50% da receita líquida) não têm auto-renovação.
- **Add-ons:** representam 70% da receita bruta.
- **Aquisição:** estável em cerca de 30 novos assinantes por mês de março a novembro.

---

## Como usar e atualizar

1. Abra o arquivo no **Microsoft Excel** (recomendado) ou LibreOffice Calc e vá para a aba **D̳ashboard**.
2. Para **ajustar metas**, edite as células de `C̳álculos!C6:C15` (azul com fundo amarelo). Cards e semáforos atualizam sozinhos.
3. Para **atualizar os dados**, cole ou acrescente linhas na tabela da aba **B̳ases**, mantendo as 13 colunas e a ordem do dicionário. Use `-` ou número em *EA Play Season Pass Price*.
4. A evolução mensal cobre 12 meses a partir do mês da menor data da base. Para outro intervalo, ajuste a data inicial em `C̳álculos!B62`.
5. As faixas de cupom podem ser alteradas em `C̳álculos!F85:G88`.

Convenção de cores nas abas de cálculo: **azul** = entrada editável, **preto** = fórmula.

---

## Qualidade dos dados e limitações

- **Consistência:** `Total Value = Subscription Price + EA Play + Minecraft − Coupon Value` foi verificado nas 295 linhas, com 0 divergências.
- **Sem churn:** a base não tem data de cancelamento nem status ativo, então churn e retenção não são mensuráveis. A auto-renovação é usada como substituta.
- **Sem MRR:** não há indicação se `Total Value` é mensal, trimestral ou anual.
- **Preço sem desconto por periodicidade:** o preço do plano é o mesmo em Monthly, Quarterly e Annual.
- **Add-ons condicionados ao plano:** EA Play só no Ultimate; Minecraft em Standard e Ultimate; Core sem add-ons. Por isso o attach rate geral depende do mix de planos.
- **Meses atípicos:** janeiro e fevereiro têm apenas 2 assinantes cada e dezembro é parcial (até 16/12). A coluna *Novos por dia* permite comparar meses.
- **Nomes repetidos:** há 15 nomes repetidos com IDs distintos, tratados como assinantes diferentes.
- **Filtro removido:** a tabela original estava filtrada em `EA Play = Yes`, ocultando 197 linhas. O filtro foi removido (os cálculos já consideravam todas as linhas).
- **Compatibilidade:** as fórmulas usam apenas funções clássicas (`SUMIFS`, `COUNTIFS`, `INDEX/MATCH`, `LOOKUP`, `EDATE`), sem dependência de Excel 365.

---

## Tecnologias

- Microsoft Excel (`.xlsx`): fórmulas, formatação condicional (semáforo, barras de dados, escala de cores) e gráficos nativos.
- Python (`openpyxl`, `pandas`) para construção e validação independente dos números.
- LibreOffice para recálculo e verificação de erros de fórmula.

---

## Estrutura sugerida do repositório

```
.
├── README.md
├── Dashboard_KPI_Assinaturas.xlsx
└── docs/
    └── dashboard.png
```
