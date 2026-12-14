# 📊 Dashboard de Vendas no Excel · Assinaturas Game Pass 2024

Dashboard de vendas feito no Excel a partir da base de assinaturas fornecida no desafio da DIO. Ele transforma 295 linhas de dados brutos em indicadores, gráficos e um resumo por plano, com **filtros que atualizam o painel inteiro**.

![Dashboard completo](images/01-dashboard.png)

---

## 🎯 Objetivo

Organizar e visualizar os dados de vendas para responder perguntas como:

- Quanto foi vendido no ano e qual o ticket médio?
- Que plano traz mais receita?
- Quanto da receita vem dos adicionais (EA Play e Minecraft)?
- Quanto se perde com cupons de desconto?
- Como as vendas se distribuem ao longo dos meses e por tipo de assinatura?

---

## 🗂️ Dados utilizados

A base é a planilha `base.xlsx` dos materiais de apoio do desafio. Ela tem **295 assinaturas** iniciadas entre **01/01/2024 e 16/12/2024**, com estas colunas:

| Coluna | O que é | Valores |
|---|---|---|
| Subscriber ID | Código do assinante | 3231 a 3525 |
| Name | Nome do assinante (dado de exemplo da base) | texto |
| Plan | Plano | Core, Standard, Ultimate |
| Start Date | Data de início | 2024 |
| Auto Renewal | Renovação automática | Yes / No |
| Subscription Price | Preço do plano | 5, 10, 15 |
| Subscription Type | Tipo de cobrança | Monthly, Quarterly, Annual |
| EA Play Season Pass / Price | Adicional EA Play | Yes/No · 30 |
| Minecraft Season Pass / Price | Adicional Minecraft | Yes/No · 20 |
| Coupon Value | Desconto do cupom | 0 a 20 |
| Total Value | Valor total da venda | preço + adicionais − cupom |

### Tratamento feito na base

1. Os dados foram copiados para a aba **Base** como uma Tabela do Excel chamada `tbAssinaturas`.
2. No cabeçalho "EA Play Season Pass Price" tirei a quebra de linha, para facilitar as referências estruturadas.
3. Nessa mesma coluna o traço `-` foi trocado por `0`, igual à coluna do Minecraft. Assim a coluna fica toda numérica.
4. Foi criada a coluna auxiliar **Mês** (`=MONTH([@[Start Date]])`), usada nos gráficos por mês.
5. **Conferência:** em todas as 295 linhas, `Total Value = Subscription Price + EA Play + Minecraft − Coupon Value`. A aba Cálculos repete essa checagem no total e mostra "✔ Confere".

---

## 🧱 Estrutura do arquivo

| Aba | Conteúdo |
|---|---|
| **Dashboard** | Filtros, 6 cartões de indicadores, 4 gráficos, resumo por plano e uma leitura rápida automática |
| **Cálculos** | Todas as fórmulas que alimentam o painel: critérios dos filtros, indicadores, receita por mês, por plano, por tipo e composição da receita |
| **Base** | Dados originais na tabela `tbAssinaturas` |

### O que tem no Dashboard

- **Filtros** de Plano, Tipo de assinatura e Renovação automática. São listas suspensas com validação de dados, e "Todos" mostra a base inteira.
- **Cartões:** Receita total, Assinantes, Ticket médio, % com renovação automática, % com EA Play (e Minecraft) e Descontos com cupons.
- **Gráficos:**
  - Receita por mês de início (colunas)
  - Receita por plano (barras)
  - Assinantes por tipo de assinatura (rosca)
  - Composição da receita: assinatura + EA Play + Minecraft − cupons
- **Resumo por plano:** assinantes, receita, ticket médio, % de renovação e % com EA Play.
- **Leitura rápida:** frases montadas por fórmula, que mudam junto com os filtros. Por exemplo, "Plano com maior receita: Ultimate (71% do total)".

Exemplo com filtro **Ultimate · Mensal · Renovação automática = Sim**:

![Dashboard filtrado](images/02-dashboard-filtrado.png)

---

## 🧮 Como os cálculos funcionam

Os filtros viram **critérios**. "Todos" vira o curinga `*`, e as opções em português são traduzidas para o valor da base (Mensal → Monthly, Sim → Yes). Os intervalos nomeados `c_plano`, `c_tipo` e `c_renov` guardam esses critérios, e todos os indicadores usam os três:

```excel
Receita total  =SUMIFS(tbAssinaturas[Total Value],
                       tbAssinaturas[Plan],c_plano,
                       tbAssinaturas[Subscription Type],c_tipo,
                       tbAssinaturas[Auto Renewal],c_renov)

Assinantes     =COUNTIFS(tbAssinaturas[Plan],c_plano, ... )
Ticket médio   =IFERROR(Receita/Assinantes,0)
% EA Play      =COUNTIFS( ... ,tbAssinaturas[EA Play Season Pass],"Yes")/Assinantes
Receita do mês =SUMIFS(tbAssinaturas[Total Value], ... ,tbAssinaturas[Mês],1..12)
```

O resumo por plano também respeita o filtro de plano. A fórmula multiplica por `OR(f_plano="Todos",f_plano="Core")`, então os planos fora do filtro aparecem zerados.

**Intervalos nomeados:** `f_plano`, `f_tipo`, `f_renov` (seleção nos filtros), `c_plano`, `c_tipo`, `c_renov` (critérios), `lst_planos`, `lst_tipos`, `lst_renov` (listas), e `k_receita`, `k_assin`, `k_ticket`, `k_renov`, `k_ea`, `k_mc`, `k_desc`, `k_desc_pct` (indicadores usados nos cartões).

![Aba Cálculos](images/03-calculos.png)

![Aba Base](images/04-base.png)

---

## 💡 Principais insights (base completa)

| Indicador | Valor |
|---|---|
| Receita total | **7.633** |
| Assinantes | **295** |
| Ticket médio | **25,87** |
| Receita bruta (antes dos cupons) | 9.755 |
| Descontos com cupons | 2.122 (**21,8%** do bruto) |
| Renovação automática | 50,2% |

- **O Ultimate puxa a receita.** Tem 33% dos assinantes (98) e gera **71% da receita** (5.388), com ticket médio de 54,98. O Core tem mais assinantes (101), mas ticket de só 4,40.
- **Os adicionais valem mais que o plano.** EA Play (2.940) e Minecraft (3.880) somam **70% da receita bruta**, contra 2.935 das assinaturas. Na base, EA Play aparece só no Ultimate e Minecraft no Standard e no Ultimate. Por isso subir de plano é a principal alavanca de receita.
- **Cupons pesam.** Os descontos levam 21,8% do bruto. Vale avaliar se estão trazendo assinantes que ficam.
- **Vendas estáveis de março a novembro,** entre 770 e 832 por mês (outubro foi o pico). Janeiro e fevereiro têm só 2 assinaturas cada, e dezembro vai só até o dia 16. Esses meses refletem o recorte da base, não uma queda real.
- **Mensal é o tipo mais comum** (139 assinantes, 47%), seguido de trimestral (29%) e anual (24%).
- A **renovação automática** fica perto de 50% em todos os planos, então é uma oportunidade de retenção em qualquer plano.

> Os valores estão na mesma unidade da base, sem conversão de moeda.

---

## ▶️ Como reproduzir

**Para usar o painel pronto:**

1. Baixe `dashboard-vendas.xlsx` deste repositório.
2. Abra no Excel 2016 ou mais recente (testado no Excel do Microsoft 365).
3. Na aba **Dashboard**, troque os filtros nas listas suspensas. Os cartões, os gráficos, o resumo e a leitura rápida se atualizam sozinhos.

**Para montar do zero com a sua base:**

1. Cole os dados numa aba `Base` e transforme em Tabela (Ctrl+Alt+T) com o nome `tbAssinaturas`.
2. Adicione a coluna `Mês` com `=MONTH([@[Start Date]])`.
3. Crie a aba `Cálculos` com as listas dos filtros, os critérios (`"Todos"` → `"*"`) e as fórmulas `SUMIFS`/`COUNTIFS` mostradas acima.
4. Na aba `Dashboard`, crie os filtros com **Dados › Validação de Dados › Lista** apontando para as listas.
5. Insira os gráficos usando como fonte as tabelas da aba `Cálculos`, que já estão filtradas.
6. Monte os cartões ligando cada célula a um indicador (`=k_receita`, `=k_ticket`...).
7. Para trocar os dados, substitua as linhas da tabela `tbAssinaturas`. O painel recalcula sozinho.

---

## 🎨 Design

- As cores vêm da paleta da aba *Assets* da base: verdes `#22C55E` e `#9BC848`, menta `#2AE6B1` e o cinza claro `#E8E6E9` no fundo.
- Os logos e ícones da aba *Assets* não foram usados no arquivo.
- O painel não tem linhas de grade, tem cartões brancos e foi feito para caber numa página. Ele pode ser exportado em PDF direto pelo Excel.

---

## 🧠 Como foi feito

- Montei o painel com apoio de IA (Claude), que gerou a estrutura da planilha e as fórmulas.
- Recalculei tudo no Excel e conferi:
  - nenhuma fórmula com erro;
  - receita, assinantes e descontos iguais aos totais calculados direto na base;
  - um cenário filtrado (Ultimate · Mensal · Sim = 11 assinantes e 585 de receita) conferido linha a linha na base.
- O que aprendi:
  - usar **filtros com validação de dados + `SUMIFS` com curinga** como alternativa leve à tabela dinâmica com segmentação;
  - **separar dados, cálculos e visual** em abas diferentes deixa o painel fácil de manter e de atualizar.

---

## 📁 Arquivos

```
├── dashboard-vendas.xlsx         # planilha com o dashboard
├── README.md
└── images/
    ├── 01-dashboard.png          # painel com a base completa
    ├── 02-dashboard-filtrado.png # painel com filtros aplicados
    ├── 03-calculos.png           # aba de cálculos
    └── 04-base.png               # base de dados (tabela)
```

Projeto feito para o desafio de **Dashboard de Vendas no Excel** da [DIO](https://www.dio.me/).
