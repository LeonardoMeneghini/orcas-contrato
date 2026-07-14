# orcas-contrato



## Operações no arquivo de Power BI
# Documentação Técnica — Arquivo Power BI "Contratinho" (v.1.0.3)

## 1. Visão geral

Este documento descreve o arquivo `Contratinho__v_1_0_3.pbix` e foi elaborado em duas etapas:

1. Análise inicial de dois trechos de código fornecidos manualmente (a consulta Power Query da tabela `Orçamentos Consolidados` e a expressão DAX `Secretaria/Órgão`).
2. **Extração direta do arquivo `.pbix`** (seções 4 em diante), que confirmou, corrigiu e complementou a análise inicial com o modelo de dados completo, as demais consultas Power Query, o relacionamento entre tabelas e a estrutura do relatório (páginas e visuais).

> **Correção importante em relação à primeira versão deste documento:** a extração do `.pbix` confirma que `Secretaria/Órgão` é uma **coluna calculada** (DAX *calculated column*) da tabela `Orçamentos Consolidados`, e **não uma medida** (measure). O nome dado ("medida") e a sintaxe (`Nome = expressão`) são idênticos aos de uma medida, mas o metadado do modelo (`dax_columns`, e não `dax_measures`) confirma que o objeto está fisicamente materializado como coluna na tabela, avaliado linha a linha em contexto de linha — não em contexto de filtro. A Seção 3 foi ajustada de acordo.

---

## 2. Consulta Power Query — `Orçamentos Consolidados`

### 2.1 Código-fonte

```m
let
    Source = Excel.Workbook(File.Contents("C:\Users\leonardo.meneghini\Documents\Orcamentos\fontes\orcamentos_todos_consolidado.xlsx"), null, true),
    #"Orçamentos Consolidados_Sheet" = Source{[Item="Orçamentos Consolidados",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(#"Orçamentos Consolidados_Sheet", [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Valor (R$)", type number}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Changed Type", "Requisição", Splitter.SplitTextByDelimiter("_", QuoteStyle.None), {"Requisição.1", "Requisição.2", "Requisição.3"})
in
    #"Split Column by Delimiter"
```

### 2.2 Passo a passo

| Etapa | Nome no Power Query | O que faz |
|---|---|---|
| 1 | `Source` | Abre o arquivo Excel local `orcamentos_todos_consolidado.xlsx` (caminho fixo, absoluto) usando `Excel.Workbook`, com `useHeaders = null` e `delayTypes = true`, retornando a lista de itens (planilhas/tabelas) do arquivo. |
| 2 | `#"Orçamentos Consolidados_Sheet"` | Seleciona especificamente a planilha (`Kind="Sheet"`) de nome **"Orçamentos Consolidados"** dentro do workbook e extrai sua coluna `[Data]`, isto é, o conteúdo tabular bruto da aba. |
| 3 | `#"Promoted Headers"` | Promove a primeira linha da tabela a cabeçalho de colunas (`PromoteAllScalars=true`), ou seja, os nomes das colunas passam a ser os valores que estavam na primeira linha da planilha. |
| 4 | `#"Changed Type"` | Converte a coluna **`Valor (R$)`** para o tipo numérico (`type number`), garantindo que valores monetários sejam tratados como números (e não texto) para cálculos e agregações posteriores. |
| 5 | `#"Split Column by Delimiter"` | Divide a coluna **`Requisição`** em até três novas colunas (`Requisição.1`, `Requisição.2`, `Requisição.3`), usando o caractere **`_` (underscore)** como delimitador, sem tratamento de aspas (`QuoteStyle.None`). |

### 2.3 Resultado final

A consulta retorna uma tabela com todas as colunas originais da aba "Orçamentos Consolidados", exceto que:
- A coluna `Requisição` original é substituída por três colunas fragmentadas (`Requisição.1`, `.2`, `.3`).
- A coluna `Valor (R$)` está tipada como número.

### 2.4 Observações e pontos de atenção

- **Caminho de arquivo fixo (hardcoded):** o caminho `C:\Users\leonardo.meneghini\Documents\Orcamentos\fontes\...` é local à máquina do autor. Se o relatório for aberto por outro usuário ou publicado no Power BI Service sem um gateway/ajuste de fonte de dados, a atualização falhará. Recomenda-se migrar para um local compartilhado (SharePoint/OneDrive) ou usar um parâmetro de caminho.
- **Dependência do nome exato da aba:** a etapa 2 depende de a planilha se chamar exatamente `"Orçamentos Consolidados"`. Uma renomeação da aba na origem quebra a consulta.
- **`Requisição.1` é usada como chave** na medida DAX abaixo (para cruzar com a tabela de contratos) — portanto o padrão de preenchimento da coluna `Requisição` (ex.: `PREFIXO_algo_algo`) deve ser mantido consistente na fonte.
- Se alguma linha de `Requisição` tiver menos de 3 segmentos separados por `_`, as colunas excedentes ficarão `null`; se tiver mais de 3, o conteúdo extra permanece concatenado na terceira coluna (`Requisição.3`).

---

## 3. Coluna calculada DAX — `Secretaria/Órgão`

*(Tabela: `Orçamentos Consolidados`. Confirmado via extração do `.pbix` como **coluna calculada**, não medida — ver observação na Seção 1.)*

### 3.1 Código-fonte

```dax
Secretaria/Órgão =
VAR requisicao = 'Orçamentos Consolidados'[Requisição.1]
VAR secretariaEncontrada =
    LOOKUPVALUE(
        'Contrato 98013 -202 Aditivo II'[SECRETARIA],
        'Contrato 98013 -202 Aditivo II'[Prefixo],
        requisicao
    )
RETURN
    IF(
        ISBLANK(secretariaEncontrada),
        "NE",
        secretariaEncontrada
    )
```

### 3.2 Passo a passo

1. **`requisicao`**: armazena, para o contexto de linha atual, o valor da coluna `Requisição.1` da tabela `Orçamentos Consolidados` (o primeiro segmento da requisição, gerado pela etapa de split do Power Query, tipicamente o prefixo identificador do órgão/secretaria).
2. **`secretariaEncontrada`**: usa `LOOKUPVALUE` para buscar, na tabela `Contrato 98013-202 Aditivo II`, a linha cuja coluna `Prefixo` seja igual a `requisicao`, retornando o valor correspondente da coluna `SECRETARIA`.
3. **`RETURN ... IF`**: se a busca não encontrar correspondência (`secretariaEncontrada` fica em branco), a medida retorna o texto **"NE"** (provavelmente abreviação de "Não Encontrado"/"Não Especificado"); caso contrário, retorna o nome da secretaria encontrada.

### 3.3 Propósito de negócio

A medida funciona como um **"De-Para" (lookup) dinâmico**: a partir do prefixo da requisição de cada orçamento, ela identifica automaticamente a qual secretaria/órgão da prefeitura aquele orçamento pertence, com base em um mapeamento cadastrado no contrato de referência (`Contrato 98013-202 Aditivo II`). Isso evita a necessidade de preenchimento manual da secretaria em cada orçamento.

### 3.4 Observações e pontos de atenção

- **`LOOKUPVALUE` exige correspondência exata e única.** Se houver mais de um `Prefixo` idêntico na tabela `Contrato 98013-202 Aditivo II`, a medida retornará **erro** em vez de um valor — vale validar que a coluna `Prefixo` não tenha duplicados.
- **Sensibilidade a formatação do prefixo:** diferenças de maiúsculas/minúsculas, espaços extras ou zeros à esquerda entre `Requisição.1` e `Prefixo` impedem o casamento e resultam em "NE". Recomenda-se padronizar (ex.: `TRIM`/`UPPER`) em ambas as tabelas, caso ocorram inconsistências.
- **É uma coluna calculada, não uma medida.** Confirmado pela extração do modelo (`dax_columns`). Isso significa que o valor é **calculado uma vez, linha a linha, no momento da atualização do modelo** e fica armazenado/materializado na tabela (impactando o tamanho do modelo), ao contrário de uma medida, que seria recalculada dinamicamente em cada contexto de filtro do visual. Na prática, para este caso, o comportamento visível é equivalente (um valor de "Secretaria/Órgão" por linha), mas há diferenças relevantes: (a) uma coluna calculada pode ser usada em eixos, agrupamentos e fatias de segmentação/slicer diretamente, o que uma medida não permite; (b) o valor não reage a filtros de contexto de visual — é fixo por linha desde o processamento (refresh) do modelo.
- **"NE" como fallback:** cidades/órgãos sem prefixo cadastrado no contrato caem nessa categoria — útil para auditoria de dados não mapeados, mas deve ser monitorado para não distorcer análises agregadas por secretaria.

---

## 4. Modelo de dados completo (extraído do `.pbix`)

O arquivo `Contratinho__v_1_0_3.pbix` foi aberto diretamente (fora do Power BI Desktop, via leitura do `DataModel` interno) para extrair o modelo tabular completo. O modelo contém **3 tabelas**, e não apenas as duas descritas nas seções 2 e 3:

| Tabela | Linhas | Colunas | Origem (arquivo/aba) |
|---|---|---|---|
| `Orçamentos Consolidados` | 1.851 | 9 | `orcamentos_todos_consolidado.xlsx`, aba "Orçamentos Consolidados" |
| `Contrato 98013 -202 Aditivo II` | 78 | 14 | `ref.xlsx`, aba "Contrato 98013 -202 Aditivo II" |
| `Tabela 1 (Contrato 98013 -202 Aditivo II)` | 67 | 14 | `ref.xlsx`, mesma aba, carregada por uma **segunda consulta separada** |

Ou seja, existe uma **terceira fonte de dados** (`ref.xlsx`) além da `orcamentos_todos_consolidado.xlsx` já documentada, e essa mesma aba do `ref.xlsx` é carregada **duas vezes**, por duas consultas Power Query distintas, gerando duas tabelas paralelas com conteúdo semelhante mas não idêntico (78 vs. 67 linhas).

Versão do Power BI Desktop usada para salvar o arquivo: **2.143.954.0 (25.05)**.

### 4.1 Consulta Power Query — `Contrato 98013 -202 Aditivo II`

```m
let
    Source = Excel.Workbook(File.Contents("C:\Users\leonardo.meneghini\Documents\Orcamentos\fontes\ref.xlsx"), null, true),
    #"Contrato 98013 -202 Aditivo II_Sheet" = Source{[Item="Contrato 98013 -202 Aditivo II",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(#"Contrato 98013 -202 Aditivo II_Sheet", [PromoteAllScalars=true]),
    #"Removed Columns" = Table.RemoveColumns(#"Promoted Headers",{"Column15"})
in
    #"Removed Columns"
```

Carrega a aba "Contrato 98013 -202 Aditivo II" de `ref.xlsx`, promove a primeira linha a cabeçalho e remove uma coluna residual sem nome útil (`Column15` — típica de uma coluna vazia ou de fórmula auxiliar deixada na planilha de origem). É **esta tabela** (78 linhas) que alimenta o `LOOKUPVALUE` da Seção 3.

Colunas: `Prefixo`, `MÊS/ANO`, `PROCESSO SEI`, `SECRETARIA`, `ORÇAMENTO`, `DATA ORÇAMENTO`, `VALOR`, `PL APROVADO`, `DESPACHO SECTIC`, `DATA APROVAÇÃO SECTIC`, `N.E`, `ACEITE TÉCNICO`, `VALOR ACEITE TÉCNICO`, `NOTA FISCAL`.

**Ponto de atenção (qualidade de dados):** ao contrário de `Valor (R$)` na tabela `Orçamentos Consolidados` (convertida para `number`), a coluna `VALOR` aqui **permanece como texto (`string`)** — não há etapa `Changed Type` nesta consulta. Qualquer cálculo numérico sobre `VALOR` desta tabela exigirá conversão explícita.

### 4.2 Consulta Power Query — `Tabela 1 (Contrato 98013 -202 Aditivo II)`

```m
let
    Fonte = Excel.Workbook(File.Contents("C:\Users\leonardo.meneghini\Documents\Orcamentos\fontes\ref.xlsx"), null, false),
    #"Contrato 98013 -202 Aditivo II_sheet" = Fonte{[Item="Contrato 98013 -202 Aditivo II",Kind="Sheet"]}[Data],
    #"Linhas Inferiores Removidas" = Table.RemoveLastN(#"Contrato 98013 -202 Aditivo II_sheet", 11),
    #"Outras Colunas Removidas" = Table.SelectColumns(#"Linhas Inferiores Removidas", {"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14"}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Outras Colunas Removidas", [PromoteAllScalars=true])
in
    #"Promoted Headers"
```

Esta é uma **segunda leitura independente** da mesma aba "Contrato 98013 -202 Aditivo II" de `ref.xlsx`, mas com uma abordagem diferente: abre o Excel sem detecção automática de cabeçalhos (`useHeaders = false`), remove as **11 últimas linhas** da planilha (provavelmente linhas de totais/rodapé/observações que não fazem parte da tabela de dados), seleciona apenas as 14 primeiras colunas por posição (`Column1`...`Column14`) e só então promove a primeira linha a cabeçalho.

O resultado final tem as mesmas 14 colunas nominais da tabela da Seção 4.1, mas **67 linhas** em vez de 78 — a diferença de 11 linhas bate exatamente com o `RemoveLastN(..., 11)` aplicado aqui e ausente na consulta da Seção 4.1, o que sugere que a tabela da Seção 4.1 **inclui linhas de rodapé/observação da planilha como se fossem dados**, enquanto esta segunda consulta as exclui corretamente.

### 4.3 Relacionamento entre tabelas

O modelo define **um único relacionamento**:

| De (tabela) | Coluna | Para (tabela) | Coluna | Cardinalidade | Filtro cruzado | Ativo |
|---|---|---|---|---|---|---|
| `Contrato 98013 -202 Aditivo II` | `Prefixo` | `Tabela 1 (Contrato 98013 -202 Aditivo II)` | `Prefixo` | Muitos-para-um (M:1) | Único sentido | Sim |

**Observação relevante:** este relacionamento liga as **duas tabelas de contrato entre si** (`Contrato 98013 -202 Aditivo II` → `Tabela 1 (...)`) — **não** liga `Orçamentos Consolidados` a nenhuma das duas. A coluna calculada `Secretaria/Órgão` (Seção 3) usa `LOOKUPVALUE`, que **não depende de relacionamentos do modelo** — ela varre `Contrato 98013 -202 Aditivo II` diretamente por valor. Ou seja:

- Não existe relacionamento formal entre `Orçamentos Consolidados` e as tabelas de contrato; o cruzamento é feito 100% via DAX (`LOOKUPVALUE`), não via modelo relacional.
- A tabela `Tabela 1 (Contrato 98013 -202 Aditivo II)` e o relacionamento que a envolve **não aparentam ser utilizados por nenhum visual do relatório** (ver Seção 5) nem pela coluna calculada — é um objeto que parece remanescente de uma versão anterior do arquivo, candidato a limpeza/remoção caso se confirme que não é referenciado em nenhuma outra parte do modelo.

### 4.4 Estatísticas de colunas (cardinalidade)

Alguns destaques da extração de estatísticas do modelo, úteis para dimensionar o relatório:

- `Orçamentos Consolidados[Secretaria/Órgão]` (a coluna calculada) tem **15 valores distintos** nas 1.851 linhas — ou seja, 14 secretarias mapeadas + o rótulo `"NE"`.
- `Contrato 98013 -202 Aditivo II[SECRETARIA]` também tem 14 valores distintos, consistente com o ponto acima.
- Colunas como `N.E`, `ACEITE TÉCNICO`, `VALOR ACEITE TÉCNICO` e `NOTA FISCAL` (em ambas as tabelas de contrato) têm **cardinalidade 1** (um único valor, ou totalmente vazias) — indício de que esses campos não estão sendo preenchidos na planilha de origem e hoje não agregam informação ao modelo.

---

## 5. Estrutura do relatório (páginas e visuais)

O relatório (`Report/Layout`) tem **4 páginas**:

| # | Página | Visual(is) | Campos usados |
|---|---|---|---|
| 1 | **"1) Soma por Secret."** | Tabela (`tableEx`) intitulada **"TOTAL GASTO NO CONTRATO (R$)"** | `SUM(Orçamentos Consolidados[Valor (R$)])` |
| | | Gráfico de colunas (`columnChart`) | Categoria/Série = `Secretaria/Órgão`; Y = `CountNonNull(Valor (R$))` |
| | | Caixa de texto (`textbox`) | — |
| 2 | **"2) Ranking por tipo de Serviço (em R$)"** | Gráfico de barras agrupadas (`clusteredBarChart`) | Categoria = `Servico`; Y = `CountNonNull(Valor (R$))` |
| 3 | **"3) Ranking por tipo de Serviço (contagem)"** | Funil (`funnel`) | Categoria = `Servico`; Y = `CountNonNull(Servico)` |
| 4 | **"lista NE"** | Tabela (`tableEx`) | `Requisição.1`, `Secretaria/Órgão`, `Valor (R$)` |

**Observações sobre os visuais:**

- Nas páginas 2 e 3, apesar dos títulos indicarem "em R$" e "contagem" respectivamente, **ambos os visuais usam `CountNonNull`** (contagem de linhas não vazias) como medida do eixo Y — nenhum dos dois soma efetivamente `Valor (R$)`. Ou seja, a página 2 ("Ranking por tipo de Serviço em R$") hoje mostra uma **contagem** de orçamentos por serviço, não uma soma de valores em reais, apesar do nome sugerir o contrário. Vale confirmar se esse é o comportamento pretendido ou um ajuste pendente no relatório.
- A página **"lista NE"**, apesar do nome, **não está filtrada pela coluna `Secretaria/Órgão = "NE"`**. O filtro efetivamente aplicado ao visual é sobre `Valor (R$)`, restringindo a exibição a linhas com valor no intervalo aproximado **entre -0,0001 e 0** (ou seja, valores nulos/zerados ou levemente negativos por arredondamento). Isso sugere que a página foi originalmente pensada para listar requisições "Não Encontradas" (`"NE"`) mas, na versão atual do arquivo, o filtro configurado captura **orçamentos sem valor monetário**, não orçamentos sem secretaria mapeada — uma possível inconsistência entre o nome da página e o filtro realmente aplicado, que vale revisar com o autor do relatório.

---

## 6. Governança de RLS e segurança

A extração do modelo não encontrou:
- Nenhuma regra de **RLS (Row-Level Security)** configurada (`model.rls` vazio).
- Nenhuma **perspectiva** (`perspectives` vazio).

Ou seja, qualquer usuário com acesso ao relatório publicado enxerga a totalidade dos dados, sem segmentação por perfil.

---

## 7. Síntese das descobertas da extração do `.pbix`

1. O modelo tem **3 tabelas**, não 2 — há uma tabela extra (`Tabela 1 (Contrato 98013 -202 Aditivo II)`) que parece redundante/não utilizada.
2. Existe uma **terceira fonte de dados** (`ref.xlsx`), além de `orcamentos_todos_consolidado.xlsx`, também com caminho absoluto fixo na máquina do autor (mesmo diretório `...\Orcamentos\fontes\`).
3. `Secretaria/Órgão` é **coluna calculada**, não medida (corrigido na Seção 3).
4. Existe um **relacionamento M:1** entre as duas tabelas de contrato (por `Prefixo`), mas ele **não conecta `Orçamentos Consolidados` ao restante do modelo** — o cruzamento com a tabela de orçamentos é feito só via `LOOKUPVALUE` na coluna calculada.
5. A coluna `VALOR` da(s) tabela(s) de contrato está em **texto**, diferente de `Valor (R$)` em `Orçamentos Consolidados`, que é numérica — inconsistência de tipos entre tabelas semanticamente equivalentes.
6. As duas consultas que leem a mesma aba de `ref.xlsx` produzem **contagens de linha diferentes** (78 vs. 67) por tratarem diferentemente as linhas de rodapé da planilha — só uma delas (`Tabela 1 (...)`, com `RemoveLastN(11)`) parece limpar corretamente o rodapé.
7. Os visuais de "ranking por tipo de serviço" (páginas 2 e 3) usam contagem (`CountNonNull`) em ambos os casos, não soma de valores, apesar de uma delas ter "em R$" no título.
8. A página "lista NE" está filtrada por `Valor (R$)` próximo de zero, não pelo rótulo `"NE"` da coluna calculada — possível divergência entre intenção e implementação.
9. Não há RLS nem perspectivas configuradas no modelo.

---

## 8. Resumo das dependências entre os objetos (atualizado)

```
orcamentos_todos_consolidado.xlsx (aba "Orçamentos Consolidados")
        │  Power Query
        ▼
Tabela "Orçamentos Consolidados" (1.851 linhas / 9 colunas)
  colunas: ..., Valor (R$) [number], Requisição.1, Requisição.2, Requisição.3, Secretaria/Órgão [coluna calculada]
        │
        │  DAX (LOOKUPVALUE: Requisição.1 = Prefixo) — SEM relacionamento formal no modelo
        ▼
Tabela "Contrato 98013 -202 Aditivo II" (78 linhas / 14 colunas)  ◄──┐  fonte: ref.xlsx
  colunas: Prefixo, SECRETARIA, VALOR [texto], ...                   │
        │                                                            │
        │  Relacionamento M:1 (Prefixo = Prefixo, ativo)             │  mesma aba,
        ▼                                                            │  2ª consulta
Tabela "Tabela 1 (Contrato 98013 -202 Aditivo II)" (67 linhas) ──────┘  fonte: ref.xlsx
  (aparenta não ser usada em nenhum visual do relatório)

Coluna calculada "Secretaria/Órgão"  →  nome da secretaria ou "NE"
        │
        ▼
Relatório (4 páginas): "1) Soma por Secret." · "2) Ranking por tipo de Serviço (em R$)" ·
                        "3) Ranking por tipo de Serviço (contagem)" · "lista NE"
```
