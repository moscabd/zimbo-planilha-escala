# Power Query M — Consultas do dashboard de escala

> **Como conectar:** no Power BI Desktop, use **Pasta** como origem apontando para a pasta
> `dados/gerado/` do repositório (onde o gerador salva `escala_AAAA-MM.csv`,
> `alertas_AAAA-MM.csv` e `resumo_AAAA-MM.csv`). Assim, cada mês gerado entra
> automaticamente no histórico e o dashboard se atualiza ao clicar em **Atualizar**.
>
> Todo o código abaixo é colado em **Transformar Dados → Consulta em Branco → Editor Avançado**.

---

## 1. Parâmetros (parâmetros de entrada no Power BI)

Crie dois parâmetros de texto em **Gerenciar Parâmetros**:

- `pAno` (texto, atual: `2025`)
- `pMes` (texto, atual: `01`)

Eles alimentam os filtros de Mês/Ano e podem ser trocados por segmentações de dados
(segmentação "Ano" e "Mês" vindas da tabela `Calendario`).

---

## 2. Consulta `Funcionarios`

```powerquery
let
    Origem = Csv.Document(File.Contents("C:\escala-supermercado\dados\funcionarios.csv"), [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.None]),
    Promover = Table.PromoteHeaders(Origem, [PromoteAllScalars=true]),
    Tipar = Table.TransformColumnTypes(Promover, {{"id", Int64.Type}, {"nome", type text}, {"setor", type text}, {"cargo", type text}, {"carga_semanal_h", Int64.Type}, {"escala", type text}, {"jornada", type text}})
in
    Tipar
```

## 3. Consulta `Escala` (histórico de todos os meses)

```powerquery
let
    Origem = Folder.Files("C:\escala-supermercado\dados\gerado"),
    SoEscalas = Table.SelectRows(Origem, each Text.StartsWith([Name], "escala_")),
    Csvs = Table.AddColumn(SoEscalas, "Dados", each Csv.Document([Content], [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.None])),
    Promovidos = Table.TransformColumns(Csvs, {{"Dados", each Table.PromoteHeaders(_, [PromoteAllScalars=true])}}),
    Expandido = Table.ExpandTableColumn(Promovidos, "Dados",
        {"Nome do funcionário","Setor","Cargo","Data","Dia da semana","Horário de entrada","Horário de saída","Intervalo","Total de horas trabalhadas","Situação","Domingo trabalhado","Domingo de folga"}),
    Tipar = Table.TransformColumnTypes(Expandido, {
        {"Data", type date},
        {"Total de horas trabalhadas", type number},
        {"Nome do funcionário", type text}, {"Setor", type text}, {"Cargo", type text},
        {"Dia da semana", type text}, {"Horário de entrada", type text}, {"Horário de saída", type text},
        {"Intervalo", type text}, {"Situação", type text},
        {"Domingo trabalhado", type text}, {"Domingo de folga", type text}}),
    AnoMes = Table.AddColumn(Tipar, "AnoMes", each Date.ToText([Data], "yyyy-MM"), type text),
    Ordem = Table.Sort(AnoMes, {{"Data", Order.Ascending}, {"Nome do funcionário", Order.Ascending}})
in
    Ordem
```

## 4. Consulta `Alertas` (histórico de alertas de cobertura)

```powerquery
let
    Origem = Folder.Files("C:\escala-supermercado\dados\gerado"),
    SoAlertas = Table.SelectRows(Origem, each Text.StartsWith([Name], "alertas_")),
    Csvs = Table.AddColumn(SoAlertas, "Dados", each Csv.Document([Content], [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.None])),
    Promovidos = Table.TransformColumns(Csvs, {{"Dados", each Table.PromoteHeaders(_, [PromoteAllScalars=true])}}),
    Expandido = Table.ExpandTableColumn(Promovidos, "Dados",
        {"Data","Dia da semana","Setor","Presentes","Mínimo","Sugestão"}),
    Tipar = Table.TransformColumnTypes(Expandido, {{"Data", type date}, {"Presentes", Int64.Type}, {"Mínimo", Int64.Type}})
in
    Tipar
```

## 5. Consulta `ResumoHoras` (horas por semana ISO e domingos)

```powerquery
let
    Origem = Folder.Files("C:\escala-supermercado\dados\gerado"),
    SoResumo = Table.SelectRows(Origem, each Text.StartsWith([Name], "resumo_")),
    Csvs = Table.AddColumn(SoResumo, "Dados", each Csv.Document([Content], [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.None])),
    Promovidos = Table.TransformColumns(Csvs, {{"Dados", each Table.PromoteHeaders(_, [PromoteAllScalars=true])}}),
    Expandido = Table.ExpandTableColumn(Promovidos, "Dados",
        {"Semana (início)","Nome do funcionário","Setor","Horas previstas","Horas trabalhadas","Possíveis horas extras"})
in
    Expandido
```

## 6. Consulta `Calendario`

```powerquery
let
    DataMin = Date.From(List.Min(#"Escala"[Data])),
    DataMax = Date.From(List.Max(#"Escala"[Data])),
    Dias = List.Dates(DataMin, Duration.Days(DataMax - DataMin) + 1, #duration(1,0,0,0)),
    Tabela = Table.FromList(Dias, Splitter.SplitByNothing(), {"Data"}),
    Tipar = Table.TransformColumnTypes(Tabela, {{"Data", type date}}),
    Colunas = Table.AddColumn(Tipar, "Ano", each Date.Year([Data]), Int64.Type),
    AnoMesN = Table.AddColumn(Colunas, "AnoMesNum", each Date.Year([Data]) * 100 + Date.Month([Data]), Int64.Type),
    Mes = Table.AddColumn(AnoMesN, "Mês", each Date.MonthName([Data]), type text),
    MesN = Table.AddColumn(Mes, "Mês Nº", each Date.Month([Data]), Int64.Type),
    DiaSemana = Table.AddColumn(MesN, "Dia da Semana", each Date.DayOfWeekName([Data]), type text),
    SemOrdem = Table.AddColumn(DiaSemana, "Ordem Semana", each Date.DayOfWeek([Data], Day.Monday), Int64.Type),
    IsDomingo = Table.AddColumn(SemOrdem, "É Domingo", each Date.DayOfWeek([Data]) = 0, type logical),
    AnoMes = Table.AddColumn(IsDomingo, "AnoMês", each Date.ToText([Data], "yyyy-MM"), type text)
in
    AnoMes
```

## 7. Coluna condicional de cor (adicionar na `Escala`)

```powerquery
CorSituacao = Table.AddColumn(SeuPassoAnterior, "CorSituacao", each
    if [Situação] = "Trabalhando" then "Verde"
    else if [Situação] = "Folga" then "Vermelho"
    else if [Situação] = "Férias" then "Azul"
    else if [Situação] = "Afastamento" then "Cinza"
    else "Amarelo", type text)
```

---

### Relação do modelo (Modelexibição → Relações)

| Tabela      | Coluna             | → | Tabela     | Coluna           | Cardinalidade |
|-------------|--------------------|---|------------|------------------|---------------|
| Escala      | `Data`             | → | Calendario | `Data`           | M:1           |
| Escala      | `Nome do funcionário` | → | Funcionarios | `nome`       | M:1           |
| Alertas     | `Data`             | → | Calendario | `Data`           | M:1           |
| ResumoHoras | `Nome do funcionário` | → | Funcionarios | `nome`       | M:1           |

### Atualização mensal (automação)

1. Gere o mês novo (app web → **EXPORTAR EXCEL**/CSV, ou `python3 scripts/gerador_escala.py AAAA MM`).
2. Os CSVs caem em `dados/gerado/`.
3. No Power BI: **Página Inicial → Atualizar**. O histórico cresce mês a mês automaticamente.
4. Opcional (Power Automate): fluxo agendado mensal que executa o gerador e atualiza o dataset via gateway local.
