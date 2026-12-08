# Guia de montagem do Dashboard no Power BI Desktop

Solução completa: geração automática da escala (app web ou script Python) + histórico em CSV +
dashboard gerencial no Power BI com Power Query e DAX.

---

## Parte 0 — Fonte principal: a planilha Excel (recomendada)

Abra `excel/Escala_Supermercado.xlsx` e no Power BI use **Obter Dados → Pasta de Trabalho**,
selecionando a aba **BaseDados** (tabela automática com todas as colunas). Os CSVs da pasta
`dados/gerado/` continuam funcionando como alternativa.

## Parte 1 — Gerar os dados

### Opção A — Aplicação web (sem instalar nada)
1. Abra `app/index.html` no navegador (basta dar dois cliques).
2. Escolha **Mês/Ano** → **⚙️ GERAR ESCALA**.
3. O sistema gera automaticamente a escala 5x2 · 42h · 2 domingos de folga, calcula
   entrada/saída/intervalo, equilibra folgas por setor e emite alertas de cobertura.
4. **📥 EXPORTAR EXCEL** gera `escala_AAAA-MM.xls` — salve também como CSV na pasta
   `dados/gerado/` (ou use a Opção B, que já grava CSV pronto).

### Opção B — Script Python (recomendada para histórico)
```bash
python3 scripts/gerador_escala.py 2025 1                 # mês específico
python3 scripts/gerador_escala.py 2025 2 --seed 42       # REORGANIZAR FOLGAS (nova seed)
python3 scripts/gerador_escala.py 2025 1 --override 7,2025-01-15,Férias   # férias/afastamento
```
Saída em `dados/gerado/`: `escala_AAAA-MM.csv`, `alertas_AAAA-MM.csv`, `resumo_AAAA-MM.csv`.
**Botões equivalentes:** GERAR ESCALA / NOVO MÊS (novo par ano-mês) · ATUALIZAR (rodar de novo) ·
REORGANIZAR FOLGAS (`--seed`) · EXPORTAR EXCEL (abrir o CSV no Excel e salvar como .xlsx) ·
IMPRIMIR (abrir o CSV no Excel e imprimir).

## Parte 2 — Power BI

1. **Obter Dados → Pasta** → caminho `...\escala-supermercado\dados\gerado`.
2. Cole as consultas de `01_PowerQuery_M.md` (Funcionarios, Escala, Alertas, ResumoHoras, Calendario).
3. Crie as relações indicadas no fim do arquivo M.
4. Crie a tabela auxiliar `CoberturaMin` (**Inserir Dados**).
5. Cole as medidas de `02_Medidas_DAX.md`.

## Parte 3 — Layout

### Página 1 — "Visão Gerencial" (fundo escuro #1F2733, cartões claros)
- **Cartões (kpi):** Total de Funcionários · Trabalhando Hoje · De Folga Hoje ·
  Funcionários de Férias · Afastados · Domingos Trabalhados · Domingos de Folga ·
  Horas Previstas · Possíveis Horas Extras.
- **Gráfico de barras:** Funcionários por Setor (eixo: `Funcionarios[setor]`).
- **Gráfico de colunas empilhadas:** Folgas por dia da semana (eixo: `Calendario[Dia da Semana]`,
  valores: `Folgas no Período`).
- **Gráfico de linhas:** Funcionários trabalhando por dia (eixo: `Calendario[Data]`,
  valores: Trabalhando Hoje adaptado para o contexto da data).
- **Matriz:** Domingos por funcionário (`Domingos de Folga por Funcionário`).
- **Tabela:** Alertas de cobertura (com formatação amarela — atenção).
- **Cartão:** Cobertura Setor % (por setor, com formatação condicional verde/amarelo/vermelho).

### Página 2 — "Escala Mensal Detalhada"
- **Matriz de horários:** linhas = funcionário (setor/cargo), colunas = `Calendario[Data]`,
  valores = `Horário de entrada & "–" & Horário de saída`; formatação condicional por `Situação`
  (verde/vermelho/azul/cinza).
- **Tabela completa:** todas as colunas da `Escala` (nome, setor, cargo, data, dia da semana,
  entrada, saída, intervalo, total de horas, situação, domingo trabalhado, domingo de folga).
- **Calendário visual:** use o visual "Calendar" do AppSource ou uma matriz com
  `Semana` × `Dia da Semana`, valores = contagem por situação.

### Segmentações (filtros interativos) — coloque nas duas páginas
- Mês (`Calendario[Mês]`), Ano (`Calendario[Ano]`), Setor, Nome do funcionário,
  Dia da semana, Situação (Trabalhando / Folga / Férias / Afastamento).
- Use **Sincronizar Segmentações** para filtrar as duas páginas ao mesmo tempo.

### Paleta de cores
| Significado              | Cor     | Hex       |
|--------------------------|---------|-----------|
| Trabalhando              | Verde   | `#2E7D32` |
| Folga                    | Vermelho| `#C62828` |
| Férias                   | Azul    | `#1565C0` |
| Atenção / falta cobertura| Amarelo | `#F9A825` |
| Afastamento              | Cinza   | `#5F6368` |

## Parte 4 — Atualização e histórico

- Cada mês gerado cria novos CSVs; o Power Query de pasta lê tudo → **histórico automático**
  para comparação entre meses (segmente por AnoMês).
- Ao alterar o quadro de funcionários: edite `dados/funcionarios.csv` e gere novamente —
  **ATUALIZAR ESCALA** no app ou rodar o Python de novo; depois **Atualizar** no Power BI.
- Opcional: fluxo no **Power Automate** agendado (todo dia 25) que executa o gerador do mês
  seguinte e dispara a atualização do dataset (gateway de dados local).
