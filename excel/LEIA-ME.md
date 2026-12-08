# 📊 Planilha Excel — Escala_Supermercado.xlsx

Planilha **padronizada no Excel** com a escala completa dos 36 funcionários
(5x2 · 42 horas semanais · 2 domingos de folga por mês), **100% automática por fórmulas**
e com **macros VBA opcionais** para os botões de automação.

## Abas

| Aba | O que faz |
|---|---|
| **Dashboard** | Cartões (total, trabalhando hoje, folga hoje, férias, afastados, horas previstas, domingos, alertas), gráficos (funcionários por setor, folgas por dia da semana, trabalhando por dia) e lista de domingos de folga por funcionário |
| **Config** | Parâmetros (**Ano**, **Mês**, **Semente**), quadro dos 36 funcionários (com colunas de Férias e Afastamento), cobertura mínima por setor e turnos |
| **Escala** | Matriz mensal automática: cada funcionário × cada dia, com horário de entrada–saída e cores (verde = trabalhando, vermelho = folga, azul = férias, cinza = afastamento) |
| **BaseDados** | Tabela automática com todas as colunas (nome, setor, cargo, data, dia da semana, entrada, saída, intervalo, total de horas, situação, domingo trabalhado, domingo de folga) — **é a fonte do Power BI** |
| **Alertas** | Presentes × mínimo por setor a cada dia; amarelo = falta de cobertura |
| **Historico** | Arquiva os meses anteriores (via macro) para consulta e comparação |

## Como usar (sem instalar nada)

1. Abra `Escala_Supermercado.xlsx` no Excel (2016 ou superior; recomendo Microsoft 365) e clique em **Habilitar Edição**.
2. Na aba **Config**, ajuste **Ano** e **Mês** → a escala inteira recalcula sozinha (matriz, base, alertas e dashboard).
3. Para **marcar férias ou afastamento**: preencha as datas nas colunas F–H da aba Config — a escala, as horas e os alertas se ajustam automaticamente.
4. Para **reorganizar as folgas** (outra distribuição, mantendo as regras): aumente o número em **Semente** (B5).

## Ativar os botões e macros (opcional, 1 minuto)

A automação por fórmulas já funciona sem macro. Para os botões (GERAR/ATUALIZAR,
NOVO MÊS, REORGANIZAR FOLGAS, FÉRIAS/AFASTAMENTO, COPIAR HISTÓRICO, EXPORTAR CSV):

1. Pressione **ALT + F11** (editor VBA).
2. Menu **Arquivo → Importar Arquivo...** e selecione `Modulo_Escala.bas`.
3. Feche o editor, volte ao Excel, pressione **ALT + F8**, execute **CriarBotoes**.
4. Salve a pasta como **Pasta de Trabalho Habilitada para Macro (.xlsm)**.

### O que cada botão faz

| Botão | Macro | Ação |
|---|---|---|
| ATUALIZAR ESCALA | `AtualizarAgora` | Recalcula toda a escala |
| NOVO MÊS | `NovoMes` | Avança para o mês seguinte e gera a escala |
| REORGANIZAR FOLGAS | `ReorganizarFolgas` | Redistribui as folgas mantendo 5x2, 42h e 2 domingos |
| FÉRIAS / AFASTAMENTO | `MarcarAusencia` | Pergunta funcionário, tipo e período, e aplica |
| COPIAR HISTÓRICO | `CopiarParaHistorico` | Arquiva o mês atual na aba Histórico |
| EXPORTAR CSV (POWER BI) | `ExportarCSV` | Gera `escala_AAAA-MM.csv` na pasta do arquivo |

## Power BI

O dashboard do Power BI lê diretamente esta planilha:
**Obter Dados → Pasta de Trabalho → aba `BaseDados`** (ou o CSV exportado).
Consultas M e medidas DAX prontas estão em `powerbi/`.

## Regras garantidas (validadas por testes)

- Escala 5x2: 2 folgas por semana (seg–dom) para cada funcionário.
- 42h semanais: 5 dias × 8h24 (Abertura 07:00–16:24 · Intermediário 09:48–19:12 · Fechamento 11:36–21:00; domingo fecha 20:00).
- 2 domingos de folga por funcionário/mês com revezamento automático.
- Folgas giram de semana em semana e nunca concentram o mesmo setor no mesmo dia.
- Turnos alternados por semana (cobertura de abertura, pico e fechamento).
- Alertas amarelos onde a cobertura cai abaixo do mínimo (setores com 1–2 pessoas terão alertas inevitáveis no dia de folga — matemática).

> Observação: a matriz usa a semana ISO (segunda a domingo). Em semanas cortadas pela
> virada do mês, a contagem de horas usa apenas os dias do mês selecionado.
