# 🛒 Escala Inteligente — Supermercado

Solução completa e automatizada de **escala 5x2 · 42 horas semanais · 2 domingos de folga por mês**
para os **36 funcionários** do supermercado (Seg–Sáb 07h–21h, Dom 07h–20h).

## O que há neste repositório

| Caminho | Descrição |
|---|---|
| `app/index.html` | **Aplicação web interativa** — abre no navegador, gera a escala automaticamente, com todos os botões, filtros, dashboard e exportação |
| `scripts/gerador_escala.py` | **Gerador em linha de comando** — grava CSVs mensais que alimentam o Power BI (histórico) |
| `scripts/teste_regras.js` | Testes automatizados das regras (5x2, 42h, domingos, cobertura, sequências) |
| `dados/funcionarios.csv` | Base dos 36 funcionários (setor, cargo, carga) — **edite aqui para atualizar o quadro** |
| `dados/gerado/` | Escalas mensais geradas (`escala_AAAA-MM.csv`, `alertas`, `resumo`) |
| `powerbi/01_PowerQuery_M.md` | Código Power Query pronto (Funcionarios, Escala, Alertas, ResumoHoras, Calendario) |
| `powerbi/02_Medidas_DAX.md` | Todas as medidas DAX dos indicadores |
| `powerbi/03_Guia_Montagem_Dashboard.md` | Passo a passo do layout, cores, filtros e atualização mensal |

## Como usar (3 passos)

1. **App web:** abra `app/index.html` no navegador → escolha mês/ano → **⚙️ GERAR ESCALA**.
   Botões: GERAR ESCALA · ATUALIZAR ESCALA · NOVO MÊS · REORGANIZAR FOLGAS ·
   EXPORTAR EXCEL · IMPRIMIR. Marque férias/afastamentos clicando nas células da matriz.
   O histórico de cada mês fica salvo no próprio navegador.
2. **CSV/Excel para Power BI:** `python3 scripts/gerador_escala.py 2025 1`
   (variações: `--seed 42` para reorganizar folgas, `--override id,data,Férias`).
3. **Power BI:** siga `powerbi/03_Guia_Montagem_Dashboard.md` — consultas M prontas,
   medidas DAX, layout de 2 páginas (Visão Gerencial + Escala Mensal), cores
   verde/vermelho/azul/amarelo e filtros de mês, ano, setor, funcionário, dia da semana e situação.

## Regras implementadas (validadas por testes)

- ✅ Escala 5x2: exatamente 2 folgas por semana (seg–dom) por funcionário.
- ✅ 42h semanais: 5 dias × 8h24 (turnos Abertura 07:00–16:24, Intermediário 09:48–19:12,
  Fechamento 11:36–21:00; domingo fecha 20:00). Intervalo de 1h em todos os turnos.
- ✅ 2 domingos de folga por funcionário/mês, com revezamento automático.
- ✅ Folgas de 2ª a sábado equilibradas por setor (ninguém do mesmo setor folga todo junto).
- ✅ Turnos alternados por semana (cobertura de abertura, pico e fechamento).
- ✅ Máximo 6 dias consecutivos de trabalho.
- ✅ Alertas de cobertura por setor/dia (só onde é matematicamente inevitável:
  setores com 1–2 pessoas), com sugestão de reorganização.

## Testar as regras

```bash
node scripts/teste_regras.js   # ✅ TODOS OS TESTES PASSARAM
```

## Observações sobre o quadro de funcionários

- Estrutura considerada (36): Padaria 4 · Hortifrúti 2 · Operadores de Caixa 9 ·
  Fiscais de Caixa 3 · Açougue 7 · Prevenção de Perdas 2 · CPD 1 · Repositores 6 ·
  Encarregado de Reposição 1 · Motorista 1.
- **Jaine Claudio Silva** foi alocada na Padaria (4º vaga) para fechar o quadro de 36.
- **Fábio Soares (Comprador)** e **Mikael (Conferente)** constavam na lista original, mas
  não fazem parte da estrutura de 36 — adicione-os em `dados/funcionarios.csv` e gere a
  escala novamente se quiser incluí-los.
- Nomes truncados na lista original (`Mikaellen Gomes Fe`, `Weliton Cordeiro L`,
  `Mary France de Oliv`, `José Antonio Gonçalves`) devem ser completados em
  `dados/funcionarios.csv` e no início do script da app web.

## Atualização mensal

Edite `dados/funcionarios.csv` (nomes, admissões, setores) e gere o mês novo — a escala
é recalculada automaticamente com as novas regras, mantendo o histórico dos meses anteriores
em `dados/gerado/` para comparação no Power BI.
