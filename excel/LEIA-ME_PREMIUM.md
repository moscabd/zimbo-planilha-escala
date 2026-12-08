# ✨ Versão Premium — Escala_Supermercado_Premium.xlsx

Mesma inteligência da planilha padrão (fórmulas idênticas, validadas 124/124 células
pelo motor de cálculo e testadas de 2025 a 2030), com **design redesenhado** para o
uso no dia a dia: minimalista, limpa e profissional.

## O que mudou em relação à versão padrão

| Item | Padrão | Premium |
|---|---|---|
| Paleta | Verde escuro corporativo | Tinta `#0F172A` + acento esmeralda `#10B981`, fundo branco |
| Dashboard | Cartões simples, 3 gráficos | Cartões KPI com faixa de acento, 10 indicadores, 4 gráficos |
| Abas | Ordem técnica | Ordem de uso: Dashboard → Escala → Config → Alertas → BaseDados → Histórico, com cores de aba |
| Escala | Cabeçalho simples | Cabeçalho em tinta, SÁB/DOM destacados em azul/vermelho, painéis congelados |
| Alertas | Total do mês | + colunas **Dias abaixo** e **% do mês OK** por setor |
| Cobertura | Alerta por setor/dia | + cartão **% Cobertura OK no mês** e gráfico **Cobertura por horário** |
| Jornada | Horas previstas | + cartão **Dias acima da jornada (HE)** e tabela **Horas × Jornada × Diferença** por funcionário |

## Indicadores novos do Dashboard (pedido do cliente)

- **% Cobertura OK no mês** — proporção de setor×dia com cobertura ≥ mínimo.
- **Dias acima da jornada (HE)** — dias em que alguém passou de 8h24 (sobe somente
  se houver edição manual; a escala automática respeita 42h/semana por construção).
- **Horas no mês × Jornada × Diferença** por funcionário — controle fino de jornada.
- **Distribuição de folgas por setor** e **Cobertura operacional por horário** — os
  dois gráficos que faltavam na auditoria.

## Como usar

Idêntico à versão padrão: veja o [Guia para leigos](../docs/GUIA_LEIGO.md).
A única diferença é a ordem das abas. Os botões são os mesmos do módulo
`Modulo_Escala.bas` (a macro `CriarBotoes` cria os botões na aba Dashboard,
que continua existindo com esse nome).

## Regeneração

```bash
python3 scripts/gerar_excel_premium.py   # gera excel/Escala_Supermercado_Premium.xlsx
python3 scripts/validar_xlsx.py excel/Escala_Supermercado_Premium.xlsx
```

## Quadro de funcionários (atualizado)

**Jaine Claudio Silva** migrou de Padaria para **Açougue** (8 pessoas), conforme a
lista mais recente do cliente. Padaria fica com 3. Comprador e Conferente seguem
fora do quadro operacional de 36. Correção aplicada também na versão padrão, no
app web e nos CSVs de exemplo.
