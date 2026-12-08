# 🔎 Comparativo das versões + Relatório de testes

**Data:** teste executado em ambiente isolado (clone limpo da branch do PR + venv Python próprio).
**Nenhuma versão foi removida** — as três convivem no repositório e atendem a usos diferentes.

---

## 1. Ambiente isolado de teste

| Item | Detalhe |
|---|---|
| Ambiente | Diretório isolado com **clone limpo** da branch `vibe/escala-5x2-dashboard-edffa3` + **venv Python** dedicado (dependências instaladas só lá: `openpyxl`, `formulas`) |
| Motor de planilha | Recálculo real das fórmulas com o motor open-source **`formulas`** (avalia as fórmulas gravadas no .xlsx de forma independente do Excel) |
| Limitação do sandbox | Sem Docker ativo e sem root — LibreOffice/Excel GUI não pôde ser instalado; por isso o recálculo foi feito pelo motor `formulas` e a lógica, também simulada em Python |

## 2. Testes executados (todos no ambiente isolado)

| # | Teste | Cobertura | Resultado |
|---|---|---|---|
| 1 | `scripts/gerar_excel.py` | Simulação em Python da lógica exata das fórmulas + construção do .xlsx | ✅ 5/5 meses OK (2025-01, 2025-02, 2025-07, 2025-11, 2026-03) |
| 2 | `scripts/gerador_escala.py` | Gerador CSV (Power BI) — 2 meses, com `--seed` | ✅ 1.116 e 1.080 registros, alertas e resumo gerados |
| 3 | `scripts/teste_regras.js` | Lógica do app web | ✅ todos passaram (5x2, 42h, 2 domingos, cobertura, ≤6 dias seguidos) |
| 4 | `scripts/validar_xlsx.py` | Estrutura do .xlsx (6 abas, 31.248 fórmulas, 12 nomes definidos, formatação condicional, 3 gráficos) | ✅ |
| 5 | `scripts/validar_xlsx.py` (motor de fórmulas) | **Recálculo real das fórmulas** vs. referência: situação, entrada, saída, horas; regras no resultado | ✅ **124/124 células idênticas** · 2 domingos de folga/funcionário · 42h em 100% das semanas completas |

## 3. Comparativo das versões

| Critério | 📊 Excel + VBA | 🛒 App web | 🐍 Python + Power BI |
|---|---|---|---|
| Padronização (o que a gerência pediu) | **★★★★★** planilha .xlsx/.xlsm padrão de mercado | ★★☆ exige abrir HTML | ★★★ depende de rodar script |
| Instalação / barreira de uso | **Nenhuma** — abrir e usar (fórmulas funcionam sem macro) | Nenhuma, mas fora do "mundo Excel" | Precisa Python (ou alguém do CPD) |
| Automação da escala | **★★★★★** trocou mês/ano → recalcula; macros de botões opcionais | ★★★★★ botões completos | ★★★★ via linha de comando |
| Dashboard visual | ★★★★ cartões + gráficos na planilha | **★★★★★** mais rico e com filtros | **★★★★★** Power BI profissional |
| Filtros interativos | ★★★ filtros de tabela | ★★★★ mês/ano/setor/funcionário/dia/situação | **★★★★★** segmentações |
| Power BI / BI corporativo | ★★★★ aba BaseDados pronta | ★★ exporta CSV/XLS | **★★★★★** CSVs + consultas M + DAX prontas |
| Histórico mensal | ★★★★ aba Histórico (macro) | ★★★ no navegador | **★★★★★** pastas mensais |
| Manutenção pelo usuário (nomes, férias) | **★★★★★** edita a própria aba Config | ★★★ edita no código ou na tela | ★★ edita CSV |
| Impressão / distribuição | **★★★★★** imprimir a aba direto | ★★★ via navegador | ★★ via Power BI |
| Risco técnico | Baixo (fórmulas) / médio (habilitar macro) | Baixo | Médio (ambiente) |

## 4. Veredito — qual é a melhor?

**Para a realidade da gerência do supermercado: a versão Excel + VBA (`excel/Escala_Supermercado.xlsx`) é a melhor escolha como ferramenta principal**, porque:

1. É o formato que o cliente pediu explicitamente ("planilha no Excel mesmo"), padronizado, sem instalação e sem depender de internet;
2. A automação é por fórmulas (abrir, trocar mês/ano e pronto) — os botões VBA são opcionais e a planilha continua 100% funcional mesmo sem habilitar macro;
3. Férias, afastamentos e trocas de nomes são editados diretamente na aba Config, pela própria equipe;
4. A aba BaseDados já nasce no formato exato que o Power BI consome, sem trabalho extra.

**Arquitetura recomendada (as três versões se completam):**

```
Planilha Excel (+VBA)  →  ferramenta de operação diária e oficial
        │ aba BaseDados
        ▼
Power BI (consultas M + DAX prontas)  →  camada gerencial para a diretoria
App web + gerador Python              →  apoio: simular cenários, reorganizar folgas, backup
```

## 5. Como reproduzir os testes

```bash
python3 -m venv venv && source venv/bin/activate
pip install openpyxl formulas
python scripts/gerar_excel.py          # teste 1
python scripts/gerador_escala.py 2025 1  # teste 2
node scripts/teste_regras.js           # teste 3
python scripts/validar_xlsx.py excel/Escala_Supermercado.xlsx  # testes 4 e 5
```
