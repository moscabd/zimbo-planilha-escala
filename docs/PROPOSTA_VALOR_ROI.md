# 💼 Proposta de Valor e ROI — Sistema de Escala do Supermercado

**Projeto:** Sistema completo de gestão de escala 5x2 · 42h · 2 domingos de folga/mês (36 funcionários)
**Investimento:** R$ 3.500 (pagamento único) — **sem mensalidade, sem assinatura, sem dependência de fornecedor**

---

## 1. Resumo executivo

Foi entregue um **sistema de escala automatizado, padronizado no Excel** (formato que a operação já domina),
com camada gerencial em **Power BI** e ferramentas de apoio, que:

- **Gera sozinho** a escala de qualquer mês de **qualquer ano** — testado e validado de 2025 até **2030**,
  incluindo fevereiro de ano bissexto (2028). A ferramenta não "vence": serve por 3 meses ou por anos.
- **Exige edição apenas para ajustes pontuais**: férias, afastamento, troca ou admissão de funcionário.
  Nesses casos, edita-se **uma linha da aba Config** (ou usa-se o botão "Férias/Afastamento") e todo o
  restante — matriz, horas, cobertura, alertas, dashboard — recalcula sozinho.
- **Garante por construção** as regras trabalhistas combinadas: 5x2 (2 folgas por semana), 42 horas
  semanais, 2 domingos de folga por mês, folgas distribuídas por setor, turnos alternados de
  abertura/fechamento e alerta automático quando a cobertura cai abaixo do mínimo.
- **Validado por testes automatizados** (lógica conferida em 5 meses diferentes + recálculo real das
  fórmulas por motor independente: 124/124 células idênticas) e com **código-fonte entregue no GitHub**
  — o cliente é dono da solução, não fica refém de assinatura.

## 2. O dia a dia da gerência com a ferramenta

| Situação | O que a gerência faz | Tempo |
|---|---|---|
| Iniciar um novo mês | Abre a planilha e troca Mês/Ano (ou clica NOVO MÊS) | segundos |
| Conferir se o mês está correto | Aba Alertas mostra automaticamente qualquer dia/setor abaixo do mínimo | 2–5 min |
| Férias ou afastamento | Preenche início/fim na aba Config (ou botão dedicado) | ~1 min |
| Troca/admissão de funcionário | Edita o nome/setor na aba Config | ~1 min |
| Distribuição de folgas "não gostei dessa" | Botão REORGANIZAR FOLGAS (redistribui mantendo todas as regras) | 1 clique |
| Enviar a escala para a equipe | Imprimir a aba Escala ou EXPORTAR CSV/Excel | 1 clique |
| Ver o mês de 6 meses atrás | Aba Histórico | 1 clique |

**Nenhuma digitação de escala dia a dia. Nenhuma fórmula para inventar. Nenhuma conta de horas na mão.**

## 3. O que a gerência deixa de fazer manualmente

Montar manualmente a escala de **36 funcionários** respeitando 5x2, 42h, 2 domingos de folga,
cobertura mínima por setor e revezamento de domingos consome, em estimativa conservadora:

| Atividade manual (sem o sistema) | Frequência | Tempo estimado |
|---|---|---|
| Montar/rearranjar a escala do mês respeitando todas as regras | mensal | 4–6 h |
| Conferir horas semanais, domingos e cobertura (conferência humana) | mensal | 2–3 h |
| Corrigir erros de folga concentrada / domingos irregulares | eventual | 1–2 h |
| Refazer tudo quando alguém entra, sai ou tira férias | eventual | 1–2 h |
| **Total** | **por mês** | **7–13 h** |

**≈ 84–156 horas/ano** de trabalho do supervisor/CPD só de escala. Com o sistema:
**minutos por mês**. A economia de horas de um único ano já cobre boa parte do investimento —
e a ferramenta continua gerando valor nos anos seguintes sem custo adicional.

## 4. Comparativo de mercado (por que R$ 3.500 é competitivo)

| Alternativa | Custo típico | Em 2 anos | Limitação |
|---|---|---|---|
| **SaaS de gestão de escalas** (assinatura por funcionário) | R$ 6–15/funcionário/mês → **R$ 216–540/mês** para 36 | **R$ 5.200–13.000** | Assinatura perpétua; dados e regras fora da empresa; cancelou, perdeu tudo |
| **Consultoria de dashboard Power BI sob medida** (só o BI, sem a automação da escala) | R$ 3.000–8.000 o projeto | — | Não gera a escala; só visualiza o que for digitado |
| **Desenvolvedor freelance** construindo do zero | 40–60 h × R$ 80–120/h = **R$ 3.200–7.200** | — | Sem garantia de regras testadas; sem documentação |
| **Este projeto** | **R$ 3.500, pagamento único** | **R$ 3.500** | Nenhuma — código, planilha e regras são do cliente |

Faixas de preço baseadas em valores praticados no mercado brasileiro para projetos/serviços equivalentes;
a assinatura de SaaS de gestão de escalas e ponto varia conforme o fornecedor.

## 5. Risco trabalhista evitado (o maior retorno)

Erro de escala não é só trabalho: é **passivo**. Jornada acima de 42h semanal sem compensação,
falta de DSR, domingos trabalhados além do combinado e intervalo suprimido geram horas extras,
multas e ações. A ferramenta **trava as regras por construção** — é matematicamente impossível
ela gerar uma semana com menos de 2 folgas, mais de 42h (por desenho: 5 dias × 8h24) ou menos
de 2 domingos de folga no mês — e **alerta em amarelo** os pontos de atenção de cobertura,
com sugestão de reorganização. **Um único problema trabalhista evitado paga o projeto várias vezes.**

## 6. O que está incluído nos R$ 3.500

| Entregável | Detalhe |
|---|---|
| **Planilha Excel** (`Escala_Supermercado.xlsx`) | 6 abas: Dashboard com cartões e gráficos, Config (parâmetros e quadro), Escala mensal colorida, BaseDados, Alertas de cobertura e Histórico — automação por fórmulas para qualquer mês/ano |
| **Macros VBA** (`Modulo_Escala.bas`) | 6 botões: ATUALIZAR, NOVO MÊS, REORGANIZAR FOLGAS, FÉRIAS/AFASTAMENTO, COPIAR HISTÓRICO, EXPORTAR CSV |
| **Dashboard Power BI** | Consultas Power Query M prontas + todas as medidas DAX + guia de montagem passo a passo (2 páginas, cores e filtros) |
| **App web de apoio** | Versão interativa no navegador para simular cenários e treinar a equipe |
| **Gerador Python** | Geração em lote e backup mensal em CSV (para quem quiser automatizar ainda mais) |
| **Testes automatizados** | 5 testes validando as regras (5x2, 42h, domingos, cobertura) e o recálculo real das fórmulas |
| **Documentação completa** | LEIA-ME da planilha, guias de uso, guia Power BI, comparativo técnico e este documento |
| **Código no GitHub** | Repositório do cliente — transparência total, sem dependência de fornecedor |

## 7. Retorno estimado (ROI)

| Fonte de retorno | Estimativa |
|---|---|
| Horas de montagem/conferência economizadas | 84–156 h/ano × R$ 25–45/h (valor da hora de supervisor/CPD) ≈ **R$ 2.100–7.000/ano** |
| Assinatura de SaaS evitada | R$ 2.600–6.500/ano |
| Risco trabalhista reduzido (horas extras/DSR incorretas) | Difícil de quantificar; **um único evento evitado já supera os R$ 3.500** |

**Payback estimado: entre 6 meses e 1 ano** — e a ferramenta segue gerando valor por anos,
sem custo adicional, testada até 2030.

## 8. Sustentação da solução no tempo

- **Qualquer mês, qualquer ano:** o motor de datas da planilha aceita qualquer ano; validado em
  2025–2030, incluindo ano bissexto.
- **Mudou o quadro?** Editar a aba Config (admitir, demitir, trocar de setor) regenera toda a escala.
- **Mudou uma regra?** (ex.: cobertura mínima de um setor) — editar uma tabela na aba Config.
- **Cresceu para 40 funcionários?** Basta acrescentar linhas no quadro e copiar as fórmulas — a
  estrutura foi feita para crescer.
- **Histórico ilimitado:** cada mês arquivado fica na planilha (e os CSVs no repositório) para
  auditoria e comparação.

---

*Valores de mercado citados são faixas típicas de referência e podem variar por fornecedor e região.
As estimativas de tempo partem de operação manual com planilha comum e equipe de 36 funcionários.*
