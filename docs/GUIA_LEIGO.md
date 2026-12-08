# 📖 Guia Simples — Como Usar a Planilha de Escala

Este guia é para quem **não entende de Excel além do básico**. Se você sabe digitar em uma célula e apertar Enter, você consegue usar tudo o que está aqui.

A planilha funciona **sozinha**: você só informa o mês e, se precisar, férias e trocas. O resto (horários, folgas, domingos, cores, alertas) é calculado automaticamente.

---

## 1. As 6 abas da planilha

Abra o arquivo `Escala_Supermercado.xlsx`. Na parte de baixo da tela estão as abas:

| Aba | O que faz | Você precisa mexer? |
|---|---|---|
| **Dashboard** | Tela inicial com cartões e resumo do mês | ❌ Só olhar |
| **Config** | Onde você muda o mês, ano e os funcionários | ✅ Sim, é aqui |
| **BaseDados** | A lista completa dia a dia (36 funcionários × 31 dias) | ❌ Nunca mexer |
| **Escala** | O calendário do mês, uma linha por funcionário | ❌ Só olhar / imprimir |
| **Alertas** | Avisa se algum setor ficou sem gente | ❌ Só olhar |
| **Historico** | Cópia arquivada de meses antigos | ❌ Só consulta |

> ⚠️ **Regra de ouro:** você só edita a aba **Config**. As outras abas são calculadas sozinhas.

---

## 2. Trocar o mês (a tarefa mais comum)

1. Clique na aba **Config**.
2. Na célula **B3**, digite o **ano** (ex.: `2025`) e Enter.
3. Na célula **B4**, digite o **número do mês** (1 = janeiro, 2 = fevereiro... 12 = dezembro) e Enter.
4. Pronto. Tudo recalcula sozinho: Dashboard, Escala, Alertas.

É isso. Esse é o uso do dia a dia.

---

## 3. Marcar férias (ou afastamento)

1. Na aba **Config**, encontre o funcionário na lista (a partir da **linha 15**).
2. Na coluna **Férias Início** (coluna E), digite a data do primeiro dia: `10/03/2025`.
3. Na coluna **Férias Fim** (coluna F), digite a data do último dia: `25/03/2025`.
4. Enter. Nesses dias a planilha mostra **Férias** em azul — nem folga nem turno são gerados para ele.

Para afastamento (atestado, licença), use as colunas **Afast. Início / Afast. Fim** (G e H). Fica em cinza.

> Se a pessoa tirar férias parcialmente dentro do mês, as folgas dos outros dias continuam sendo calculadas normalmente.

---

## 4. Adicionar, remover ou trocar funcionário

- **Trocar nome:** clique na célula do nome na aba Config (coluna B) e digite o novo nome. A escala continua funcionando igual.
- **Trocar de setor:** mude a coluna **Setor** (C). As folgas e o revezamento se ajustam sozinhos.
- **Adicionar funcionário:** use uma linha vazia da lista (até a linha 50). Preencha Nome, Setor e Cargo. Se o setor for novo, adicione também na tabela **Cobertura mínima por setor** (colunas J e K).
- **Remover funcionário:** apague o nome da célula. A linha fica vazia e a pessoa sai da escala.

> Depois de qualquer mudança no quadro, o ideal é **reorganizar as folgas** (item 6) para manter tudo equilibrado.

---

## 5. A "Semente" — o que é?

Na aba Config, célula **B5**, existe um número chamado **Semente**.

Pense nele como o "embaralhador" das folgas: com a mesma semente, o mês sempre sai igual. Quando você **aumenta o número** (1 → 2 → 3...), as folgas são **redistribuídas de outra forma**, mas respeitando TODAS as regras (5x2, 42h, 2 domingos de folga, cobertura).

Use quando alguém pedir: *"esse mês quero as folgas em dias diferentes"*.

---

## 6. Reorganizar as folgas

Maneira simples: na aba Config, mude a **Semente** (B5) para o número seguinte e Enter.

Se os **botões** estiverem instalados (item 8), clique em **REORGANIZAR FOLGAS** — ele faz isso e avisa quando terminar.

---

## 7. Entendendo as cores

| Cor | Significado |
|---|---|
| 🟩 Verde | Trabalhando (mostra entrada – saída) |
| 🟥 Vermelho | Folga |
| 🟦 Azul | Férias |
| ⬜ Cinza | Afastamento |
| 🟨 Amarelo | Atenção: cobertura mínima em risco |

> **Sobre o amarelo:** setores com pouca gente (CPD, Motorista, Encarregado — apenas 1 pessoa; Hortifrúti, Prevenção — 2 pessoas) **sempre** vão acender amarelo no dia de folga ou férias do único responsável. Isso é matemática, não erro: com 1 pessoa no setor, qualquer folga deixa o setor sem cobertura. Nesses dias a gerência precisa decidir a troca manualmente.

---

## 8. Instalar os botões (opcional, 5 minutos)

A planilha funciona 100% sem botões. Os botões só facilitam tarefas repetitivas. Para instalar:

1. Abra a planilha no Excel (Windows) e pressione **ALT + F11** (abre uma janela escura).
2. No menu esquerdo, clique com o **botão direito** em *VBAProject (Escala_Supermercado.xlsx)* → **Insert** → **Module**.
3. Abra o arquivo `Modulo_Escala.bas` (que veio junto) no **Bloco de Notas**, copie **todo** o conteúdo e cole na janela branca do Excel.
4. Pressione **ALT + Q** para fechar. Salve o arquivo como **Pasta de Trabalho Habilitada para Macro (.xlsm)**.

> Se aparecer um aviso amarelo "Habilitar Conteúdo" ao abrir, clique nele. Sem isso os botões não funcionam (mas a planilha continua calculando normalmente).

### O que cada botão faz

| Botão | O que faz |
|---|---|
| **GERAR ESCALA** | Confirma/recalcula a escala do mês escolhido |
| **ATUALIZAR AGORA** | Recalcula tudo depois de uma mudança |
| **NOVO MÊS** | Avança o mês automaticamente e arquiva o anterior no Histórico |
| **REORGANIZAR FOLGAS** | Redistribui as folgas respeitando todas as regras |
| **MARCAR AUSÊNCIA** | Registra falta/atestado pontual de um funcionário |
| **EXPORTAR CSV** | Salva a escala do mês em um arquivo separado |

Sem botões, o equivalente manual: trocar mês = item 2; reorganizar = item 6; histórico = copiar a aba Escala e colar no Historico.

---

## 9. Imprimir a escala

1. Clique na aba **Escala**.
2. Pressione **Ctrl + P**.
3. Escolha **Paisagem** e clique Imprimir. A escala do mês inteira sai em uma página.

Para o Dashboard, o mesmo: aba Dashboard → Ctrl + P.

---

## 10. O que a planilha respeita sozinha (você não precisa conferir)

- ✅ Escala **5x2**: 5 dias de trabalho, 2 folgas por semana
- ✅ **42 horas** semanais (8h24 por dia + 1h de intervalo)
- ✅ **2 domingos de folga por mês** para cada funcionário (revezados)
- ✅ Horários alternados: **Abertura** (07:00), **Intermediário** e **Fechamento** — trocam a cada semana para ninguém ficar preso sempre no mesmo turno
- ✅ Folgas espalhadas pela semana — nunca todo o setor folga junto
- ✅ Domingo fecha às **20:00**; segunda a sábado às **21:00**
- ✅ Férias e afastamentos respeitados nas datas que você marcar

Se quiser conferir: a aba **Alertas** mostra qualquer dia em que um setor ficou abaixo do mínimo, e a coluna de horas do Dashboard mostra quem passou de 42h (possível hora extra).

---

## 11. Dúvidas rápidas

**"Troquei o mês e não mudou nada."** → Confira se o Excel está em modo de cálculo automático (Fórmulas → Opções de Cálculo → Automático) e se você apertou Enter após digitar.

**"Escrevi a data e virou número."** → Use o formato `dia/mês/ano`, ex.: `10/03/2025`. Se o Excel estiver em inglês, use `03/10/2025` (mês/dia/ano) — a data aparece formatada na célula.

**"Um funcionário saiu da empresa no meio do mês."** → Marque **Afastamento** do dia da saída até o fim do mês, ou apague o nome.

**"Quero ver quem folga em um dia específico."** → Aba Escala: encontre a coluna do dia; as células vermelhas são as folgas. Ou filtre a aba BaseDados pela data.

**"Deu alerta amarelo, e agora?"** → Veja qual setor e dia na aba Alertas. Opções: pedir troca de folga com alguém de outro setor (marque manualmente no dia) ou aceitar operar com o mínimo. O alerta existe exatamente para dar tempo de decidir com antecedência.

**"Funciona em quantos meses à frente?"** → Para sempre. A lógica foi validada de 2025 a 2030, inclusive anos bissextos. Basta trocar o ano em B3.

---

*Qualquer ajuste mais profundo (novos turnos, novas regras de cobertura), procure quem montou a planilha — as mudanças levam minutos e são feitas na aba Config ou nas tabelas de turnos.*
