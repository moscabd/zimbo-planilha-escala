# 🖐️ Tutorial Fácil — Aprendendo em 10 minutos

**Se você sabe digitar e apertar Enter, você já sabe usar.**
Este tutorial não assume NADA. Vamos do zero, como se fosse a primeira vez abrindo o Excel.

---

## Parte 1 — Abrir a planilha

1. Ache o arquivo **`Escala_Supermercado_Premium.xlsx`** no computador.
2. Dê **2 cliques** nele. Vai abrir o Excel.
3. Se aparecer uma barrinha amarela escrita **"HABILITAR CONTEÚDO"**, clique nela. É só um pedido de permissão.
4. A primeira tela é o **DASHBOARD**: os cartões com números. É a "capa" que resume tudo.

> 💡 Pense na planilha como uma casa:
> o **Dashboard** é a sala (você só olha), a **Config** é a cozinha (onde você prepara tudo),
> e as outras abas são quartos que se arrumam sozinhos.

---

## Parte 2 — A mágica: trocar o mês

**Esta é a única coisa que você VAI usar todo mês. Leva 20 segundos.**

1. Embaixo da tela tem umas "gavetinhas" coloridas. Clique na verde-azulada chamada **Config**.
2. Olhe no canto esquerdo de cima. Você vai ver isto:

   ```
   Ano          |  2025
   Mês (1-12)   |  1
   Semente      |  1
   ```

3. Quer a escala de **março de 2025**? Então:
   - Clique na caixinha do lado de **Ano** → digite `2025` → aperte **Enter**.
   - Clique na caixinha do lado de **Mês** → digite `3` → aperte **Enter**.
     *(1 = janeiro, 2 = fevereiro, 3 = março... 12 = dezembro)*
4. **Pronto. Nada mais.** A planilha sozinha:
   - criou a escala inteira dos 36 funcionários
   - definiu horário de entrada, saída e intervalo de cada um, em cada dia
   - deu 2 folgas por semana para cada pessoa
   - deu 2 domingos de folga no mês para cada pessoa
   - coloriu tudo (verde/vermelho/azul/amarelo)
   - conferiu se algum setor ficou sem gente

> ⚠️ **Se você digitar e "não acontecer nada"**: confira se apertou **Enter** depois de digitar.
> É o erro mais comum do mundo. 😄

---

## Parte 3 — Ver quem trabalha em um dia

**Jeito 1 (visual):**
1. Clique na aba **Escala**.
2. Cada **linha** é um funcionário. Cada **coluna** é um dia do mês.
3. Ache o dia (as datas estão no cabeçalho, ex.: `01/03`).
4. Leia as cores:
   - 🟩 **verde** com horário (`07:00-16:24`) = trabalha, entra às 7h
   - 🟥 **vermelho** = FOLGA
   - 🟦 **azul** = férias
   - ⬜ **cinza** = afastado (atestado/licença)
   - 🟨 **amarelo** = atenção (veja a Parte 6)

**Jeito 2 (lista completa):**
1. Clique na aba **BaseDados**.
2. Lá está TODA a informação em linhas: nome, setor, data, entrada, saída, intervalo, situação.
3. No topo, clique no **funil** (filtros) para, por exemplo, ver só "Folga" do dia 15.

---

## Parte 4 — Marcar férias de alguém

Exemplo: **Maria tira férias de 10/03 a 25/03**.

1. Vá na aba **Config**.
2. Desça até a lista de funcionários (começa na linha 15). Ache **Maria** na coluna **Nome**.
3. Na coluna **Férias Início**, clique na caixinha da linha dela e digite: `10/03/2025` → **Enter**.
4. Na coluna **Férias Fim**, digite: `25/03/2025` → **Enter**.
5. Volte na aba **Escala**: os dias dela estão azuis. ✅

O mesmo vale para atestado: use as colunas **Afast. Início** e **Afast. Fim** (fica cinza).

> A planilha **não deixa buraco**: ela reorganiza as folgas das outras pessoas ao redor
> automaticamente, sem você fazer nada.

---

## Parte 5 — Trocar as folgas de lugar

Alguém pediu: *"esse mês quero folgar em dias diferentes"*?

1. Vá na aba **Config**.
2. Na caixinha **Semente**, aumente o número: de `1` para `2` → **Enter**.
   - Não gostou da distribuição? Coloque `3`. Depois `4`. Cada número embaralha as folgas de um jeito novo.
3. As regras **nunca** mudam: 5x2, 42 horas, 2 domingos de folga. Só a posição das folgas.

---

## Parte 6 — Luz amarela: o que fazer

Amarelo = **naquele dia, aquele setor ficou com menos gente que o mínimo**.

1. Abra a aba **Alertas**. Ela mostra exatamente **qual setor** e **qual dia**.
2. Pense assim:
   - **Setor com muita gente** (Caixa, Açougue, Reposição): quase nunca fica amarelo. Se ficar, dê tempo de conversar e trocar uma folga (Parte 5).
   - **Setor com 1 ou 2 pessoas** (CPD, Motorista, Hortifrúti, Prevenção): **vai acender amarelo sempre que a única pessoa folgar**. Não é defeito — é impossível diferente. Nesse dia a gerência combina com a própria pessoa ou com outro setor.

> A luz amarela não é "erro" — é o **avisinho** que dá tempo de você decidir com calma.

---

## Parte 7 — Imprimir a escala (para colar na parede)

1. Clique na aba **Escala**.
2. Aperte **Ctrl + P** (os dois juntos).
3. Em "Orientação", escolha **Paisagem** (a folha deitada).
4. Clique **Imprimir**. A escala do mês inteiro sai em uma página.

Quer imprimir o resumo? Aba **Dashboard** → Ctrl + P. Mesma coisa.

---

## Parte 8 — Os botões (opcional, para quem gosta de atalho)

A planilha funciona **100% sem botões**. Mas se quiser, existe um "kit de botões":

1. Aperte **ALT + F11** (abre uma janela escura — é o cofre das macros, normal ficar assustador(a) na primeira vez).
2. Do lado esquerdo, clique com o **botão direito** em *VBAProject* → **Insert** → **Module**.
3. Abra o arquivo **`Modulo_Escala.bas`** no **Bloco de Notas**, copie TUDO (Ctrl+A, Ctrl+C) e cole na janela branca (Ctrl+V).
4. Aperte **ALT + Q** para fechar. Salve o arquivo como **`.xlsm`** (o Excel pergunta — aceite).

| Botão | Para que serve |
|---|---|
| ATUALIZAR ESCALA | Reconta tudo na hora |
| NOVO MÊS | Passa para o mês seguinte e guarda o antigo |
| REORGANIZAR FOLGAS | Embaralha as folgas do jeito certo |
| FÉRIAS / AFASTAMENTO | Ajudante para marcar férias |
| COPIAR HISTÓRICO | Guarda o mês na aba Histórico |
| EXPORTAR CSV | Salva uma cópia para o Power BI |

Sem botões? Sem problema: trocar o mês na Config (Parte 2) e a Semente (Parte 5) fazem o mesmo trabalho.

---

## Parte 9 — Perguntas que todo mundo faz

**"Apaguei algo sem querer! E agora?"**
Se salvou por engano, feche SEM salvar e abra de novo. Se já salvou, peça ajuda a quem montou a planilha — ou regenere com o passo da documentação técnica.

**"Posso digitar direto na aba Escala?"**
Não precisa e não deve — ela é toda calculada. Para mudar algo, use a **Config** (Partes 4 e 5). Assim nada quebra.

**"Um funcionário novo chegou."**
Aba Config → ache uma linha vazia da lista → escreva Nome, Setor e Cargo. A escala se ajusta sozinha.

**"Alguém saiu da empresa."**
Aba Config → apague o nome dele. A linha fica vazia e ele sai da escala.

**"O que é aquele número 'Semente' de novo?"**
O "embaralhador" das folgas. Mesmo número = mesma escala. Número maior = folgas em dias diferentes, mesmas regras.

**"Funciona para o ano que vem?"**
Sim. Ano e mês você troca todo mês (Parte 2). Foi testado até 2030, inclusive ano bissexto.

**"O Dashboard mostra 'Trabalhando hoje' com número esquisito?"**
Esse cartão olha a data de HOJE do computador. Ele acerta quando o mês da Config for o mês atual.

---

## Resumo em uma frase

> **Todo mês: abra a planilha → aba Config → digite o ano e o mês → Enter → imprima (Ctrl+P na aba Escala). Férias e trocas pontuais: digite datas na Config. O resto é com a planilha.**
