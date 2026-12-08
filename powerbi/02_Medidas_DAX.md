# Medidas DAX — Dashboard de Escala

Cada bloco abaixo é uma **Nova Medida** na tabela indicada.
Cores/semântica: Verde = trabalhando · Vermelho = folga · Azul = férias · Amarelo = atenção.

---

## Tabela `Escala`

```dax
Total de Funcionários = DISTINCTCOUNT('Escala'[Nome do funcionário])
```

```dax
Trabalhando Hoje =
VAR Hoje = TODAY()
RETURN CALCULATE(DISTINCTCOUNT('Escala'[Nome do funcionário]),
    'Escala'[Data] = Hoje, 'Escala'[Situação] = "Trabalhando")
```

```dax
De Folga Hoje =
VAR Hoje = TODAY()
RETURN CALCULATE(DISTINCTCOUNT('Escala'[Nome do funcionário]),
    'Escala'[Data] = Hoje, 'Escala'[Situação] = "Folga")
```

```dax
Funcionários de Férias =
CALCULATE(DISTINCTCOUNT('Escala'[Nome do funcionário]), 'Escala'[Situação] = "Férias")
```

```dax
Afastados =
CALCULATE(DISTINCTCOUNT('Escala'[Nome do funcionário]), 'Escala'[Situação] = "Afastamento")
```

```dax
Folgas no Período =
CALCULATE(COUNTROWS('Escala'), 'Escala'[Situação] = "Folga")
```

```dax
Domingos Trabalhados =
CALCULATE(COUNTROWS('Escala'), 'Escala'[Domingo trabalhado] = "Sim")
```

```dax
Domingos de Folga =
CALCULATE(COUNTROWS('Escala'), 'Escala'[Domingo de folga] = "Sim")
```

```dax
Domingos de Folga por Funcionário =
VAR Qtde = CALCULATE(COUNTROWS('Escala'), 'Escala'[Domingo de folga] = "Sim")
RETURN IF(Qtde >= 2, "✔ OK", "⚠ Completar")
```

```dax
Horas Trabalhadas = SUM('Escala'[Total de horas trabalhadas])
```

```dax
Horas Previstas = [Total de Funcionários] * 42
```

```dax
Possíveis Horas Extras =
VAR ExtrasSemanais =
    SUMX(
        VALUES('Calendario'[AnoMês]),
        VAR HorasSemana = [Horas Trabalhadas]
        RETURN MAX(0, HorasSemana - 42)
    )
RETURN ExtrasSemanais
```
> Para precisão semanal, use a tabela `ResumoHoras`:
> `Extras = SUMX(FILTER(ResumoHoras, [Possíveis horas extras] > 0), [Possíveis horas extras])`

```dax
Cobertura Setor % =
VAR Presentes = CALCULATE(DISTINCTCOUNT('Escala'[Nome do funcionário]), 'Escala'[Situação] = "Trabalhando")
VAR Minimo = SELECTEDVALUE(CoberturaMin[Minimo], 1)
RETURN DIVIDE(Presentes, Presentes + (Minimo - Presentes) * (Presentes < Minimo), 1)
```
> Alternativa mais simples usando os alertas:

```dax
Dias com Falta de Cobertura = COUNTROWS('Alertas')
```

```dax
Cobertura Setor % (via Alertas) =
VAR DiasSetor = CALCULATE(DISTINCTCOUNT('Escala'[Data]))
VAR DiasOk = DiasSetor - [Dias com Falta de Cobertura]
RETURN DIVIDE(DiasOk, DiasSetor)
```

```dax
Cor Situação (formatação) =
SELECTEDVALUE('Escala'[Situação])
```

## Tabela auxiliar `CoberturaMin` (digitar manualmente: Inserir Dados)

| Setor                | Minimo |
|----------------------|--------|
| Padaria              | 1      |
| Hortifrúti           | 1      |
| Linha de Frente      | 5      |
| Açougue              | 2      |
| Prevenção de Perdas  | 1      |
| CPD                  | 1      |
| Reposição            | 3      |
| Motorista            | 1      |

## Formatação condicional (usar em matrizes/tabelas)

- **Situação**: Trabalhando → verde `#2E7D32` · Folga → vermelho `#C62828` ·
  Férias → azul `#1565C0` · Afastamento → cinza `#5F6368`.
- **Cobertura %**: ≥ 90% verde · 70–89% amarelo `#F9A825` · < 70% vermelho.
- **Horas extras**: > 0 → amarelo (atenção).

```dax
Cor Cobertura =
VAR P = [Cobertura Setor % (via Alertas)]
RETURN IF(ISBLANK(P), BLANK(), IF(P >= 0.9, "#2E7D32", IF(P >= 0.7, "#F9A825", "#C62828")))
```
