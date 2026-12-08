#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Gerador automático de escala 5x2 · 42h semanais · 2 domingos de folga/mês.

Uso:
    python3 gerador_escala.py 2025 1            # gera Janeiro/2025
    python3 gerador_escala.py 2025 1 --seed 42  # variação do revezamento de folgas
    python3 gerador_escala.py 2025 1 --override 7,2025-01-15,Férias

Saída (pasta dados/gerado/):
    escala_AAAA-MM.csv      tabela automática (base do Power BI)
    alertas_AAAA-MM.csv     alertas de cobertura por setor/dia
    resumo_AAAA-MM.csv      horas por funcionário/semana e domingos
"""
import argparse
import csv
import os
import random
from datetime import date, timedelta

AQUI = os.path.dirname(os.path.abspath(__file__))
BASE_FUNC = os.path.join(AQUI, "..", "dados", "funcionarios.csv")

DIAS_SEM = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

HORAS_DIA = 8.4  # 8h24 -> 42h em 5 dias

# Turnos: minutos desde 00:00 (8h24 trabalhadas + 1h de intervalo)
TURNOS = [
    ("Abertura",      420, 984,  660, 720),   # 07:00–16:24
    ("Intermediário", 588, 1152, 810, 870),   # 09:48–19:12
    ("Fechamento",    696, 1260, 930, 990),   # 11:36–21:00
]
FIM_DOMINGO = 1200  # domingo fecha 20:00

COBERTURA_MIN = {
    "Padaria": 1, "Hortifrúti": 1, "Linha de Frente": 5, "Açougue": 2,
    "Prevenção de Perdas": 1, "CPD": 1, "Reposição": 3, "Motorista": 1,
}


def fmt(minutos):
    return f"{minutos // 60:02d}:{minutos % 60:02d}"


def carregar_funcionarios():
    funcionarios = []
    with open(BASE_FUNC, encoding="utf-8-sig") as arq:
        for linha in csv.DictReader(arq, delimiter=";"):
            funcionarios.append({
                "id": int(linha["id"]),
                "nome": linha["nome"],
                "setor": linha["setor"],
                "cargo": linha["cargo"],
            })
    return funcionarios


def semanas_do_mes(ano, mes):
    primeiro = date(ano, mes, 1)
    ultimo = date(ano, mes + 1, 1) - timedelta(days=1) if mes < 12 else date(ano, 12, 31)
    ini = primeiro - timedelta(days=primeiro.weekday())
    semanas = []
    while ini <= ultimo:
        semanas.append([ini + timedelta(days=i) for i in range(7)])
        ini = ini + timedelta(days=7)
    return semanas


def gerar(ano, mes, seed=1, overrides=None):
    rnd = random.Random(seed)
    funcionarios = carregar_funcionarios()
    overrides = overrides or {}
    dias = [date(ano, mes, d) for d in range(1, (date(ano + (mes == 12), mes % 12 + 1, 1) - timedelta(days=1)).day + 1)]
    sundays = [d for d in dias if d.weekday() == 6]
    S = len(sundays)

    n_setores = {}
    for f in funcionarios:
        n_setores[f["setor"]] = n_setores.get(f["setor"], 0) + 1

    def max_off(setor):
        n = n_setores[setor]
        return max(2, n // 2) if n >= 4 else 1

    # 1) dois domingos de folga por funcionário (revezamento circular)
    domingos_folga = {}
    for k, f in enumerate(funcionarios):
        domingos_folga[f["id"]] = {sundays[k % S], sundays[(k + 2) % S]}

    semanas = semanas_do_mes(ano, mes)
    off_setor_dia = {}
    off_sem_setor = {}
    folga_por_func = {f["id"]: set() for f in funcionarios}

    def count_off(setor, dia):
        off_setor_dia[(setor, dia)] = off_setor_dia.get((setor, dia), 0) + 1
        off_sem_setor[(setor, dia.weekday())] = off_sem_setor.get((setor, dia.weekday()), 0) + 1

    # 2) folgas semanais equilibradas por setor, com espaçamento
    for k, f in enumerate(funcionarios):
        prev_folga = None
        for wi, semana in enumerate(semanas):
            tem_dom = any(d in domingos_folga[f["id"]] for d in semana)
            uteis = [d for d in semana if d.weekday() != 6]
            candidatos = (
                [[uteis[i], uteis[j]] for i in range(len(uteis)) for j in range(i + 1, len(uteis))
                 if (uteis[j] - uteis[i]).days >= 3]
                if not tem_dom else [[d] for d in uteis]
            )
            melhor, melhor_score = None, float("inf")
            for limite in (7, 9, 10**6):
                for cand in candidatos:
                    if prev_folga and (cand[0] - prev_folga).days > limite:
                        continue
                    ok, score = True, 0.0
                    for d in cand:
                        cnt = off_setor_dia.get((f["setor"], d), 0) if d in dias else 0
                        sem = off_sem_setor.get((f["setor"], d.weekday()), 0)
                        if d in dias and cnt >= max_off(f["setor"]):
                            ok = False
                        score += cnt * 10 + sem * 3 + rnd.random() * 2
                    if ok and score < melhor_score:
                        melhor_score, melhor = score, list(cand)
                if melhor:
                    break
            if not melhor:
                livres = [d for d in uteis
                          if d not in dias or off_setor_dia.get((f["setor"], d), 0) < max_off(f["setor"])]
                melhor = [livres[0]] if livres else [uteis[0]]

            escolhas = list(melhor) + [d for d in semana if d in domingos_folga[f["id"]]]
            for d in escolhas:
                if d in dias:
                    folga_por_func[f["id"]].add(d)
                    count_off(f["setor"], d)
                if prev_folga is None or d > prev_folga:
                    prev_folga = d

    # 3) montagem da tabela automática com turnos alternados por semana
    registros = []
    for f in funcionarios:
        for wi, semana in enumerate(semanas):
            tnome, tini, tfim, tii, tif = TURNOS[(f["id"] + wi + seed) % 3]
            for d in semana:
                if d not in dias:
                    continue
                situacao = "Folga" if d in folga_por_func[f["id"]] else "Trabalhando"
                ov = overrides.get((f["id"], d.isoformat()))
                if ov:
                    situacao = ov
                domingo = d.weekday() == 6
                ini = fim = iin = ifim = None
                if situacao == "Trabalhando":
                    ini, fim = tini, (FIM_DOMINGO if domingo and tfim > FIM_DOMINGO else tfim)
                    iin, ifim = tii, tif
                registros.append({
                    "Nome do funcionário": f["nome"],
                    "Setor": f["setor"],
                    "Cargo": f["cargo"],
                    "Data": d.isoformat(),
                    "Dia da semana": DIAS_SEM[d.weekday()],
                    "Horário de entrada": fmt(ini) if ini is not None else "-",
                    "Horário de saída": fmt(fim) if fim is not None else "-",
                    "Intervalo": f"{fmt(iin)}–{fmt(ifim)}" if iin is not None else "-",
                    "Total de horas trabalhadas": round(HORAS_DIA, 2) if situacao == "Trabalhando" else 0,
                    "Situação": situacao,
                    "Domingo trabalhado": "Sim" if domingo and situacao == "Trabalhando" else "",
                    "Domingo de folga": "Sim" if domingo and situacao == "Folga" else "",
                })
    return registros, funcionarios, dias


def calcular_alertas(registros, dias):
    presentes = {}
    setores_dias = set()
    for r in registros:
        setores_dias.add((r["Setor"], r["Data"]))
        if r["Situação"] == "Trabalhando":
            presentes[(r["Setor"], r["Data"])] = presentes.get((r["Setor"], r["Data"]), 0) + 1
    alertas = []
    for setor, dia_iso in sorted(setores_dias, key=lambda x: x[1]):
        minimo = COBERTURA_MIN.get(setor, 1)
        atuais = presentes.get((setor, dia_iso), 0)
        if atuais < minimo:
            dia = date.fromisoformat(dia_iso)
            alertas.append({
                "Data": dia_iso, "Dia da semana": DIAS_SEM[dia.weekday()],
                "Setor": setor, "Presentes": atuais, "Mínimo": minimo,
                "Sugestão": "REORGANIZAR FOLGAS ou remanejar funcionário de setor com folga",
            })
    return alertas


def resumo(registros):
    semanas = {}
    domingos = {}
    for r in registros:
        d = date.fromisoformat(r["Data"])
        ini_sem = d - timedelta(days=d.weekday())
        chave = (ini_sem.isoformat(), r["Nome do funcionário"])
        semanas.setdefault(chave, {"Setor": r["Setor"], "Horas": 0.0})
        semanas[chave]["Horas"] += r["Total de horas trabalhadas"]
        if r["Domingo trabalhado"]:
            domingos.setdefault(r["Nome do funcionário"], {"Setor": r["Setor"], "Trab": 0, "Folga": 0})
            domingos[r["Nome do funcionário"]]["Trab"] += 1
        if r["Domingo de folga"]:
            domingos.setdefault(r["Nome do funcionário"], {"Setor": r["Setor"], "Trab": 0, "Folga": 0})
            domingos[r["Nome do funcionário"]]["Folga"] += 1
    linhas = []
    for (semana, nome), v in sorted(semanas.items()):
        extras = max(0.0, v["Horas"] - 42)
        linhas.append({
            "Semana (início)": semana, "Nome do funcionário": nome, "Setor": v["Setor"],
            "Horas previstas": 42, "Horas trabalhadas": round(v["Horas"], 2),
            "Possíveis horas extras": round(extras, 2),
        })
    for nome, v in sorted(domingos.items()):
        linhas.append({
            "Semana (início)": "MÊS", "Nome do funcionário": nome, "Setor": v["Setor"],
            "Horas previstas": f"Domingos folga: {v['Folga']}",
            "Horas trabalhadas": f"Domingos trab.: {v['Trab']}",
            "Possíveis horas extras": "OK" if v["Folga"] >= 2 else "⚠ Completar",
        })
    return linhas


def salvar_csv(caminho, linhas):
    if not linhas:
        return
    with open(caminho, "w", newline="", encoding="utf-8-sig") as arq:
        escritor = csv.DictWriter(arq, fieldnames=list(linhas[0].keys()), delimiter=";")
        escritor.writeheader()
        escritor.writerows(linhas)


def main():
    parser = argparse.ArgumentParser(description="Gerador automático de escala 5x2 · 42h")
    parser.add_argument("ano", type=int)
    parser.add_argument("mes", type=int, choices=range(1, 13))
    parser.add_argument("--seed", type=int, default=1, help="variação do revezamento (REORGANIZAR FOLGAS)")
    parser.add_argument("--override", action="append", default=[],
                        help="id,data,situacao (ex.: 7,2025-01-15,Férias)")
    parser.add_argument("--saida", default=os.path.join(AQUI, "..", "dados", "gerado"))
    args = parser.parse_args()

    overrides = {}
    for o in args.override:
        fid, data, sit = o.split(",", 2)
        overrides[(int(fid), data.strip())] = sit.strip()

    registros, funcionarios, dias = gerar(args.ano, args.mes, args.seed, overrides)
    alertas = calcular_alertas(registros, dias)
    resumo_linhas = resumo(registros)

    os.makedirs(args.saida, exist_ok=True)
    chave = f"{args.ano}-{args.mes:02d}"
    salvar_csv(os.path.join(args.saida, f"escala_{chave}.csv"), registros)
    salvar_csv(os.path.join(args.saida, f"alertas_{chave}.csv"), alertas)
    salvar_csv(os.path.join(args.saida, f"resumo_{chave}.csv"), resumo_linhas)

    print(f"Escala {MESES[args.mes - 1]}/{args.ano} gerada: {len(registros)} registros.")
    print(f"  {len(alertas)} alertas de cobertura | {len(resumo_linhas)} linhas de resumo.")
    print(f"  Arquivos em: {os.path.abspath(args.saida)}")


if __name__ == "__main__":
    main()
