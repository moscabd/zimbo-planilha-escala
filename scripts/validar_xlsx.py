#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TESTE 4 — Validação da planilha Excel:
  A) estrutura (abas, fórmulas, nomes definidos, formatação condicional, gráficos)
  B) recálculo real das fórmulas com o motor 'formulas' (independente do Excel),
     usando uma réplica reduzida (4 funcionários × 31 dias) com as MESMAS fórmulas,
     comparada célula a célula com a simulação de referência.
Uso: python scripts/validar_xlsx.py [caminho_do_xlsx]
"""
import os
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

AQUI = os.path.dirname(os.path.abspath(__file__))
XLSX = sys.argv[1] if len(sys.argv) > 1 else os.path.join(AQUI, "..", "excel", "Escala_Supermercado.xlsx")
NFUNC_MINI = 4
NDIAS = 31

falhas = 0


def check(cond, msg):
    global falhas
    if not cond:
        falhas += 1
        print("FALHOU:", msg)


def validar_estrutura():
    wb = openpyxl.load_workbook(XLSX)
    check(sorted(wb.sheetnames) == sorted(["Dashboard", "Config", "BaseDados", "Escala", "Alertas", "Historico"]),
          f"abas: {wb.sheetnames}")
    bd = wb["BaseDados"]
    formulas = sum(1 for row in bd.iter_rows(min_row=2, max_row=1117)
                   for c in row if isinstance(c.value, str) and c.value.startswith("="))
    check(formulas >= 1116 * 20, f"fórmulas na BaseDados: {formulas}")
    check(len(wb.defined_names) == 12, f"nomes definidos: {len(wb.defined_names)}")
    esc = wb["Escala"]
    check(len(list(esc.conditional_formatting)) >= 1, "formatação condicional da Escala ausente")
    check(len(wb["Dashboard"]._charts) >= 3, "gráficos do Dashboard")
    print(f"OK estrutura: 6 abas, {formulas} fórmulas na BaseDados, {len(wb.defined_names)} nomes definidos, "
          f"formatação condicional e {len(wb['Dashboard']._charts)} gráficos presentes")


def construir_replica():
    """Réplica com as MESMAS fórmulas do workbook original, só 4 funcionários."""
    origem = openpyxl.load_workbook(XLSX)
    mini = openpyxl.Workbook()
    mini.remove(mini.active)

    cfg_o = origem["Config"]
    cfg = mini.create_sheet("Config")
    for ref in ("B3", "B4", "B5", "B7", "B8", "B9", "B10", "B11"):
        cfg[ref] = cfg_o[ref].value
    for j, h in enumerate(["Id", "Nome", "Setor", "Cargo", "Férias Início", "Férias Fim",
                           "Afast. Início", "Afast. Fim"]):
        cfg[f"{chr(65 + j)}14"] = h
    for i in range(NFUNC_MINI):
        for j in range(4):
            cfg[f"{chr(65 + j)}{15 + i}"] = cfg_o[f"{chr(65 + j)}{15 + i}"].value

    nomes = {"cfgAno": "Config!$B$3", "cfgMes": "Config!$B$4", "cfgSemente": "Config!$B$5",
             "FuncNome": f"Config!$B$15:$B${14 + NFUNC_MINI}", "FuncSetor": f"Config!$C$15:$C${14 + NFUNC_MINI}",
             "FuncCargo": f"Config!$D$15:$D${14 + NFUNC_MINI}", "FeriIni": "Config!$E$15:$E$50",
             "FeriFim": "Config!$F$15:$F$50", "AfasIni": "Config!$G$15:$G$50",
             "AfasFim": "Config!$H$15:$H$50", "CobSetor": "Config!$J$15:$J$22",
             "CobMin": "Config!$K$15:$K$22"}
    for nome, ref in nomes.items():
        mini.defined_names[nome] = DefinedName(nome, attr_text=ref)

    bd_o = origem["BaseDados"]
    bd = mini.create_sheet("BaseDados")
    linhas = NFUNC_MINI * NDIAS
    for r in range(2, 2 + linhas):
        for col in ("N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA",
                    "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"):
            valor = bd_o[f"{col}{r}"].value
            bd[f"{col}{r}"] = valor
    return mini


def calcular_com_motor(mini):
    import formulas
    caminho = "/tmp/mini_escala.xlsx"
    mini.save(caminho)
    xl = formulas.ExcelModel().loads(caminho).finish()
    solucao = xl.calculate()
    celulas = {}

    def valor(celula):
        if celula in celulas:
            return celulas[celula]
        alvo = ("BASEDADOS'!" + celula.split("!")[-1]).upper()
        for k, v in solucao.items():
            if k.upper().endswith(alvo):
                try:
                    val = v.value[0, 0]
                except Exception:
                    val = v.value
                celulas[celula] = val
                return val
        return None

    def fmt_min(m):
        return f"{int(m) // 60:02d}:{int(m) % 60:02d}"

    ano, mes, semente = 2025, 1, 1
    primeiro = date(ano, mes, 1)
    num_dias = 31
    primeira_seg = primeiro - timedelta(days=primeiro.weekday())
    fsd = primeiro + timedelta(days=(7 - primeiro.isoweekday()) % 7)
    qtd_dom = 1 + (num_dias - 1 - (fsd - primeiro).days) // 7

    erros = 0
    verificadas = 0
    for k in range(NFUNC_MINI):
        for d in range(1, num_dias + 1):
            r = 2 + k * NDIAS + (d - 1)
            dt = primeiro + timedelta(days=d - 1)
            dow = dt.isoweekday()
            sem = (dt - primeira_seg).days // 7
            turno = (k + sem + semente - 1) % 3
            dom_off = dow == 7 and (dt - fsd).days // 7 % qtd_dom in (k % qtd_dom, (k + 2) % qtd_dom)
            dom_sem = primeira_seg + timedelta(days=7 * sem + 6)
            sem_tem_dom = primeiro <= dom_sem <= date(ano, mes, num_dias) and \
                (dom_sem - fsd).days // 7 % qtd_dom in (k % qtd_dom, (k + 2) % qtd_dom)
            folga_idx = (k + sem + semente - 1) % 6
            if dom_off:
                folga = True
            elif sem_tem_dom:
                folga = (dow - 1) == folga_idx
            else:
                folga = (dow - 1) in (folga_idx, (folga_idx + 3) % 6)
            situacao_ref = "Folga" if folga else "Trabalhando"

            sit = valor(f"BASEDADOS!Y{r}")
            ok = str(sit) == situacao_ref
            if situacao_ref == "Trabalhando":
                ini_ref = [420, 588, 696][turno]
                fim_ref = [984, 1152, 1200 if dow == 7 else 1260][turno]
                ent = valor(f"BASEDADOS!F{r}")
                sai = valor(f"BASEDADOS!G{r}")
                horas = valor(f"BASEDADOS!I{r}")
                ok = ok and str(ent) == fmt_min(ini_ref) and str(sai) == fmt_min(fim_ref) \
                    and abs(float(horas) - 8.4) < 1e-9
            verificadas += 1
            if not ok:
                erros += 1
                if erros <= 8:
                    print(f"  DIF k={k} d={d}: motor sit={sit!r} ent={valor(f'BASEDADOS!F{r}')!r} "
                          f"sai={valor(f'BASEDADOS!G{r}')!r} | ref={situacao_ref}")
    print(f"OK motor de fórmulas: {verificadas - erros}/{verificadas} células idênticas à referência")
    check(erros == 0, f"{erros} divergências entre motor de fórmulas e referência")

    dom_folga = {}
    semanas = {}
    for k in range(NFUNC_MINI):
        for d in range(1, num_dias + 1):
            r = 2 + k * NDIAS + (d - 1)
            sit = str(valor(f"BASEDADOS!Y{r}"))
            dt = primeiro + timedelta(days=d - 1)
            ini_sem = dt - timedelta(days=dt.weekday())
            s = semanas.setdefault((ini_sem, k), {"folga": 0, "trab": 0, "dias": 0})
            s["dias"] += 1
            if sit == "Folga":
                s["folga"] += 1
                if dt.weekday() == 6:
                    dom_folga[k] = dom_folga.get(k, 0) + 1
            if sit == "Trabalhando":
                s["trab"] += 1
    for k, q in dom_folga.items():
        check(q == 2, f"motor: func {k} com {q} domingos de folga (esperado 2)")
    for (s, k), v in semanas.items():
        if v["dias"] == 7:
            check(v["folga"] == 2, f"motor: sem {s} func {k} com {v['folga']} folgas")
            check(abs(v["trab"] * 8.4 - 42) < 0.01, f"motor: sem {s} func {k} com {v['trab']*8.4}h")
    print(f"OK regras no motor: 2 domingos de folga por funcionário e 42h em todas as "
          f"{sum(1 for v in semanas.values() if v['dias'] == 7)} semanas completas")


if __name__ == "__main__":
    validar_estrutura()
    try:
        import formulas  # noqa: F401
        calcular_com_motor(construir_replica())
    except ImportError:
        print("PULADO: motor 'formulas' não instalado (pip install formulas)")
    print("✅ VALIDAÇÃO DA PLANILHA CONCLUÍDA" if falhas == 0 else f"❌ {falhas} falhas")
    sys.exit(0 if falhas == 0 else 1)
