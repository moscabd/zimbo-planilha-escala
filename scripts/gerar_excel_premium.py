#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Gera a pasta de trabalho Excel PREMIUM (excel/Escala_Supermercado_Premium.xlsx) com:
  - Config: parâmetros (Ano, Mês, Semente), quadro de 36 funcionários, cobertura e turnos
  - Escala: matriz mensal automática (fórmulas) com cores por situação
  - BaseDados: tabela automática (1.116 linhas) pronta para o Power BI
  - Alertas: cobertura por setor/dia com destaque
  - Dashboard: cartões, tabelas e gráficos
Também valida, em Python, a lógica exata implementada nas fórmulas.
"""
import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

AQUI = os.path.dirname(os.path.abspath(__file__))
SAIDA = os.path.join(AQUI, "..", "excel", "Escala_Supermercado_Premium.xlsx")

VERDE = "047857"; VERDE_BG = "ECFDF5"; VERMELHO = "DC2626"; VERMELHO_BG = "FEF2F2"
AZUL = "2563EB"; AZUL_BG = "EFF6FF"; AMARELO = "D97706"; AMARELO_BG = "FFFBEB"
CINZA = "6B7280"; CINZA_BG = "F3F4F6"; ESCURO = "0F172A"; CLARO = "F8FAFC"
TINTA = "0F172A"; BORDA = "E5E7EB"; ACENTO = "10B981"

FUNC = [
    ("Janaina Carla de Oliveira", "Padaria", "Padeiro"),
    ("Sheyla Evangelista", "Padaria", "Padeiro"),
    ("Adnann", "Padaria", "Padeiro"),
    ("Helder Santos", "Hortifrúti", "Repositor Hortifrúti"),
    ("Antonio Evangelista", "Hortifrúti", "Repositor Hortifrúti"),
    ("Michele Alves Santos", "Linha de Frente", "Operador de Caixa"),
    ("Matheus Vital", "Linha de Frente", "Operador de Caixa"),
    ("Gabriel dos Santos", "Linha de Frente", "Operador de Caixa"),
    ("Mikaellen Gomes Fe", "Linha de Frente", "Operador de Caixa"),
    ("Danielle", "Linha de Frente", "Operador de Caixa"),
    ("Débora", "Linha de Frente", "Operador de Caixa"),
    ("Yngredy", "Linha de Frente", "Operador de Caixa"),
    ("Veronica", "Linha de Frente", "Operador de Caixa"),
    ("Ana Luiza", "Linha de Frente", "Operador de Caixa"),
    ("Mary France de Oliv", "Linha de Frente", "Fiscal de Caixa"),
    ("Paula Cristine Nunes", "Linha de Frente", "Fiscal de Caixa"),
    ("Thiago Souza", "Linha de Frente", "Fiscal de Caixa"),
    ("Jairo Veloso da Silva", "Açougue", "Açougueiro"),
    ("José Antonio Gonçalves", "Açougue", "Açougueiro"),
    ("Weliton Cordeiro L", "Açougue", "Açougueiro"),
    ("Arlinda", "Açougue", "Açougueiro"),
    ("Pascoal", "Açougue", "Açougueiro"),
    ("Weverton", "Açougue", "Açougueiro"),
    ("Denis Henrique", "Açougue", "Açougueiro"),
    ("Jaine Claudio Silva", "Açougue", "Açougueiro"),
    ("Warley", "Prevenção de Perdas", "Prevencionista"),
    ("Roberto Kelven", "Prevenção de Perdas", "Prevencionista"),
    ("Hellen Cristina", "CPD", "Operador de CPD"),
    ("José Marcos Jedean", "Reposição", "Repositor"),
    ("Emanuelle Nayane", "Reposição", "Repositor"),
    ("Francisco Hildo Silva", "Reposição", "Repositor"),
    ("Marcio Fernandes", "Reposição", "Repositor"),
    ("Leandro", "Reposição", "Repositor"),
    ("Sebastião Adaquis", "Reposição", "Repositor"),
    ("Jeferson Sousa", "Reposição", "Encarregado de Reposição"),
    ("Rui Francisco Machado", "Motorista", "Motorista"),
]
COBERTURA = [("Padaria", 1), ("Hortifrúti", 1), ("Linha de Frente", 5), ("Açougue", 2),
             ("Prevenção de Perdas", 1), ("CPD", 1), ("Reposição", 3), ("Motorista", 1)]
TURNOS = [("Abertura", "07:00", "16:24", "16:24", "11:00-12:00"),
          ("Intermediário", "09:48", "19:12", "19:12", "13:30-14:30"),
          ("Fechamento", "11:36", "21:00", "20:00", "15:30-16:30")]
DIAS_SEM = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
NDIAS = 31
NFUNC = 36
LINHAS = NFUNC * NDIAS


# ----------------------------------------------------------------------
# 1) SIMULAÇÃO EM PYTHON DA LÓGICA EXATA DAS FÓRMULAS (para teste)
# ----------------------------------------------------------------------
import calendar
from datetime import date, timedelta


def dia_semana_num(d):
    return d.weekday() + 1  # 1=Segunda ... 7=Domingo


def simular(ano, mes, semente=1):
    primeiro = date(ano, mes, 1)
    num_dias = calendar.monthrange(ano, mes)[1]
    primeira_seg = primeiro - timedelta(days=primeiro.weekday())
    fsd = primeiro + timedelta(days=(7 - dia_semana_num(primeiro)) % 7)
    qtd_dom = 1 + (num_dias - 1 - (fsd - primeiro).days) // 7
    linhas = []
    for k in range(NFUNC):
        ferias = []  # sem férias na base
        for d in range(1, num_dias + 1):
            dt = date(ano, mes, d)
            dow = dia_semana_num(dt)
            sem = (dt - primeira_seg).days // 7
            turno_idx = (k + sem + semente - 1) % 3
            dom_off = dow == 7 and (dt - fsd).days // 7 % qtd_dom in ((k) % qtd_dom, (k + 2) % qtd_dom)
            dom_sem = primeira_seg + timedelta(days=7 * sem + 6)
            sem_tem_dom = (primeiro <= dom_sem <= date(ano, mes, num_dias)
                           and (dom_sem - fsd).days // 7 % qtd_dom in ((k) % qtd_dom, (k + 2) % qtd_dom))
            folga_idx = (k + sem + semente - 1) % 6
            if dom_off:
                folga = True
            elif sem_tem_dom:
                folga = (dow - 1) == folga_idx
            else:
                folga = (dow - 1) in (folga_idx, (folga_idx + 3) % 6)
            situacao = "Folga" if folga else "Trabalhando"
            ini = [420, 588, 696][turno_idx] if situacao == "Trabalhando" else None
            fim = [984, 1152, 1200 if dow == 7 else 1260][turno_idx] if situacao == "Trabalhando" else None
            linhas.append({
                "k": k, "d": d, "data": dt, "dia_sem": DIAS_SEM[dow - 1],
                "turno": turno_idx, "situacao": situacao, "ini": ini, "fim": fim,
                "dom": dow == 7,
            })
    return linhas, num_dias


def validar():
    falhas = 0

    def check(cond, msg):
        nonlocal falhas
        if not cond:
            falhas += 1
            print("FALHOU:", msg)

    for (ano, mes) in [(2025, 1), (2025, 2), (2025, 7), (2025, 11), (2026, 3)]:
        linhas, num_dias = simular(ano, mes)
        check(len(linhas) == NFUNC * num_dias, f"{ano}-{mes}: total")
        dom_folga = {}
        semanas = {}
        for r in linhas:
            if r["dom"] and r["situacao"] == "Folga":
                nome = FUNC[r["k"]][0]
                dom_folga[nome] = dom_folga.get(nome, 0) + 1
            ini_sem = r["data"] - timedelta(days=r["data"].weekday())
            s = semanas.setdefault((ini_sem, r["k"]), {"folga": 0, "trab": 0, "dias": 0})
            s["dias"] += 1
            s["folga"] += r["situacao"] == "Folga"
            s["trab"] += r["situacao"] == "Trabalhando"
        for nome, q in dom_folga.items():
            check(q == 2, f"{ano}-{mes}: {nome} {q} domingos de folga (esperado 2)")
        for (s, k), v in semanas.items():
            if v["dias"] == 7:
                check(v["folga"] == 2, f"{ano}-{mes}: sem {s} func {k} {v['folga']} folgas")
                check(abs(v["trab"] * 8.4 - 42) < 0.01, f"{ano}-{mes}: sem {s} func {k} horas")
        # cobertura por setor (setores com >= 3 pessoas)
        pres = {}
        for r in linhas:
            if r["situacao"] == "Trabalhando":
                pres[(r["data"], FUNC[r["k"]][1])] = pres.get((r["data"], FUNC[r["k"]][1]), 0) + 1
        n_setor = {}
        for _, setor, _ in FUNC:
            n_setor[setor] = n_setor.get(setor, 0) + 1
        minimos = dict(COBERTURA)
        for (dt, setor), p in pres.items():
            if n_setor[setor] >= 3:
                check(p >= minimos[setor], f"{ano}-{mes}: {setor} {dt} {p} presentes < mínimo")
        print(f"OK {ano}-{mes}: {len(linhas)} registros simulados")
    print("✅ LÓGICA DAS FÓRMULAS VALIDADA" if falhas == 0 else f"❌ {falhas} falhas")
    return falhas == 0


# ----------------------------------------------------------------------
# 2) CONSTRUÇÃO DA PASTA DE TRABALHO
# ----------------------------------------------------------------------
def preencher_folha(ws, celula, valor, negrito=False, cor=None, fundo=None, tamanho=None,
                    formato=None, alinhamento=None, borda=False):
    c = ws[celula]
    c.value = valor
    if negrito or cor or tamanho:
        c.font = Font(bold=negrito, color=cor, size=tamanho or 11)
    if fundo:
        c.fill = PatternFill("solid", fgColor=fundo)
    if formato:
        c.number_format = formato
    if alinhamento:
        c.alignment = Alignment(horizontal=alinhamento)
    if borda:
        fina = Side(style="thin", color=BORDA)
        c.border = Border(left=fina, right=fina, top=fina, bottom=fina)
    return c


def construir():
    wb = Workbook()
    cabecalho_fill = PatternFill("solid", fgColor=ESCURO)
    cabecalho_font = Font(bold=True, color="FFFFFF", size=10)
    fina = Side(style="thin", color=BORDA)

    # ============ CONFIG ============
    cfg = wb.active
    cfg.title = "Config"
    preencher_folha(cfg, "A1", "⚙️ CONFIGURAÇÃO DA ESCALA — Supermercado", negrito=True, tamanho=14, cor=VERDE)
    preencher_folha(cfg, "A3", "Ano"); cfg["B3"] = 2025
    preencher_folha(cfg, "A4", "Mês (1-12)"); cfg["B4"] = 1
    preencher_folha(cfg, "A5", "Semente (REORGANIZAR FOLGAS: aumente para redistribuir)"); cfg["B5"] = 1
    derivados = [
        ("A7", "Primeiro dia do mês", "B7", "=DATE(cfgAno,cfgMes,1)", "dd/mm/yyyy"),
        ("A8", "Quantidade de dias", "B8", "=DAY(EOMONTH(B7,0))", "0"),
        ("A9", "Primeira segunda-feira (semana ISO)", "B9", "=B7-WEEKDAY(B7,2)+1", "dd/mm/yyyy"),
        ("A10", "Primeiro domingo do mês", "B10", "=B7+MOD(7-WEEKDAY(B7,2),7)", "dd/mm/yyyy"),
        ("A11", "Quantidade de domingos", "B11", "=1+INT((B8-1-(B10-B7))/7)", "0"),
    ]
    for rot_c, rot, val_c, formula, fmt in derivados:
        preencher_folha(cfg, rot_c, rot)
        preencher_folha(cfg, val_c, formula, negrito=True, formato=fmt)
    preencher_folha(cfg, "A13", "Quadro de funcionários (edite nomes, setores e marque férias/afastamentos)",
                    negrito=True)
    headers = ["Id", "Nome", "Setor", "Cargo", "Férias Início", "Férias Fim",
               "Afast. Início", "Afast. Fim"]
    for j, h in enumerate(headers):
        c = preencher_folha(cfg, f"{get_column_letter(1 + j)}14", h, negrito=True)
        c.fill = cabecalho_fill; c.font = cabecalho_font
    for i, (nome, setor, cargo) in enumerate(FUNC):
        r = 15 + i
        cfg[f"A{r}"] = i + 1
        cfg[f"B{r}"] = nome; cfg[f"C{r}"] = setor; cfg[f"D{r}"] = cargo
    preencher_folha(cfg, "J13", "Cobertura mínima por setor", negrito=True)
    for j, h in enumerate(["Setor", "Mínimo"]):
        c = preencher_folha(cfg, f"{get_column_letter(10 + j)}14", h, negrito=True)
        c.fill = cabecalho_fill; c.font = cabecalho_font
    for i, (setor, minimo) in enumerate(COBERTURA):
        cfg[f"J{15 + i}"] = setor; cfg[f"K{15 + i}"] = minimo
    preencher_folha(cfg, "M13", "Turnos (8h24 de trabalho + 1h de intervalo)", negrito=True)
    for j, h in enumerate(["Turno", "Entrada", "Saída", "Saída (Dom)", "Intervalo"]):
        c = preencher_folha(cfg, f"{get_column_letter(13 + j)}14", h, negrito=True)
        c.fill = cabecalho_fill; c.font = cabecalho_font
    for i, (nome, ini, fim, fim_dom, intervalo) in enumerate(TURNOS):
        for j, v in enumerate([nome, ini, fim, fim_dom, intervalo]):
            cfg[f"{get_column_letter(13 + j)}{15 + i}"] = v
    for cel in ("B3", "B4", "B5"):
        cfg[cel].font = Font(bold=True, size=12, color=TINTA)
        cfg[cel].fill = PatternFill("solid", fgColor="FFFFFF")
        cfg[cel].border = Border(left=fina, right=fina, top=fina, bottom=fina)
    cfg["A1"].border = Border(bottom=Side(style="medium", color=BORDA))
    cfg.column_dimensions["B"].width = 30
    cfg.column_dimensions["D"].width = 26
    for col in ("E", "F", "G", "H", "J"):
        cfg.column_dimensions[col].width = 14
    cfg.sheet_view.showGridLines = False

    nomes = {"cfgAno": "Config!$B$3", "cfgMes": "Config!$B$4", "cfgSemente": "Config!$B$5",
             "FuncNome": "Config!$B$15:$B$50", "FuncSetor": "Config!$C$15:$C$50",
             "FuncCargo": "Config!$D$15:$D$50", "FeriIni": "Config!$E$15:$E$50",
             "FeriFim": "Config!$F$15:$F$50", "AfasIni": "Config!$G$15:$G$50",
             "AfasFim": "Config!$H$15:$H$50", "CobSetor": "Config!$J$15:$J$22",
             "CobMin": "Config!$K$15:$K$22"}
    for nome, ref in nomes.items():
        wb.defined_names[nome] = DefinedName(nome, attr_text=ref)

    # ============ BASEDADOS ============
    bd = wb.create_sheet("BaseDados")
    main_headers = ["Nome do funcionário", "Setor", "Cargo", "Data", "Dia da semana",
                    "Horário de entrada", "Horário de saída", "Intervalo",
                    "Total de horas trabalhadas", "Situação", "Domingo trabalhado",
                    "Domingo de folga", "Resumo"]
    for j, h in enumerate(main_headers):
        c = preencher_folha(bd, f"{get_column_letter(1 + j)}1", h, negrito=True)
        c.fill = cabecalho_fill; c.font = cabecalho_font
    # helpers N..AB (ocultas)
    helper_headers = ["k", "d", "Data", "dow", "Sem", "Turno", "ÉDomFolga", "SemTemDom",
                      "FolgaIdx", "ÉFolga", "Ferias/Afast", "Situação", "EntradaMin",
                      "SaídaMin", "Intervalo"]
    for j, h in enumerate(helper_headers):
        preencher_folha(bd, f"{get_column_letter(14 + j)}1", h)

    ultima = 1 + LINHAS
    for r in range(2, ultima + 1):
        # helpers
        bd[f"N{r}"] = "=INT((ROW()-2)/31)"
        bd[f"O{r}"] = "=MOD(ROW()-2,31)+1"
        bd[f"P{r}"] = f'=IF(O{r}<=Config!$B$8,DATE(cfgAno,cfgMes,O{r}),"")'
        bd[f"Q{r}"] = f'=IF(P{r}="","",WEEKDAY(P{r},2))'
        bd[f"R{r}"] = f'=IF(P{r}="","",INT((P{r}-Config!$B$9)/7))'
        bd[f"S{r}"] = f'=IF(P{r}="","",MOD(N{r}+R{r}+cfgSemente-1,3))'
        bd[f"T{r}"] = (
            f'=IF(P{r}="","",IF(Q{r}=7,IF(OR(MOD(INT((P{r}-Config!$B$10)/7),Config!$B$11)=MOD(N{r},Config!$B$11),'
            f'MOD(INT((P{r}-Config!$B$10)/7),Config!$B$11)=MOD(N{r}+2,Config!$B$11)),1,0),0))')
        bd[f"U{r}"] = (
            f'=IF(P{r}="","",IF(AND(Config!$B$9+7*R{r}+6>=Config!$B$7,Config!$B$9+7*R{r}+6<=Config!$B$7+Config!$B$8-1,'
            f'OR(MOD(INT((Config!$B$9+7*R{r}+6-Config!$B$10)/7),Config!$B$11)=MOD(N{r},Config!$B$11),'
            f'MOD(INT((Config!$B$9+7*R{r}+6-Config!$B$10)/7),Config!$B$11)=MOD(N{r}+2,Config!$B$11))),1,0))')
        bd[f"V{r}"] = f'=MOD(N{r}+R{r}+cfgSemente-1,6)'
        bd[f"W{r}"] = (
            f'=IF(P{r}="","",IF(T{r}=1,1,IF(U{r}=1,IF(Q{r}-1=V{r},1,0),'
            f'IF(OR(Q{r}-1=V{r},Q{r}-1=MOD(V{r}+3,6)),1,0))))')
        bd[f"X{r}"] = (
            f'=IF(P{r}="","",IF(AND(INDEX(FeriIni,N{r}+1)<>"",INDEX(FeriIni,N{r}+1)<=P{r},P{r}<=INDEX(FeriFim,N{r}+1)),"Férias",'
            f'IF(AND(INDEX(AfasIni,N{r}+1)<>"",INDEX(AfasIni,N{r}+1)<=P{r},P{r}<=INDEX(AfasFim,N{r}+1)),"Afastamento","")))')
        bd[f"Y{r}"] = f'=IF(P{r}="","",IF(X{r}<>"",X{r},IF(W{r}=1,"Folga","Trabalhando")))'
        bd[f"Z{r}"] = f'=IF(Y{r}="Trabalhando",CHOOSE(S{r}+1,420,588,696),"")'
        bd[f"AA{r}"] = f'=IF(Y{r}="Trabalhando",CHOOSE(S{r}+1,984,1152,IF(Q{r}=7,1200,1260)),"")'
        bd[f"AB{r}"] = f'=IF(Y{r}="Trabalhando",CHOOSE(S{r}+1,"11:00-12:00","13:30-14:30","15:30-16:30"),"")'
        # principais
        bd[f"A{r}"] = f"=INDEX(FuncNome,N{r}+1)"
        bd[f"B{r}"] = f"=INDEX(FuncSetor,N{r}+1)"
        bd[f"C{r}"] = f"=INDEX(FuncCargo,N{r}+1)"
        bd[f"D{r}"] = f'=IF(P{r}="","",P{r})'
        bd[f"E{r}"] = f'=IF(P{r}="","",CHOOSE(Q{r},"Segunda","Terça","Quarta","Quinta","Sexta","Sábado","Domingo"))'
        bd[f"F{r}"] = f'=IF(Y{r}="Trabalhando",TEXT(Z{r}/1440,"hh:mm"),"-")'
        bd[f"G{r}"] = f'=IF(Y{r}="Trabalhando",TEXT(AA{r}/1440,"hh:mm"),"-")'
        bd[f"H{r}"] = f'=IF(Y{r}="Trabalhando",AB{r},"-")'
        bd[f"I{r}"] = f'=IF(Y{r}="Trabalhando",8.4,0)'
        bd[f"J{r}"] = f'=IF(P{r}="","",Y{r})'
        bd[f"K{r}"] = f'=IF(AND(Q{r}=7,Y{r}="Trabalhando"),"Sim","")'
        bd[f"L{r}"] = f'=IF(AND(Q{r}=7,Y{r}="Folga"),"Sim","")'
        bd[f"M{r}"] = f'=IF(Y{r}="Trabalhando",F{r}&"-"&G{r},Y{r})'
        bd[f"D{r}"].number_format = "dd/mm/yyyy"
        bd[f"I{r}"].number_format = "0,00"
    for col in range(14, 29):
        bd.column_dimensions[get_column_letter(col)].hidden = True
    bd.freeze_panes = "A2"
    bd.sheet_view.showGridLines = False

    # ============ ESCALA (matriz) ============
    esc = wb.create_sheet("Escala")
    preencher_folha(esc, "A1", "📅 ESCALA MENSAL AUTOMÁTICA — 5x2 · 42h · troque Mês/Ano na aba Config",
                    negrito=True, tamanho=13, cor=VERDE)
    preencher_folha(esc, "A3", "Verde: trabalhando · Vermelho: folga · Azul: férias · Cinza: afastamento")
    dias_cols = [get_column_letter(3 + d) for d in range(NDIAS)]  # C..AG
    for d, col in enumerate(dias_cols, start=1):
        esc[f"{col}5"] = f'=IF({d}>Config!$B$8,"",DATE(cfgAno,cfgMes,{d}))'
        esc[f"{col}5"].number_format = "dd/mm"
        esc[f"{col}6"] = f'=IF({col}5="","",CHOOSE(WEEKDAY({col}5,2),"Seg","Ter","Qua","Qui","Sex","Sáb","DOM"))'
        esc[f"{col}7"] = d
        for rr in (5, 6, 7):
            c = esc[f"{col}{rr}"]
            c.alignment = Alignment(horizontal="center")
            if rr == 7:
                c.fill = cabecalho_fill; c.font = cabecalho_font
            elif rr == 6:
                c.font = Font(bold=True, color=CINZA, size=9)
    preencher_folha(esc, "A7", "Funcionário", negrito=True); esc["A7"].fill = cabecalho_fill
    esc["A7"].font = cabecalho_font
    preencher_folha(esc, "B7", "Setor", negrito=True); esc["B7"].fill = cabecalho_fill
    esc["B7"].font = cabecalho_font
    esc["B7"].alignment = Alignment(horizontal="center")
    for k in range(NFUNC):
        r = 8 + k
        esc[f"A{r}"] = f"=INDEX(FuncNome,ROW()-7)"
        esc[f"B{r}"] = f"=INDEX(FuncSetor,ROW()-7)"
        esc[f"B{r}"].font = Font(size=9, color=CINZA)
        for d in range(1, NDIAS + 1):
            col = get_column_letter(2 + d)
            idx = f"1+(ROW()-8)*31+({d}-1)"
            esc[f"{col}{r}"] = (
                f'=IF({d}>Config!$B$8,"",IF(INDEX(BaseDados!$Y$2:$Y${ultima},{idx})="Trabalhando",'
                f'TEXT(INDEX(BaseDados!$Z$2:$Z${ultima},{idx})/1440,"hh:mm")&"-"&'
                f'TEXT(INDEX(BaseDados!$AA$2:$AA${ultima},{idx})/1440,"hh:mm"),'
                f'INDEX(BaseDados!$Y$2:$Y${ultima},{idx})))'
            )
            esc[f"{col}{r}"].alignment = Alignment(horizontal="center")
            esc[f"{col}{r}"].font = Font(size=8)
    faixa = f"C8:{get_column_letter(2 + NDIAS)}{7 + NFUNC}"
    esc.conditional_formatting.add(faixa, FormulaRule(formula=[f'ISNUMBER(SEARCH("Folga",C8))'],
                                                      fill=PatternFill("solid", fgColor=VERMELHO_BG),
                                                      font=Font(color=VERMELHO, bold=True), stopIfTrue=True))
    esc.conditional_formatting.add(faixa, FormulaRule(formula=[f'ISNUMBER(SEARCH("Férias",C8))'],
                                                      fill=PatternFill("solid", fgColor=AZUL_BG),
                                                      font=Font(color=AZUL, bold=True), stopIfTrue=True))
    esc.conditional_formatting.add(faixa, FormulaRule(formula=[f'ISNUMBER(SEARCH("Afastamento",C8))'],
                                                      fill=PatternFill("solid", fgColor=CINZA_BG),
                                                      font=Font(color=CINZA, bold=True), stopIfTrue=True))
    esc.conditional_formatting.add(faixa, FormulaRule(formula=[f'C8<>""'],
                                                      fill=PatternFill("solid", fgColor=VERDE_BG),
                                                      font=Font(color=VERDE)))
    esc.conditional_formatting.add("C6:AG6", FormulaRule(
        formula=['C6="DOM"'], font=Font(bold=True, color=VERMELHO, size=9), stopIfTrue=True))
    esc.conditional_formatting.add("C6:AG6", FormulaRule(
        formula=['C6="SÁB"'], font=Font(bold=True, color=AZUL, size=9), stopIfTrue=True))
    esc.column_dimensions["A"].width = 26
    esc.column_dimensions["B"].width = 16
    for col in dias_cols:
        esc.column_dimensions[col].width = 10.5
    esc.row_dimensions[1].height = 22
    esc.row_dimensions[3].height = 14
    esc.freeze_panes = "C8"
    esc.sheet_view.showGridLines = False

    # ============ ALERTAS ============
    al = wb.create_sheet("Alertas")
    preencher_folha(al, "A1", "⚠️ ALERTAS DE COBERTURA — presentes × mínimo por setor/dia",
                    negrito=True, tamanho=13, cor=VERDE)
    preencher_folha(al, "A3", "Amarelo = abaixo do mínimo (setores com 1–2 pessoas terão alertas inevitáveis na folga)")
    for d, col in enumerate(dias_cols, start=1):
        al[f"{col}5"] = d
        c = al[f"{col}5"]; c.fill = cabecalho_fill; c.font = cabecalho_font
        c.alignment = Alignment(horizontal="center")
    preencher_folha(al, "A5", "Setor", negrito=True); al["A5"].fill = cabecalho_fill
    al["A5"].font = cabecalho_font
    preencher_folha(al, "B5", "Mínimo", negrito=True); al["B5"].fill = cabecalho_fill
    al["B5"].font = cabecalho_font
    for i, (setor, _min) in enumerate(COBERTURA):
        r = 6 + i
        al[f"A{r}"] = setor
        al[f"B{r}"] = f'=INDEX(CobMin,MATCH(A{r},CobSetor,0))'
        for d in range(1, NDIAS + 1):
            col = get_column_letter(2 + d)
            al[f"{col}{r}"] = (
                f'=IF({d}>Config!$B$8,"",COUNTIFS(BaseDados!$B:$B,$A{r},'
                f'BaseDados!$D:$D,DATE(cfgAno,cfgMes,{d}),BaseDados!$J:$J,"Trabalhando"))'
            )
            al[f"{col}{r}"].alignment = Alignment(horizontal="center")
            al[f"{col}{r}"].font = Font(size=9)
    faixa_al = f"C6:{get_column_letter(2 + NDIAS)}{5 + len(COBERTURA)}"
    al.conditional_formatting.add(faixa_al, FormulaRule(
        formula=[f'AND(C6<>"",C6<$B6)'], fill=PatternFill("solid", fgColor=AMARELO_BG),
        font=Font(color="8D6E00", bold=True)))
    al.conditional_formatting.add(faixa_al, FormulaRule(
        formula=[f'AND(C6<>"",C6>=$B6)'], fill=PatternFill("solid", fgColor=VERDE_BG),
        font=Font(color=VERDE)))
    resumo_col = get_column_letter(3 + NDIAS + 1)
    resumo_col2 = get_column_letter(4 + NDIAS + 1)
    preencher_folha(al, f"{resumo_col}5", "Dias abaixo", negrito=True)
    al[f"{resumo_col}5"].fill = cabecalho_fill; al[f"{resumo_col}5"].font = cabecalho_font
    preencher_folha(al, f"{resumo_col2}5", "% do mês OK", negrito=True)
    al[f"{resumo_col2}5"].fill = cabecalho_fill; al[f"{resumo_col2}5"].font = cabecalho_font
    for i in range(len(COBERTURA)):
        r = 6 + i
        al[f"{resumo_col}{r}"] = (
            f'=SUMPRODUCT((C{r}:{get_column_letter(2 + NDIAS)}{r}<>"")*(C{r}:{get_column_letter(2 + NDIAS)}{r}<$B{r}))')
        al[f"{resumo_col2}{r}"] = (
            f'=IF(SUMPRODUCT((C{r}:{get_column_letter(2 + NDIAS)}{r}<>"")*1)=0,"",'
            f'1-{resumo_col}{r}/SUMPRODUCT((C{r}:{get_column_letter(2 + NDIAS)}{r}<>"")*1))')
        al[f"{resumo_col2}{r}"].number_format = "0%"
        for cc in (resumo_col, resumo_col2):
            al[f"{cc}{r}"].alignment = Alignment(horizontal="center")
    preencher_folha(al, "A16", "Total de alertas no mês", negrito=True)
    al["B16"] = f'=SUMPRODUCT((C6:{get_column_letter(2 + NDIAS)}11<>"")*(C6:{get_column_letter(2 + NDIAS)}11<$B6:$B11))'
    al["B16"].font = Font(bold=True, color=AMARELO)
    al.column_dimensions["A"].width = 22
    al.column_dimensions["B"].width = 10
    al.column_dimensions[resumo_col].width = 11
    al.column_dimensions[resumo_col2].width = 11
    for col in dias_cols:
        al.column_dimensions[col].width = 5
    al.freeze_panes = "C6"
    al.sheet_view.showGridLines = False

    # ============ DASHBOARD ============
    db = wb.create_sheet("Dashboard", 0)
    db.sheet_view.showGridLines = False
    db.merge_cells("A1:J1")
    preencher_folha(db, "A1", "  ESCALA DO SUPERMERCADO", negrito=True, tamanho=15, cor="FFFFFF", fundo=ESCURO)
    db["A1"].alignment = Alignment(horizontal="left", vertical="center")
    db.merge_cells("A2:J2")
    preencher_folha(db, "A2", "  Visão gerencial do mês — troque Ano/Mês na aba Config e tudo aqui atualiza sozinho",
                    tamanho=9, cor=CINZA)
    db["A2"].alignment = Alignment(horizontal="left", vertical="center")
    db.row_dimensions[1].height = 34
    db.row_dimensions[2].height = 16

    borda_card = Border(left=fina, right=fina, top=fina, bottom=fina)
    branco = PatternFill("solid", fgColor="FFFFFF")

    def card(col, row, label, formula, accent, formato=None):
        cl, cl2 = get_column_letter(col), get_column_letter(col + 1)
        for rr in range(row, row + 4):
            for cc in (col, col + 1):
                c = db.cell(row=rr, column=cc)
                c.fill = branco
                c.border = borda_card
        db.merge_cells(f"{cl}{row}:{cl2}{row}")
        db[f"{cl}{row}"].fill = PatternFill("solid", fgColor=accent)
        db.merge_cells(f"{cl}{row + 1}:{cl2}{row + 1}")
        lb = db[f"{cl}{row + 1}"]
        lb.value = label
        lb.font = Font(size=8, color=CINZA, bold=True)
        lb.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        db.merge_cells(f"{cl}{row + 2}:{cl2}{row + 3}")
        v = db[f"{cl}{row + 2}"]
        v.value = formula
        v.font = Font(size=20, color=TINTA, bold=True)
        v.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        if formato:
            v.number_format = formato

    kpis1 = [
        ("TOTAL DE FUNCIONÁRIOS", "=COUNTA(Config!$B$15:$B$50)", ACENTO, "0"),
        ("TRABALHANDO HOJE", '=COUNTIFS(BaseDados!$D:$D,TODAY(),BaseDados!$J:$J,"Trabalhando")', ACENTO, "0"),
        ("DE FOLGA HOJE", '=COUNTIFS(BaseDados!$D:$D,TODAY(),BaseDados!$J:$J,"Folga")', "EF4444", "0"),
        ("DE FÉRIAS NO MÊS", '=COUNTIF(BaseDados!$J:$J,"Férias")', AZUL, "0"),
        ("AFASTADOS NO MÊS", '=COUNTIF(BaseDados!$J:$J,"Afastamento")', CINZA, "0"),
    ]
    for i, (rot, f, ac, fmt) in enumerate(kpis1):
        card(1 + i * 2, 4, rot, f, ac, fmt)
    kpis2 = [
        ("HORAS PREVISTAS NO MÊS", "=SUM(BaseDados!$I:$I)", "8B5CF6", "0.0"),
        ("DOMINGOS DE FOLGA NO MÊS", '=COUNTIF(BaseDados!$L:$L,"Sim")', ACENTO, "0"),
        ("DIAS ACIMA DA JORNADA (HE)", "=SUMPRODUCT((BaseDados!$I$2:$I$" + str(1 + LINHAS) + ">8.4)*1)", AMARELO, "0"),
        ("COBERTURA OK NO MÊS", '=1-Alertas!$B$16/SUMPRODUCT((Alertas!$C$6:$AG$11<>"")*1)', ACENTO, "0%"),
        ("ALERTAS DE COBERTURA", "=Alertas!$B$16", AMARELO, "0"),
    ]
    for i, (rot, f, ac, fmt) in enumerate(kpis2):
        card(1 + i * 2, 9, rot, f, ac, fmt)
    for rr, h in ((4, 4), (5, 14), (6, 26), (7, 8), (8, 6), (9, 4), (10, 14), (11, 26), (12, 8)):
        db.row_dimensions[rr].height = h
    db.column_dimensions["A"].width = 24
    for cl in ("B", "C", "D", "E", "F", "G", "H", "I", "J"):
        db.column_dimensions[cl].width = 13
    db.column_dimensions["K"].width = 14
    db.column_dimensions["L"].width = 13

    def secao(row, texto):
        preencher_folha(db, f"A{row}", texto, negrito=True, tamanho=11, cor=TINTA)
        for cc in range(1, 11):
            db.cell(row=row, column=cc).border = Border(bottom=Side(style="medium", color=BORDA))

    def grafico(ws, ancora, titulo, cat_ref, val_ref, cor):
        ch = BarChart()
        ch.title = titulo
        ch.height = 7
        ch.width = 12
        ch.add_data(val_ref, titles_from_data=False)
        ch.set_categories(cat_ref)
        ch.legend = None
        ch.gapWidth = 60
        ch.series[0].graphicalProperties.solidFill = cor
        ws.add_chart(ch, ancora)

    setores = [s for s, _ in COBERTURA]
    n_set = len(setores)

    secao(14, "👥  SETORES E FOLGAS")
    preencher_folha(db, "A15", "Setor", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "B15", "Funcionários", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    for i, s in enumerate(setores):
        db[f"A{16 + i}"] = s
        db[f"B{16 + i}"] = f'=COUNTIF(Config!$C$15:$C$50,A{16 + i})'
    grafico(db, "C15", "Funcionários por setor",
            Reference(db, min_col=1, min_row=16, max_row=15 + n_set),
            Reference(db, min_col=2, min_row=16, max_row=15 + n_set), ACENTO)
    preencher_folha(db, "K15", "Setor", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "L15", "Folgas no mês", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    for i, s in enumerate(setores):
        db[f"K{16 + i}"] = s
        db[f"L{16 + i}"] = f'=COUNTIFS(BaseDados!$B:$B,K{16 + i},BaseDados!$J:$J,"Folga")'
    grafico(db, "M15", "Distribuição de folgas por setor",
            Reference(db, min_col=11, min_row=16, max_row=15 + n_set),
            Reference(db, min_col=12, min_row=16, max_row=15 + n_set), "EF4444")

    secao(31, "📈  RITMO DO MÊS")
    preencher_folha(db, "A32", "Dia", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "B32", "Trabalhando", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    for d in range(1, NDIAS + 1):
        db[f"A{32 + d}"] = d
        db[f"B{32 + d}"] = (
            f'=IF({d}>Config!$B$8,"",COUNTIFS(BaseDados!$D:$D,DATE(cfgAno,cfgMes,{d}),'
            f'BaseDados!$J:$J,"Trabalhando"))')
    grafico(db, "C32", "Funcionários trabalhando por dia",
            Reference(db, min_col=1, min_row=33, max_row=32 + NDIAS),
            Reference(db, min_col=2, min_row=33, max_row=32 + NDIAS), ACENTO)
    preencher_folha(db, "K32", "Hora", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "L32", "Média presente", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    for i, h in enumerate(range(7, 21)):
        db[f"K{33 + i}"] = f"{h}h"
        db[f"L{33 + i}"] = (
            f'=COUNTIFS(BaseDados!$Y:$Y,"Trabalhando",BaseDados!$Z:$Z,"<="&{h * 60},'
            f'BaseDados!$AA:$AA,">"&{h * 60})/MAX(1,Config!$B$8)')
        db[f"L{33 + i}"].number_format = "0.0"
    grafico(db, "M32", "Cobertura operacional por horário",
            Reference(db, min_col=11, min_row=33, max_row=46),
            Reference(db, min_col=12, min_row=33, max_row=46), "3B82F6")

    secao(48, "☀️  DOMINGOS E JORNADA POR FUNCIONÁRIO")
    preencher_folha(db, "A49", "Funcionário", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "B49", "Domingos de folga", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "C49", "Meta 2", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "F49", "Funcionário", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "G49", "Horas no mês", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "H49", "Jornada", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    preencher_folha(db, "I49", "Diferença", negrito=True, tamanho=9, cor="FFFFFF", fundo=ESCURO)
    for k in range(NFUNC):
        r = 50 + k
        db[f"A{r}"] = f"=INDEX(FuncNome,{k + 1})"
        db[f"B{r}"] = f'=COUNTIFS(BaseDados!$A:$A,A{r},BaseDados!$L:$L,"Sim")'
        db[f"C{r}"] = f'=IF(B{r}>=2,"✔ OK","⚠ Completar")'
        db[f"F{r}"] = f"=INDEX(FuncNome,{k + 1})"
        db[f"G{r}"] = f"=SUMIF(BaseDados!$A:$A,F{r},BaseDados!$I:$I)"
        db[f"H{r}"] = f'=COUNTIFS(BaseDados!$A:$A,F{r},BaseDados!$J:$J,"Trabalhando")*8.4'
        db[f"I{r}"] = f"=G{r}-H{r}"
        for cc in ("G", "H", "I"):
            db[f"{cc}{r}"].number_format = "0.0"
        db[f"C{r}"].font = Font(size=9, color=VERDE)
        db[f"I{r}"].font = Font(size=9, color=VERDE)
    db.column_dimensions["F"].width = 24
    db.column_dimensions["G"].width = 13
    db.column_dimensions["H"].width = 11
    db.column_dimensions["I"].width = 11
    db.column_dimensions["C"].width = 13

    # ============ HISTÓRICO ============
    hi = wb.create_sheet("Historico")
    preencher_folha(hi, "A1", "🗄️ HISTÓRICO — use a macro 'CopiarParaHistorico' (módulo VBA) para arquivar cada mês",
                    negrito=True, cor=VERDE)
    for j, h in enumerate(["Mês/Ano"] + main_headers):
        c = preencher_folha(hi, f"{get_column_letter(1 + j)}3", h, negrito=True)
        c.fill = cabecalho_fill; c.font = cabecalho_font

    ordem = ["Dashboard", "Escala", "Config", "Alertas", "BaseDados", "Historico"]
    wb._sheets = [wb[n] for n in ordem]
    cores_aba = {"Dashboard": ESCURO, "Escala": VERDE, "Config": AZUL, "Alertas": AMARELO,
                 "BaseDados": CINZA, "Historico": "94A3B8"}
    for nome_aba, cor_aba in cores_aba.items():
        wb[nome_aba].sheet_properties.tabColor = cor_aba

    wb.active = 0
    os.makedirs(os.path.dirname(SAIDA), exist_ok=True)
    wb.save(SAIDA)
    print("Pasta de trabalho salva em:", SAIDA)


if __name__ == "__main__":
    ok = validar()
    if not ok:
        raise SystemExit(1)
    construir()
