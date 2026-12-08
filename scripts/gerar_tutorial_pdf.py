#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Gera docs/TUTORIAL_1PAGINA.pdf — folha de referência rápida (A4 paisagem)."""
import os
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.colors import HexColor
from reportlab.pdfgen import canvas

AQUI = os.path.dirname(os.path.abspath(__file__))
SAIDA = os.path.join(AQUI, "..", "docs", "TUTORIAL_1PAGINA.pdf")

TINTA = HexColor("#0F172A")
CINZA = HexColor("#6B7280")
BORDA = HexColor("#E5E7EB")
ESMER = HexColor("#10B981")
ESMER_E = HexColor("#047857")
CLARO = HexColor("#F8FAFC")
AZUL = HexColor("#2563EB")
VERM = HexColor("#DC2626")
AMAR = HexColor("#D97706")
BRANCO = HexColor("#FFFFFF")

W, H = landscape(A4)
c = canvas.Canvas(SAIDA, pagesize=(W, H))
c.setTitle("Escala do Supermercado — Guia Rápido em 1 Página")


def txt(x, y, s, size=9, cor=CINZA, bold=False):
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    c.setFillColor(cor)
    c.drawString(x, y, s)


def caixa(x, y, w, h, cor=BRANCO, raio=6, contorno=BORDA):
    c.setFillColor(cor)
    c.setStrokeColor(contorno)
    c.setLineWidth(0.8)
    c.roundRect(x, y, w, h, raio, stroke=1, fill=1)


def passo(x, y, w, num, titulo, linhas):
    caixa(x, y, w, 74, CLARO, contorno=BORDA)
    c.setFillColor(ESMER)
    c.roundRect(x, y + 74 - 5, w, 5, 2, stroke=0, fill=1)
    c.setFillColor(TINTA)
    c.circle(x + 18, y + 50, 10, stroke=0, fill=1)
    c.setFillColor(BRANCO)
    c.setFont("Helvetica-Bold", 10)
    c.drawCentredString(x + 18, y + 46.5, str(num))
    txt(x + 34, y + 47, titulo, 10.5, TINTA, bold=True)
    for i, ln in enumerate(linhas):
        txt(x + 34, y + 33 - i * 10.5, ln, 8.6, CINZA)


MARGEM = 30

# ---------- Cabeçalho ----------
c.setFillColor(TINTA)
c.rect(0, H - 74, W, 74, stroke=0, fill=1)
c.setFillColor(ESMER)
c.rect(0, H - 78, W, 4, stroke=0, fill=1)
txt(MARGEM, H - 40, "ESCALA DO SUPERMERCADO — GUIA RÁPIDO", 17, BRANCO, bold=True)
txt(MARGEM, H - 58, "Tudo se resolve na aba CONFIG. A planilha faz o resto sozinha.", 9.5, HexColor("#94A3B8"))
txt(W - MARGEM - 250, H - 40, "REGRA DE OURO", 9, ESMER, bold=True)
txt(W - MARGEM - 250, H - 55, "Só mexa na aba Config.", 10, BRANCO, bold=True)
txt(W - MARGEM - 250, H - 67, "As outras abas se calculam sozinhas.", 8.5, HexColor("#94A3B8"))

# ---------- 5 passos ----------
col_w = (W - 2 * MARGEM - 4 * 10) / 5
y0 = H - 175
passos = [
    ("TROCAR O MÊS", [
        "1. Aba Config (abaixo da tela).",
        "2. Ao lado de Ano: 2025, Enter.",
        "3. Ao lado de Mês: 3 = março, Enter.",
        "Pronto! Escala, folgas, horários e",
        "cores criados automaticamente.",
    ]),
    ("MARCAR FÉRIAS", [
        "1. Aba Config, ache a pessoa",
        "   na lista (a partir da linha 15).",
        "2. Férias Início: 10/03/2025, Enter.",
        "3. Férias Fim: 25/03/2025, Enter.",
        "Fica azul. Atestado: colunas Afast.",
    ]),
    ("TROCAR AS FOLGAS", [
        "Aba Config, caixinha Semente:",
        "mude 1 para 2, Enter.",
        "Cada número embaralha as folgas.",
        "As regras NUNCA mudam: 5x2,",
        "42h e 2 domingos de folga.",
    ]),
    ("IMPRIMIR", [
        "1. Aba Escala.",
        "2. Ctrl + P.",
        "3. Orientação: Paisagem.",
        "4. Imprimir — o mês inteiro",
        "   sai em 1 página.",
    ]),
    ("FUNCIONÁRIO NOVO / SAIU", [
        "Chegou: linha vazia na lista da",
        "Config — Nome, Setor, Cargo.",
        "Saiu: apague o nome dele.",
        "A escala se ajusta sozinha,",
        "sem quebrar nada.",
    ]),
]
for i, (tit, lns) in enumerate(passos):
    passo(MARGEM + i * (col_w + 10), y0, col_w, i + 1, tit, lns)

# ---------- Cores ----------
y_cores = y0 - 108
txt(MARGEM, y_cores + 60, "COMO LER AS CORES (aba Escala: linha = pessoa, coluna = dia)", 10, TINTA, bold=True)
legenda = [
    (HexColor("#ECFDF5"), ESMER_E, "TRABALHA", "mostra o horário, ex. 07:00-16:24"),
    (HexColor("#FEF2F2"), VERM, "FOLGA", "descanso"),
    (HexColor("#EFF6FF"), AZUL, "FÉRIAS", "você marcou na Config"),
    (HexColor("#F3F4F6"), CINZA, "AFASTADO", "atestado / licença"),
    (HexColor("#FFFBEB"), AMAR, "ATENÇÃO", "setor com menos gente que o mínimo"),
]
lx = MARGEM
for fundo, cor, nome, desc in legenda:
    w_leg = 148
    caixa(lx, y_cores + 6, w_leg, 42, BRANCO)
    c.setFillColor(fundo)
    c.roundRect(lx + 8, y_cores + 26, 14, 14, 3, stroke=0, fill=1)
    c.setFillColor(cor)
    c.roundRect(lx + 8, y_cores + 26, 14, 14, 3, stroke=1, fill=0)
    txt(lx + 28, y_cores + 33, nome, 9, cor, bold=True)
    txt(lx + 8, y_cores + 14, desc, 7.6, CINZA)
    lx += w_leg + 9

# ---------- Luz amarela + perguntas ----------
y_baixo = 46
caixa(MARGEM, y_baixo, W - 2 * MARGEM, 96, CLARO)
txt(MARGEM + 14, y_baixo + 76, "LUZ AMARELA = AVISINHO, NÃO ERRO", 9.5, AMAR, bold=True)
txt(MARGEM + 14, y_baixo + 62, "Aba Alertas mostra qual setor e qual dia. Setores com 1-2 pessoas (CPD, Motorista, Hortifrúti, Prevenção)", 8.6, CINZA)
txt(MARGEM + 14, y_baixo + 51, "acendem sempre que a única pessoa folga — é impossível diferente. Combine com ela ou com outro setor.", 8.6, CINZA)
txt(W / 2 + 10, y_baixo + 76, "DÚVIDAS RÁPIDAS", 9.5, TINTA, bold=True)
resp = [
    ("Digitei e nada mudou", "aperte Enter depois de digitar"),
    ("Quero folgas em dias diferentes", "mude a Semente na Config"),
    ("Um dia específico", "aba Escala, ache a coluna do dia"),
    ("Vale para 2026, 2027...?", "sim — testado até 2030, troque o Ano"),
]
for i, (q, r) in enumerate(resp):
    col = i % 2
    lin = i // 2
    xq = W / 2 + 10 + col * 250
    txt(xq, y_baixo + 62 - lin * 12, "- " + q + ": ", 8.4, TINTA, bold=True)
    txt(xq + c.stringWidth("- " + q + ": ", "Helvetica-Bold", 8.4), y_baixo + 62 - lin * 12, r, 8.4, CINZA)

txt(MARGEM, 22, "Funciona sem macros e sem internet. Tutorial completo: docs/TUTORIAL_FACIL.md", 7.5, CINZA)

c.showPage()
c.save()
print("PDF salvo em", os.path.normpath(SAIDA))
