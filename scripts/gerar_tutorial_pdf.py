#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Gera docs/TUTORIAL_RAPIDO.pdf — guia rápido com layout automático (sem sobreposição)."""
import os
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                TableStyle, KeepTogether, PageBreak)

AQUI = os.path.dirname(os.path.abspath(__file__))
SAIDA = os.path.join(AQUI, "..", "docs", "TUTORIAL_RAPIDO.pdf")

TINTA = colors.HexColor("#0F172A")
CINZA = colors.HexColor("#6B7280")
BORDA = colors.HexColor("#E5E7EB")
ESMER = colors.HexColor("#10B981")
ESMER_E = colors.HexColor("#047857")
CLARO = colors.HexColor("#F8FAFC")
AZUL = colors.HexColor("#2563EB")
VERM = colors.HexColor("#DC2626")
AMAR = colors.HexColor("#D97706")
BRANCO = colors.white

doc = SimpleDocTemplate(SAIDA, pagesize=A4,
                        leftMargin=1.5 * cm, rightMargin=1.5 * cm,
                        topMargin=1.2 * cm, bottomMargin=1.2 * cm,
                        title="Escala do Supermercado — Guia Rápido")

est_tit = ParagraphStyle("tit", fontName="Helvetica-Bold", fontSize=17,
                         textColor=BRANCO, leading=21)
est_sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=9.5,
                         textColor=colors.HexColor("#94A3B8"), leading=13)
est_secao = ParagraphStyle("sec", fontName="Helvetica-Bold", fontSize=11.5,
                           textColor=TINTA, leading=15, spaceBefore=10, spaceAfter=4)
est_passo_t = ParagraphStyle("pt", fontName="Helvetica-Bold", fontSize=10.5,
                             textColor=TINTA, leading=14)
est_passo_l = ParagraphStyle("pl", fontName="Helvetica", fontSize=9.5,
                             textColor=CINZA, leading=15)
est_num = ParagraphStyle("num", fontName="Helvetica-Bold", fontSize=13,
                         textColor=BRANCO, alignment=TA_CENTER, leading=16)
est_regra = ParagraphStyle("regra", fontName="Helvetica-Bold", fontSize=10.5,
                           textColor=ESMER_E, leading=15)
est_leg_t = ParagraphStyle("lt", fontName="Helvetica-Bold", fontSize=9.5,
                           leading=13)
est_leg_l = ParagraphStyle("ll", fontName="Helvetica", fontSize=8.5,
                           textColor=CINZA, leading=12)
est_qa_q = ParagraphStyle("qq", fontName="Helvetica-Bold", fontSize=9.5,
                          textColor=TINTA, leading=13)
est_qa_r = ParagraphStyle("qr", fontName="Helvetica", fontSize=9.5,
                          textColor=CINZA, leading=13)
est_rodape = ParagraphStyle("rod", fontName="Helvetica", fontSize=8,
                            textColor=CINZA, alignment=TA_CENTER, leading=11)


def faixa_titulo():
    t = Table([[Paragraph("ESCALA DO SUPERMERCADO — GUIA RÁPIDO", est_tit)],
               [Paragraph("Você só mexe na aba CONFIG. A planilha calcula todo o resto sozinha.", est_sub)]],
              colWidths=[17.0 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), TINTA),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12),
        ("TOPPADDING", (0, 0), (0, 0), 10),
        ("BOTTOMPADDING", (0, -1), (-1, -1), 10),
        ("LINEBELOW", (0, -1), (-1, -1), 3, ESMER),
    ]))
    return t


def caixa_regra():
    t = Table([[Paragraph("REGRA DE OURO: só mexa na aba Config. "
                          "As outras abas (Dashboard, Escala, Alertas, BaseDados, Histórico) "
                          "se calculam sozinhas — nunca digite nelas.", est_regra)]],
              colWidths=[17.0 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#ECFDF5")),
        ("BOX", (0, 0), (-1, -1), 1, ESMER),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t


def passo(num, titulo, linhas):
    corpo = [Paragraph(titulo, est_passo_t)] + [Paragraph(l, est_passo_l) for l in linhas]
    t = Table([[Paragraph(str(num), est_num), corpo]], colWidths=[1.0 * cm, 16.0 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), ESMER),
        ("BACKGROUND", (1, 0), (1, 0), CLARO),
        ("VALIGN", (0, 0), (0, 0), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (1, 0), (1, 0), 10),
        ("RIGHTPADDING", (1, 0), (1, 0), 10),
        ("LINEBELOW", (0, 0), (-1, -1), 2, BRANCO),
    ]))
    return t


def bloco_legenda():
    dados = [
        [Paragraph("TRABALHA", ParagraphStyle("a", parent=est_leg_t, textColor=ESMER_E)),
         Paragraph("mostra o horário, ex.: 07:00-16:24", est_leg_l)],
        [Paragraph("FOLGA", ParagraphStyle("b", parent=est_leg_t, textColor=VERM)),
         Paragraph("descanso", est_leg_l)],
        [Paragraph("FÉRIAS", ParagraphStyle("c", parent=est_leg_t, textColor=AZUL)),
         Paragraph("você marcou na Config", est_leg_l)],
        [Paragraph("AFASTADO", ParagraphStyle("d", parent=est_leg_t, textColor=CINZA)),
         Paragraph("atestado / licença", est_leg_l)],
        [Paragraph("ATENÇÃO", ParagraphStyle("e", parent=est_leg_t, textColor=AMAR)),
         Paragraph("setor com menos gente que o mínimo", est_leg_l)],
    ]
    quadrados = [colors.HexColor("#ECFDF5"), colors.HexColor("#FEF2F2"),
                 colors.HexColor("#EFF6FF"), colors.HexColor("#F3F4F6"),
                 colors.HexColor("#FFFBEB")]
    t = Table(dados, colWidths=[2.6 * cm, 14.4 * cm])
    estilo = [("GRID", (0, 0), (-1, -1), 0.75, BORDA),
              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
              ("TOPPADDING", (0, 0), (-1, -1), 6),
              ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
              ("LEFTPADDING", (0, 0), (-1, -1), 10)]
    for i, q in enumerate(quadrados):
        estilo.append(("BACKGROUND", (0, i), (0, i), q))
    t.setStyle(TableStyle(estilo))
    return t


def bloco_duvidas():
    itens = [
        ("Digitei e nada mudou", "aperte Enter depois de digitar"),
        ("Quero as folgas em outros dias", "mude a Semente na aba Config (1 → 2 → 3...)"),
        ("Quem folga num dia específico?", "aba Escala, ache a coluna do dia (vermelho = folga)"),
        ("Vale para 2026, 2027, 2028...?", "sim — testada até 2030, inclusive ano bissexto"),
        ("Chegou funcionário novo", "aba Config, linha vazia: Nome, Setor, Cargo"),
        ("Alguém saiu da empresa", "aba Config, apague o nome dele"),
    ]
    dados = [[Paragraph(q, est_qa_q), Paragraph(r, est_qa_r)] for q, r in itens]
    t = Table(dados, colWidths=[6.4 * cm, 10.6 * cm])
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.75, BORDA),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("ROWBACKGROUNDS", (0, 0), (-1, -1), [BRANCO, CLARO]),
    ]))
    return t


def luz_amarela():
    txt = ("<b>Luz amarela é avisinho, não erro.</b> A aba <b>Alertas</b> mostra qual setor e "
           "qual dia ficaram com menos gente que o mínimo. Setores com 1–2 pessoas "
           "(CPD, Motorista, Hortifrúti, Prevenção, Encarregado) acendem sempre que a única "
           "pessoa folga — é impossível ser diferente. Nesse dia, a gerência combina com a "
           "própria pessoa ou pede apoio de outro setor.")
    p = ParagraphStyle("la", parent=est_leg_l, fontSize=9.5, leading=15)
    t = Table([[Paragraph(txt, p)]], colWidths=[17.0 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFFBEB")),
        ("BOX", (0, 0), (-1, -1), 1, AMAR),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t


E = []
E.append(faixa_titulo())
E.append(Spacer(1, 10))
E.append(caixa_regra())
E.append(Paragraph("OS 5 PASSOS DO DIA A DIA", est_secao))
E.append(passo(1, "Trocar o mês", [
    "1. Clique na aba Config (embaixo da tela).",
    "2. Ao lado de <b>Ano</b>: digite 2025 e aperte Enter.",
    "3. Ao lado de <b>Mês</b>: digite 3 (março) e aperte Enter.",
    "Pronto! Escala, folgas, horários e cores criados automaticamente."]))
E.append(passo(2, "Marcar férias ou atestado", [
    "1. Aba Config, ache a pessoa na lista (a partir da linha 15).",
    "2. <b>Férias Início</b>: 10/03/2025, Enter. <b>Férias Fim</b>: 25/03/2025, Enter.",
    "Fica azul. Atestado/licença: use as colunas Afast. Início e Afast. Fim (fica cinza)."]))
E.append(passo(3, "Trocar as folgas de lugar", [
    "Aba Config, caixinha <b>Semente</b>: mude 1 para 2 e aperte Enter.",
    "Cada número embaralha as folgas de um jeito novo.",
    "As regras NUNCA mudam: 5x2, 42 horas e 2 domingos de folga."]))
E.append(passo(4, "Imprimir a escala", [
    "1. Clique na aba Escala.  2. Aperte Ctrl + P.",
    "3. Em Orientação, escolha <b>Paisagem</b>.  4. Imprimir — o mês inteiro sai em 1 página."]))
E.append(passo(5, "Funcionário novo / saiu", [
    "Chegou: aba Config, linha vazia da lista — escreva Nome, Setor e Cargo.",
    "Saiu: apague o nome dele. A escala se ajusta sozinha, sem quebrar nada."]))
E.append(PageBreak())

E.append(Paragraph("COMO LER AS CORES (aba Escala: linha = pessoa, coluna = dia)", est_secao))
E.append(bloco_legenda())
E.append(Spacer(1, 4))
E.append(luz_amarela())
E.append(Paragraph("DÚVIDAS RÁPIDAS", est_secao))
E.append(bloco_duvidas())
E.append(Spacer(1, 10))
E.append(Paragraph("Funciona sem macros e sem internet · Tutorial completo: TUTORIAL_FACIL.md · "
                   "Planilha: Escala_Supermercado_Premium.xlsx", est_rodape))

doc.build(E)
print("PDF salvo em", os.path.normpath(SAIDA))
