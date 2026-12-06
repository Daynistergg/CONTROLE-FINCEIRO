#!/usr/bin/env python3
"""
gerar_site.py — transforma a planilha "Controle Financeiro Pessoal" em um site (index.html).

Uso:
    pip install openpyxl
    python gerar_site.py                      # usa a planilha padrão abaixo
    python gerar_site.py minha_planilha.xlsx  # ou informe o arquivo
    python gerar_site.py minha_planilha.xlsx -o pasta_saida

Sempre que você atualizar a planilha, rode o script de novo e o site é regenerado.
O resultado é UM arquivo HTML (sem dependências) — abra com duplo clique ou publique
em qualquer hospedagem (GitHub Pages, Netlify, Vercel...).
"""
import argparse
import json
import os
import sys
import warnings
from datetime import date, datetime

from openpyxl import load_workbook

warnings.filterwarnings("ignore")  # avisos de formatação condicional do Excel

ARQUIVO_PADRAO = "_DAYNISTER0__-_Controle_Financeiro_Pessoal_Dashboard___.xlsx"
MESES = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]
PRIMEIRA_LINHA, ULTIMA_LINHA = 9, 108  # faixa de lançamentos nas abas mensais


def numero(v):
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace("R$", "").replace(".", "").replace(",", ".").strip())
    except ValueError:
        return 0.0


def texto(v):
    return "" if v is None else str(v).strip()


def data_fmt(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%d/%m/%Y")
    return texto(v)


def ler_planilha(caminho):
    wb = load_workbook(caminho, read_only=True, data_only=True)

    titulo = "Organização Financeira Pessoal"
    mes_ref = None
    if "Dashboard" in wb.sheetnames:
        ws = wb["Dashboard"]
        for linha in ws.iter_rows(min_row=1, max_row=4, values_only=True):
            if linha and linha[0] and "FINANCEIRA" in str(linha[0]).upper():
                titulo = texto(linha[0]).title().replace(" | ", " | ")
            for c in linha:
                if c in MESES:
                    mes_ref = c

    orcamento = {}
    if "Config" in wb.sheetnames:
        for linha in wb["Config"].iter_rows(min_row=2, values_only=True):
            if len(linha) > 5 and linha[4]:
                orcamento[texto(linha[4])] = numero(linha[5])

    metas = []
    if "Metas" in wb.sheetnames:
        for linha in wb["Metas"].iter_rows(min_row=5, values_only=True):
            if linha and linha[0]:
                objetivo, guardado = numero(linha[2]), numero(linha[3])
                if objetivo or guardado:
                    metas.append({
                        "nome": texto(linha[0]),
                        "tipo": texto(linha[1]),
                        "objetivo": objetivo,
                        "guardado": guardado,
                    })

    lancamentos = []
    for i, mes in enumerate(MESES):
        if mes not in wb.sheetnames:
            continue
        for linha in wb[mes].iter_rows(
            min_row=PRIMEIRA_LINHA, max_row=ULTIMA_LINHA, max_col=9, values_only=True
        ):
            linha = list(linha) + [None] * (9 - len(linha))
            data, tipo, cat, desc, forma, valor, ess, conta, obs = linha
            if not texto(tipo) or numero(valor) == 0:
                continue
            lancamentos.append({
                "mes": i,
                "data": data_fmt(data),
                "tipo": texto(tipo),
                "categoria": texto(cat) or "Sem categoria",
                "descricao": texto(desc),
                "forma": texto(forma) or "Outro",
                "valor": numero(valor),
                "essencial": texto(ess),
                "conta": texto(conta),
                "obs": texto(obs),
            })
    wb.close()

    if mes_ref:
        mes_padrao = MESES.index(mes_ref)
    else:
        mes_padrao = datetime.now().month - 1

    return {
        "titulo": titulo,
        "meses": MESES,
        "mesPadrao": mes_padrao,
        "orcamento": orcamento,
        "metas": metas,
        "lancamentos": lancamentos,
        "geradoEm": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }


HTML = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Organização Financeira Pessoal</title>
  <meta name="description" content="Painel interativo de controle financeiro pessoal gerado a partir da planilha Excel." />
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <style>
    :root {
      --primaria: #0d9488;
      --primaria-hover: #0f766e;
      --primaria-suave: #f0fdfa;
      --primaria-borda: #99f6e4;
      --fundo: #f8fafc;
      --card: #ffffff;
      --texto: #0f172a;
      --subtexto: #64748b;
      --borda: #e2e8f0;
      --input-bg: #ffffff;
      --input-borda: #cbd5e1;
      --pill-bg: #eff6ff;
      --pill-texto: #1e40af;
      --sombra: 0 4px 20px -2px rgba(15, 23, 42, 0.06);
      --rec: #059669;
      --rec-bg: #ecfdf5;
      --des: #e11d48;
      --des-bg: #fff1f2;
      --res: #0284c7;
      --res-bg: #f0f9ff;
    }

    body[data-accent="azul"] {
      --primaria: #2563eb;
      --primaria-hover: #1d4ed8;
      --primaria-suave: #eff6ff;
      --primaria-borda: #bfdbfe;
    }

    body[data-accent="esmeralda"] {
      --primaria: #059669;
      --primaria-hover: #047857;
      --primaria-suave: #ecfdf5;
      --primaria-borda: #a7f3d0;
    }

    body[data-accent="indigo"] {
      --primaria: #4f46e5;
      --primaria-hover: #4338ca;
      --primaria-suave: #eef2ff;
      --primaria-borda: #c7d2fe;
    }

    body[data-accent="rosa"] {
      --primaria: #e11d48;
      --primaria-hover: #be123c;
      --primaria-suave: #fff1f2;
      --primaria-borda: #fecdd3;
    }

    body.dark {
      --fundo: #0b1120;
      --card: #111827;
      --texto: #f1f5f9;
      --subtexto: #94a3b8;
      --borda: #1e293b;
      --input-bg: #0f172a;
      --input-borda: #334155;
      --pill-bg: rgba(59, 130, 246, 0.16);
      --pill-texto: #93c5fd;
      --primaria-suave: rgba(20, 184, 166, 0.14);
      --primaria-borda: rgba(20, 184, 166, 0.35);
      --sombra: 0 4px 20px -2px rgba(0, 0, 0, 0.45);
      --rec: #34d399;
      --rec-bg: rgba(16, 185, 129, 0.15);
      --des: #fb7185;
      --des-bg: rgba(244, 63, 94, 0.15);
      --res: #38bdf8;
      --res-bg: rgba(14, 165, 233, 0.15);
    }

    body.dark[data-accent="azul"] {
      --primaria: #3b82f6;
      --primaria-hover: #60a5fa;
      --primaria-suave: rgba(59, 130, 246, 0.16);
      --primaria-borda: rgba(59, 130, 246, 0.35);
    }

    body.dark[data-accent="esmeralda"] {
      --primaria: #10b981;
      --primaria-hover: #34d399;
      --primaria-suave: rgba(16, 185, 129, 0.16);
      --primaria-borda: rgba(16, 185, 129, 0.35);
    }

    body.dark[data-accent="indigo"] {
      --primaria: #6366f1;
      --primaria-hover: #818cf8;
      --primaria-suave: rgba(99, 102, 241, 0.16);
      --primaria-borda: rgba(99, 102, 241, 0.35);
    }

    body.dark[data-accent="rosa"] {
      --primaria: #f43f5e;
      --primaria-hover: #fb7185;
      --primaria-suave: rgba(244, 63, 94, 0.16);
      --primaria-borda: rgba(244, 63, 94, 0.35);
    }

    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }

    body {
      font-family: "Inter", -apple-system, BlinkMacSystemFont, sans-serif;
      background: var(--fundo);
      color: var(--texto);
      margin: 0;
      padding: 24px 16px 56px;
      line-height: 1.45;
      transition: background 0.2s, color 0.2s;
      font-variant-numeric: tabular-nums;
      -webkit-font-smoothing: antialiased;
    }

    :focus-visible {
      outline: 2px solid var(--primaria);
      outline-offset: 2px;
    }

    .container {
      max-width: 1320px;
      margin: 0 auto;
    }

    /* Cabeçalho */
    header {
      background: var(--card);
      border: 1px solid var(--borda);
      border-radius: 14px;
      padding: 20px 24px;
      box-shadow: var(--sombra);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
      margin-bottom: 20px;
    }

    .badge-ano {
      display: inline-block;
      background: var(--primaria-suave);
      color: var(--primaria);
      border: 1px solid var(--primaria-borda);
      font-size: 0.72rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.6px;
      padding: 3px 10px;
      border-radius: 999px;
      margin-bottom: 6px;
    }

    header h1 {
      margin: 0;
      font-size: 1.35rem;
      font-weight: 700;
      letter-spacing: -0.02em;
    }

    header p {
      margin: 4px 0 0;
      font-size: 0.875rem;
      color: var(--subtexto);
    }

    .controles-topo {
      display: flex;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }

    .paleta-dots {
      display: flex;
      align-items: center;
      gap: 6px;
      background: var(--fundo);
      border: 1px solid var(--borda);
      padding: 6px 10px;
      border-radius: 999px;
    }

    .paleta-dots span {
      font-size: 0.72rem;
      font-weight: 600;
      color: var(--subtexto);
      margin-right: 2px;
    }

    .dot {
      width: 18px;
      height: 18px;
      border-radius: 50%;
      border: 2px solid transparent;
      cursor: pointer;
      padding: 0;
      transition: transform 0.15s;
    }

    .dot:hover { transform: scale(1.15); }
    .dot.active { border-color: var(--texto); transform: scale(1.15); }

    .acoes {
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
      align-items: center;
    }

    select.select-mes {
      width: auto;
      min-width: 155px;
      font-weight: 600;
      padding: 9px 12px;
      border-radius: 9px;
      border: 1px solid var(--primaria-borda);
      background: var(--primaria-suave);
      color: var(--primaria);
      cursor: pointer;
    }

    button.btn {
      cursor: pointer;
      border: 1px solid transparent;
      border-radius: 9px;
      padding: 9px 14px;
      font-family: inherit;
      font-size: 0.84rem;
      font-weight: 600;
      transition: all 0.15s ease;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
    }

    .btn-ghost {
      background: transparent;
      border-color: var(--borda);
      color: var(--texto);
    }
    .btn-ghost:hover {
      background: var(--fundo);
    }

    .btn-primario {
      background: var(--primaria);
      color: #ffffff;
    }
    .btn-primario:hover {
      background: var(--primaria-hover);
      transform: translateY(-1px);
    }

    /* Cards de Resumo (KPIs) */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(6, 1fr);
      gap: 12px;
      margin-bottom: 20px;
    }

    @media (max-width: 1100px) {
      .kpi-grid { grid-template-columns: repeat(3, 1fr); }
    }

    @media (max-width: 620px) {
      .kpi-grid { grid-template-columns: repeat(2, 1fr); }
    }

    @media (max-width: 420px) {
      .kpi-grid { grid-template-columns: 1fr; }
    }

    .kpi-card {
      background: var(--card);
      border: 1px solid var(--borda);
      border-radius: 14px;
      padding: 14px 16px;
      box-shadow: var(--sombra);
    }

    .kpi-card span {
      display: block;
      font-size: 0.72rem;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      color: var(--subtexto);
      margin-bottom: 5px;
    }

    .kpi-card strong {
      font-size: 1.24rem;
      font-weight: 700;
      letter-spacing: -0.02em;
    }

    .kpi-card.destaque {
      background: linear-gradient(135deg, var(--primaria), var(--primaria-hover));
      border-color: transparent;
      color: #ffffff;
    }

    .kpi-card.destaque span {
      color: rgba(255, 255, 255, 0.88);
    }

    .val-rec { color: var(--rec); }
    .val-des { color: var(--des); }
    .val-res { color: var(--res); }

    /* Grid de Análises */
    .grid-2 {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 16px;
      margin-bottom: 20px;
    }

    @media (max-width: 860px) {
      .grid-2 { grid-template-columns: 1fr; }
    }

    .card {
      background: var(--card);
      border: 1px solid var(--borda);
      border-radius: 14px;
      padding: 20px;
      box-shadow: var(--sombra);
      margin-bottom: 20px;
    }

    .grid-2 .card {
      margin-bottom: 0;
    }

    .card h2 {
      margin: 0 0 14px;
      font-size: 0.98rem;
      font-weight: 700;
      color: var(--texto);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }

    .tag-consulta {
      display: inline-block;
      background: var(--primaria-suave);
      color: var(--primaria);
      border: 1px solid var(--primaria-borda);
      font-size: 0.74rem;
      font-weight: 700;
      padding: 3px 10px;
      border-radius: 999px;
    }

    .sub-nota {
      font-size: 0.76rem;
      font-weight: 500;
      color: var(--subtexto);
    }

    /* Barras de progresso (Categorias e Metas) */
    .bar-item {
      margin: 11px 0;
    }

    .bar-item:first-child { margin-top: 0; }
    .bar-item:last-child { margin-bottom: 0; }

    .bar-top {
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      gap: 10px;
      font-size: 0.86rem;
      font-weight: 500;
    }

    .bar-top strong {
      font-weight: 700;
      font-size: 0.86rem;
    }

    .track {
      height: 8px;
      background: var(--fundo);
      border: 1px solid var(--borda);
      border-radius: 999px;
      overflow: hidden;
      margin-top: 5px;
    }

    .fill {
      height: 100%;
      border-radius: 999px;
      background: var(--primaria);
      transition: width 0.25s ease;
    }

    /* Donut Formas de Pagamento */
    .donut-wrap {
      display: flex;
      gap: 20px;
      align-items: center;
      flex-wrap: wrap;
    }

    .donut {
      width: 136px;
      height: 136px;
      border-radius: 50%;
      flex: none;
      position: relative;
      border: 1px solid var(--borda);
    }

    .donut::after {
      content: "";
      position: absolute;
      inset: 28px;
      background: var(--card);
      border-radius: 50%;
      border: 1px solid var(--borda);
    }

    .legend {
      flex: 1;
      min-width: 160px;
      display: flex;
      flex-direction: column;
      gap: 6px;
      font-size: 0.85rem;
    }

    .legend-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      padding: 4px 8px;
      border-radius: 8px;
      background: var(--fundo);
    }

    .legend-dot {
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 50%;
      margin-right: 8px;
    }

    /* Evolução Anual */
    .evo {
      display: flex;
      align-items: flex-end;
      gap: 8px;
      height: 175px;
      padding-top: 8px;
    }

    .evo .col {
      flex: 1;
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 6px;
      height: 100%;
      justify-content: flex-end;
    }

    .evo .pair {
      display: flex;
      gap: 3px;
      align-items: flex-end;
      height: 140px;
      width: 100%;
      justify-content: center;
    }

    .evo .b {
      width: 38%;
      max-width: 18px;
      border-radius: 5px 5px 0 0;
      min-height: 2px;
      transition: height 0.25s ease;
    }

    .evo small {
      font-size: 0.72rem;
      font-weight: 600;
      color: var(--subtexto);
    }

    /* Filtros */
    .filtros-grid {
      display: grid;
      grid-template-columns: 2fr 1fr 1.1fr 1.1fr auto;
      gap: 12px;
      align-items: end;
      margin-bottom: 16px;
    }

    @media (max-width: 960px) {
      .filtros-grid { grid-template-columns: repeat(2, 1fr); }
    }

    @media (max-width: 560px) {
      .filtros-grid { grid-template-columns: 1fr; }
    }

    .field label {
      display: block;
      font-size: 0.76rem;
      font-weight: 600;
      color: var(--subtexto);
      margin-bottom: 5px;
    }

    input[type="search"],
    select {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--input-borda);
      border-radius: 8px;
      font-family: inherit;
      font-size: 0.85rem;
      background: var(--input-bg);
      color: var(--texto);
      transition: border-color 0.15s, box-shadow 0.15s;
    }

    input:focus, select:focus {
      outline: none;
      border-color: var(--primaria);
      box-shadow: 0 0 0 3px var(--primaria-suave);
    }

    /* Tabela */
    .table-scroll {
      overflow-x: auto;
      border: 1px solid var(--borda);
      border-radius: 10px;
    }

    table.fin {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.85rem;
      min-width: 860px;
    }

    table.fin th {
      text-align: left;
      font-size: 0.72rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.45px;
      color: var(--subtexto);
      background: var(--fundo);
      padding: 11px 12px;
      border-bottom: 2px solid var(--borda);
      white-space: nowrap;
    }

    table.fin th.num, table.fin td.num { text-align: right; }

    table.fin td {
      padding: 10px 12px;
      border-bottom: 1px solid var(--borda);
      vertical-align: middle;
    }

    table.fin tbody tr:last-child td {
      border-bottom: none;
    }

    table.fin tbody tr:hover {
      background: var(--primaria-suave);
    }

    table.fin tfoot td {
      background: var(--fundo);
      font-weight: 700;
      padding: 11px 12px;
      border-top: 2px solid var(--borda);
    }

    .pill-tipo {
      display: inline-block;
      padding: 3px 10px;
      border-radius: 999px;
      font-size: 0.74rem;
      font-weight: 700;
    }

    .t-Receita { background: var(--rec-bg); color: var(--rec); }
    .t-Despesa { background: var(--des-bg); color: var(--des); }
    .t-Reserva { background: var(--res-bg); color: var(--res); }

    .pill-ess {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 0.74rem;
      font-weight: 600;
      background: var(--fundo);
      border: 1px solid var(--borda);
      color: var(--subtexto);
    }

    .empty {
      color: var(--subtexto);
      font-size: 0.86rem;
      padding: 14px 4px;
      text-align: center;
    }

    .nota-rodape {
      text-align: center;
      font-size: 0.78rem;
      color: var(--subtexto);
      line-height: 1.6;
      margin-top: 8px;
      padding: 0 12px;
    }

    @media print {
      body { background: #ffffff !important; color: #000000 !important; padding: 0; }
      .controles-topo, .filtros-grid { display: none !important; }
      .card, .kpi-card, header { box-shadow: none; border: 1px solid #cbd5e1; break-inside: avoid; }
      .table-scroll { border: none; }
    }
  </style>
</head>
<body data-accent="teal">
  <div class="container">
    <header>
      <div>
        <span class="badge-ano" id="badgePeriodo">Controle Financeiro · 2026</span>
        <h1 id="titulo">Organização Financeira Pessoal</h1>
        <p id="subtitulo">Painel consolidado da planilha · Atualizado em —</p>
      </div>

      <div class="controles-topo">
        <div class="paleta-dots" title="Escolha a cor do tema">
          <span>Cor:</span>
          <button type="button" class="dot active" style="background:#0d9488;" data-cor="teal" aria-label="Verde-azulado"></button>
          <button type="button" class="dot" style="background:#2563eb;" data-cor="azul" aria-label="Azul"></button>
          <button type="button" class="dot" style="background:#059669;" data-cor="esmeralda" aria-label="Esmeralda"></button>
          <button type="button" class="dot" style="background:#4f46e5;" data-cor="indigo" aria-label="Índigo"></button>
          <button type="button" class="dot" style="background:#e11d48;" data-cor="rosa" aria-label="Rosa"></button>
        </div>

        <div class="acoes">
          <select id="mes" class="select-mes" aria-label="Mês de referência"></select>
          <button type="button" class="btn btn-ghost" id="btnTema">Modo Escuro</button>
          <button type="button" class="btn btn-ghost" id="btnExportar">Exportar CSV</button>
          <button type="button" class="btn btn-primario" onclick="window.print()">Imprimir / PDF</button>
        </div>
      </div>
    </header>

    <!-- KPIs DO TOPO -->
    <div class="kpi-grid" id="kpis"></div>

    <!-- DESPESAS POR CATEGORIA E FORMA DE PAGAMENTO -->
    <div class="grid-2">
      <section class="card">
        <h2>
          <span>Despesas por Categoria</span>
          <span class="sub-nota" id="orcNota"></span>
        </h2>
        <div id="catDes"></div>
      </section>

      <section class="card">
        <h2>
          <span>Despesas por Forma de Pagamento</span>
          <span class="sub-nota" id="formaNota"></span>
        </h2>
        <div id="forma"></div>
      </section>
    </div>

    <!-- RECEITAS POR CATEGORIA E METAS -->
    <div class="grid-2">
      <section class="card">
        <h2><span>Receitas por Categoria</span></h2>
        <div id="catRec"></div>
      </section>

      <section class="card">
        <h2><span>Acompanhamento de Metas</span></h2>
        <div id="metas"></div>
      </section>
    </div>

    <!-- EVOLUÇÃO NO ANO -->
    <section class="card">
      <h2>
        <span>Evolução Mensal no Ano</span>
        <span class="sub-nota">
          <strong class="val-rec">■</strong> Receitas &nbsp;·&nbsp;
          <strong class="val-des">■</strong> Despesas
        </span>
      </h2>
      <div class="evo" id="evo"></div>
    </section>

    <!-- TABELA DE LANÇAMENTOS -->
    <section class="card">
      <h2>
        <span>Lançamentos do Período</span>
        <span class="tag-consulta" id="badgeLinhas">0 lançamentos</span>
      </h2>

      <div class="filtros-grid">
        <div class="field">
          <label for="busca">Buscar por Descrição / Categoria / Conta / Observação</label>
          <input type="search" id="busca" placeholder="Ex.: Mercado, Salário, Cartão, PIX..." autocomplete="off" />
        </div>
        <div class="field">
          <label for="ftipo">Tipo</label>
          <select id="ftipo">
            <option value="">Todos</option>
            <option value="Receita">Receita</option>
            <option value="Despesa">Despesa</option>
            <option value="Reserva">Reserva</option>
          </select>
        </div>
        <div class="field">
          <label for="fcat">Categoria</label>
          <select id="fcat">
            <option value="">Todas</option>
          </select>
        </div>
        <div class="field">
          <label for="fforma">Forma de Pagamento</label>
          <select id="fforma">
            <option value="">Todas</option>
          </select>
        </div>
        <div>
          <button type="button" class="btn btn-ghost" style="height: 35px; width: 100%;" id="btnLimparFiltro">Limpar</button>
        </div>
      </div>

      <div class="table-scroll">
        <table class="fin">
          <thead>
            <tr>
              <th style="width: 105px;">Data</th>
              <th style="width: 105px;">Tipo</th>
              <th>Categoria</th>
              <th>Descrição</th>
              <th>Pagamento</th>
              <th>Essencial?</th>
              <th>Conta / Cartão</th>
              <th class="num" style="width: 135px;">Valor (R$)</th>
            </tr>
          </thead>
          <tbody id="tbody"></tbody>
          <tfoot id="tfoot"></tfoot>
        </table>
      </div>
      <div class="empty" id="vazio" hidden>Nenhum lançamento encontrado para os filtros selecionados.</div>
    </section>

    <p class="nota-rodape">
      Painel gerado automaticamente a partir da planilha Excel em <b id="rodape"></b>.
      Para atualizar os números, edite a planilha e execute novamente <code>python gerar_site.py</code>.
    </p>
  </div>

  <script>
    (function () {
      const DATA = __DADOS__;
      const CORES = ["#0d9488", "#2563eb", "#059669", "#f59e0b", "#e11d48", "#8b5cf6", "#0284c7", "#f97316", "#64748b", "#ec4899"];
      const brl = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });
      const $ = id => document.getElementById(id);
      const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
      const soma = (arr, f = x => x.valor) => arr.reduce((a, x) => a + f(x), 0);

      /* ---------- Tema e Paleta ---------- */
      const body = document.body;
      const temaSalvo = localStorage.getItem("tema-pessoal-fin");
      const corSalva = localStorage.getItem("cor-pessoal-fin");
      const prefEscuro = window.matchMedia("(prefers-color-scheme: dark)").matches;

      if (temaSalvo === "dark" || (!temaSalvo && prefEscuro)) body.classList.add("dark");
      if (corSalva) {
        body.setAttribute("data-accent", corSalva);
        document.querySelectorAll(".dot").forEach(d => d.classList.toggle("active", d.dataset.cor === corSalva));
      }

      const btnTema = $("btnTema");
      function syncTemaLabel() {
        btnTema.textContent = body.classList.contains("dark") ? "Modo Claro" : "Modo Escuro";
      }
      syncTemaLabel();

      btnTema.addEventListener("click", () => {
        body.classList.toggle("dark");
        localStorage.setItem("tema-pessoal-fin", body.classList.contains("dark") ? "dark" : "light");
        syncTemaLabel();
      });

      document.querySelectorAll(".dot").forEach(dot => {
        dot.addEventListener("click", () => {
          const cor = dot.dataset.cor;
          body.setAttribute("data-accent", cor);
          localStorage.setItem("cor-pessoal-fin", cor);
          document.querySelectorAll(".dot").forEach(d => d.classList.remove("active"));
          dot.classList.add("active");
        });
      });

      /* ---------- Inicialização de Cabeçalho e Seletores ---------- */
      $("titulo").textContent = DATA.titulo;
      $("subtitulo").textContent = `Dashboard financeiro consolidado · Atualizado em ${DATA.geradoEm}`;
      $("rodape").textContent = DATA.geradoEm;
      document.title = DATA.titulo;

      $("mes").innerHTML = DATA.meses.map((m, i) => `<option value="${i}">${m}</option>`).join("") + '<option value="all">Ano Todo</option>';
      $("mes").value = String(DATA.mesPadrao);

      const categoriasUnicas = [...new Set(DATA.lancamentos.map(x => x.categoria).filter(Boolean))].sort();
      $("fcat").innerHTML = '<option value="">Todas</option>' + categoriasUnicas.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join("");

      const formasUnicas = [...new Set(DATA.lancamentos.map(x => x.forma).filter(Boolean))].sort();
      $("fforma").innerHTML = '<option value="">Todas</option>' + formasUnicas.map(f => `<option value="${esc(f)}">${esc(f)}</option>`).join("");

      function agrupa(arr, campo) {
        const m = {};
        arr.forEach(x => {
          const k = x[campo] || "Outros";
          m[k] = (m[k] || 0) + x.valor;
        });
        return Object.entries(m).sort((a, b) => b[1] - a[1]);
      }

      function barras(pares, cor, orc) {
        if (!pares.length) return '<div class="empty">Sem registros neste período.</div>';
        const max = Math.max(...pares.map(p => p[1]), ...pares.map(p => (orc && orc[p[0]]) || 0), 1);
        return pares.map(([k, v]) => {
          const plan = orc && orc[k];
          const estourou = plan && v > plan;
          return `
            <div class="bar-item">
              <div class="bar-top">
                <span>${esc(k)}</span>
                <strong class="${estourou ? "val-des" : ""}">
                  ${brl.format(v)}${plan ? ` <span class="sub-nota">/ ${brl.format(plan)}</span>` : ""}
                </strong>
              </div>
              <div class="track">
                <div class="fill" style="width:${Math.min((v / max) * 100, 100)}%;background:${estourou ? "var(--des)" : cor}"></div>
              </div>
            </div>
          `;
        }).join("");
      }

      let lancamentosFiltradosAtuais = [];

      function render() {
        const sel = $("mes").value;
        const all = sel === "all";
        $("badgePeriodo").textContent = all ? "Consolidado Anual · 2026" : `Referência · ${DATA.meses[+sel]}/2026`;

        const L = all ? DATA.lancamentos : DATA.lancamentos.filter(x => x.mes === +sel);
        const rec = L.filter(x => x.tipo === "Receita");
        const des = L.filter(x => x.tipo === "Despesa");
        const res = L.filter(x => x.tipo === "Reserva");

        const tR = soma(rec);
        const tD = soma(des);
        const tS = soma(res);
        const saldo = tR - tD - tS;
        const deb = soma(des.filter(x => x.forma === "Débito"));
        const cre = soma(des.filter(x => x.forma === "Crédito"));

        const kpis = [
          { label: "Saldo do Período", val: saldo, destaque: true, cls: "" },
          { label: "Total de Receitas", val: tR, destaque: false, cls: "val-rec" },
          { label: "Total de Despesas", val: tD, destaque: false, cls: "val-des" },
          { label: "Reservas / Metas", val: tS, destaque: false, cls: "val-res" },
          { label: "Uso no Débito", val: deb, destaque: false, cls: "" },
          { label: "Uso no Crédito", val: cre, destaque: false, cls: "" }
        ];

        $("kpis").innerHTML = kpis.map(k => `
          <div class="kpi-card ${k.destaque ? "destaque" : ""}">
            <span>${k.label}</span>
            <strong class="${k.cls}">${brl.format(k.val)}</strong>
          </div>
        `).join("");

        const orc = all ? null : DATA.orcamento;
        $("orcNota").textContent = orc ? "Realizado / Planejado" : "Consolidado anual";
        $("catDes").innerHTML = barras(agrupa(des, "categoria"), "var(--des)", orc);
        $("catRec").innerHTML = barras(agrupa(rec, "categoria"), "var(--rec)", null);

        const f = agrupa(des, "forma");
        const totF = soma(f, x => x[1]);
        $("formaNota").textContent = totF > 0 ? brl.format(totF) : "";
        if (!f.length) {
          $("forma").innerHTML = '<div class="empty">Sem despesas registradas neste período.</div>';
        } else {
          let acc = 0;
          const fatias = f.map(([k, v], i) => {
            const ini = (acc / totF) * 100;
            acc += v;
            const fim = (acc / totF) * 100;
            return `${CORES[i % CORES.length]} ${ini}% ${fim}%`;
          });
          $("forma").innerHTML = `
            <div class="donut-wrap">
              <div class="donut" style="background:conic-gradient(${fatias.join(",")})"></div>
              <div class="legend">
                ${f.map(([k, v], i) => `
                  <div class="legend-row">
                    <span><span class="legend-dot" style="background:${CORES[i % CORES.length]}"></span>${esc(k)}</span>
                    <strong>${brl.format(v)}</strong>
                  </div>
                `).join("")}
              </div>
            </div>
          `;
        }

        $("metas").innerHTML = DATA.metas.length
          ? DATA.metas.map(m => {
              const p = m.objetivo ? Math.min((m.guardado / m.objetivo) * 100, 100) : 0;
              return `
                <div class="bar-item">
                  <div class="bar-top">
                    <span>${esc(m.nome)}</span>
                    <strong>${brl.format(m.guardado)} <span class="sub-nota">/ ${brl.format(m.objetivo)} · ${p.toFixed(0)}%</span></strong>
                  </div>
                  <div class="track">
                    <div class="fill" style="width:${p}%;background:var(--res)"></div>
                  </div>
                </div>
              `;
            }).join("")
          : '<div class="empty">Nenhuma meta cadastrada na aba Metas.</div>';

        filtraTabela(L);
      }

      function evolucao() {
        const r = DATA.meses.map((_, i) => soma(DATA.lancamentos.filter(x => x.mes === i && x.tipo === "Receita")));
        const d = DATA.meses.map((_, i) => soma(DATA.lancamentos.filter(x => x.mes === i && x.tipo === "Despesa")));
        const max = Math.max(...r, ...d, 1);
        $("evo").innerHTML = DATA.meses.map((m, i) => `
          <div class="col">
            <div class="pair">
              <div class="b" title="${m} — Receitas: ${brl.format(r[i])}" style="height:${(r[i] / max) * 100}%;background:var(--rec)"></div>
              <div class="b" title="${m} — Despesas: ${brl.format(d[i])}" style="height:${(d[i] / max) * 100}%;background:var(--des)"></div>
            </div>
            <small>${m.slice(0, 3)}</small>
          </div>
        `).join("");
      }

      function filtraTabela(base) {
        if (!base) {
          const s = $("mes").value;
          base = s === "all" ? DATA.lancamentos : DATA.lancamentos.filter(x => x.mes === +s);
        }
        const q = $("busca").value.trim().toLowerCase();
        const t = $("ftipo").value;
        const c = $("fcat").value;
        const fm = $("fforma").value;

        const rows = base.filter(x =>
          (!t || x.tipo === t) &&
          (!c || x.categoria === c) &&
          (!fm || x.forma === fm) &&
          (!q || [x.data, x.descricao, x.categoria, x.conta, x.forma, x.obs].join(" ").toLowerCase().includes(q))
        );

        lancamentosFiltradosAtuais = rows;
        $("badgeLinhas").textContent = `${rows.length} ${rows.length === 1 ? "lançamento" : "lançamentos"}`;

        $("tbody").innerHTML = rows.map(x => `
          <tr>
            <td>${esc(x.data || "—")}</td>
            <td><span class="pill-tipo t-${esc(x.tipo)}">${esc(x.tipo)}</span></td>
            <td><strong>${esc(x.categoria)}</strong></td>
            <td>${esc(x.descricao || "—")}</td>
            <td>${esc(x.forma)}</td>
            <td>${x.essencial ? `<span class="pill-ess">${esc(x.essencial)}</span>` : "—"}</td>
            <td>${esc(x.conta || "—")}</td>
            <td class="num"><strong>${brl.format(x.valor)}</strong></td>
          </tr>
        `).join("");

        const totalFiltrado = rows.reduce((acc, x) => acc + (x.tipo === "Receita" ? x.valor : -x.valor), 0);
        const somaBruta = soma(rows);
        $("tfoot").innerHTML = rows.length
          ? `<tr>
              <td colspan="7">TOTAL DOS LANÇAMENTOS EXIBIDOS (${rows.length}) · <span class="sub-nota">Saldo líquido filtrado: ${brl.format(totalFiltrado)}</span></td>
              <td class="num">${brl.format(somaBruta)}</td>
            </tr>`
          : "";

        $("vazio").hidden = rows.length > 0;
      }

      $("mes").addEventListener("change", render);
      $("busca").addEventListener("input", () => filtraTabela());
      $("ftipo").addEventListener("change", () => filtraTabela());
      $("fcat").addEventListener("change", () => filtraTabela());
      $("fforma").addEventListener("change", () => filtraTabela());

      $("btnLimparFiltro").addEventListener("click", () => {
        $("busca").value = "";
        $("ftipo").value = "";
        $("fcat").value = "";
        $("fforma").value = "";
        filtraTabela();
      });

      $("btnExportar").addEventListener("click", () => {
        const cabecalho = ["Mês", "Data", "Tipo", "Categoria", "Descrição", "Forma de Pagamento", "Essencial", "Conta/Cartão", "Observações", "Valor (R$)"];
        const linhasCsv = lancamentosFiltradosAtuais.map(x => [
          DATA.meses[x.mes] || "",
          x.data,
          x.tipo,
          x.categoria,
          x.descricao,
          x.forma,
          x.essencial,
          x.conta,
          x.obs,
          x.valor.toFixed(2).replace(".", ",")
        ].map(v => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";"));

        const csv = "\uFEFF" + [cabecalho.join(";"), ...linhasCsv].join("\n");
        const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "controle-financeiro-pessoal.csv";
        a.click();
        URL.revokeObjectURL(url);
      });

      evolucao();
      render();
    })();
  </script>
</body>
</html>
"""


def main():
    ap = argparse.ArgumentParser(description="Gera um site a partir da planilha financeira.")
    ap.add_argument("planilha", nargs="?", default=ARQUIVO_PADRAO)
    ap.add_argument("-o", "--saida", default=".", help="pasta de saída (padrão: atual)")
    args = ap.parse_args()

    if not os.path.exists(args.planilha):
        sys.exit(f"Arquivo não encontrado: {args.planilha}")

    dados = ler_planilha(args.planilha)
    os.makedirs(args.saida, exist_ok=True)
    destino = os.path.join(args.saida, "index.html")
    json_dados = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    with open(destino, "w", encoding="utf-8") as f:
        f.write(HTML.replace("__DADOS__", json_dados))

    print(f"Site gerado: {destino}")
    print(f"{len(dados['lancamentos'])} lançamentos lidos, {len(dados['metas'])} metas.")
    if not dados["lancamentos"]:
        print("Obs.: nenhum lançamento encontrado (abas mensais vazias a partir da linha 9).")


if __name__ == "__main__":
    main()