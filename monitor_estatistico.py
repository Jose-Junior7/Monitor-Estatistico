#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Monitor Estatístico  v6.0
-------------------------
Acompanhe os números da sua empresa, importe planilhas e gere relatórios (Excel, Power BI, Word, HTML).
Pensado para quem NÃO entende de estatística: tudo é explicado em português simples.
Python + Tkinter, SEM dependências externas (só a biblioteca padrão).

  * Painel com resumo em uma frase, metas, alertas e "o que os números dizem"
  * Gráficos com leitura em português, estimativa dos próximos pontos e comparativo de períodos
  * Planilhas: importa CSV / TXT / JSON / XLSX (ou cola do Excel), limpa, agrupa e vira indicador
  * Alertas com sensibilidade ajustável, aviso de dados parados e cópia de segurança diária
  * Relatórios: Excel nativo, pacote Power BI, Word, HTML interativo, JSON e CSV
  * Ajuda embutida: guia rápido, glossário e dicas ao passar o mouse

Rodar:  python monitor_estatistico.py
Dados guardados em ~/.monitor_estatistico (compatível com as versões anteriores).
"""
import csv
import hashlib
import hmac
import io
import json
import math
import os
import random
import re
import sqlite3
import statistics
import subprocess
import sys
import tkinter as tk
import webbrowser
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import date, datetime, timedelta
from html import escape
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# ----------------------------------------------------------------------------
# Configuração / temas
# ----------------------------------------------------------------------------
APP_NAME = "Monitor Estatístico"
VERSION = "6.0"
ICON_PNG = "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAACiUlEQVR42u1bsU7DMBC9P2Bi6xfwEyx8AsydkVi6VsAGG1moYELslVBZGWBiQgghsSCQEKKVEBOMbMZXJVDaXBzHPiexfdJJUeI4vnfPd2crBiBkaeuyI7UndShVtFSHqQ0d0BH5QtJioylNyhiOXh97aHymY5INARhfDEIgxv+CEMKcLxcTUuqLQLUDaZoIFYAetDzPG9cJELDxU40A1PHRtZ1DMTheF6PT1aniNd4LAgA0VlxAruIzrwHoJ5uk8ZliG28BUBmfqZcAdPd3SwOAbSMAvgHQP9orDQC29QqAle1rMXl/Lg0AtsV3vAFgcPUmpvLYUwOAbaTgO14AgJ78J/cbtPH4bEZcsACceX9WXhMxOV/+ozxey3vz4oIF4NT7qYzuPhba4r084WYBOPc+YRQFFjcLwLX3iwzSAazxAFDGrB3c0qtE+cw1C9gAmHx+Lxhy8/KlfA/bzAv21SoA+mdP2t5XsQD7bA0Apl6syp5GAGDDgyYMqh0AKp9r7x2UrB8aBYDNXO4qJUJdhY9LMJ0AQA3YJHjlBVPbLIAmpL46UyLUXfjUXRgBp/e7Jw/me4myD04WgJXtrhzv2/QS1b+NWABckd/mPKUYZiMjAEfVx1G2UhnBtDoE29TkKlkpsE2nGtguebkWLUUsMCmRwWZk5t69oYotk4wDtoIe55q9TECsGhRBZw5SFORaqelOv2wK6sQgUBmNH6OCnYstK90APDsmHLsKDNCNulwFia0CTDcrQRWazVO/Ti07Rm0AioJd26QoOEKVlNM2KZqioJpniB4qR3XH9hueHGs2blV8ij9KRgAiABGA4H+XD/7ARNhHZoI/NBWPzcWDk/HobDw8HfLx+R80hDLNTu3FrQAAAABJRU5ErkJggg=="
APP_DIR = os.path.join(os.path.expanduser("~"), ".monitor_estatistico")
os.makedirs(APP_DIR, exist_ok=True)
DB_PATH = os.path.join(APP_DIR, "dados.db")
SESSION_PATH = os.path.join(APP_DIR, "sessao.json")
PREFS_PATH = os.path.join(APP_DIR, "preferencias.json")
MAX_ROWS = 100_000

FF = "Segoe UI" if sys.platform.startswith("win") else (
    "Helvetica Neue" if sys.platform == "darwin" else "DejaVu Sans")

THEMES = {
    "claro": {
        "bg": "#f3f2f1", "panel": "#ffffff", "card": "#ffffff", "input": "#faf9f8",
        "border": "#e1dfdd", "text": "#201f1e", "muted": "#605e5c",
        "accent": "#0f6cbd", "accent_hv": "#115ea3", "on_accent": "#ffffff",
        "sel": "#deecf9", "sel_fg": "#201f1e", "hero": "#1b2838", "violet": "#5c2d91",
        "ok": "#107c10", "warn": "#b58900", "high": "#d83b01", "crit": "#c50f1f",
        "band": "#e8f1fb", "dg": ("#fde7e9", "#a4262c", "#f1bbbc"),
        "okb": ("#dff6dd", "#0e700e", "#bdd6ba"),
        "bar": "#1b2838", "bar_fg": "#9fb0c3", "bar_on": "#ffffff", "bar_line": "#6cb8f6"},
    "escuro": {
        "bg": "#1b1a19", "panel": "#252423", "card": "#292827", "input": "#323130",
        "border": "#3b3a39", "text": "#f3f2f1", "muted": "#a19f9d",
        "accent": "#479ef5", "accent_hv": "#6cb8f6", "on_accent": "#0b1b2b",
        "sel": "#0e3a63", "sel_fg": "#ffffff", "hero": "#11171e", "violet": "#b49ddb",
        "ok": "#92c353", "warn": "#f7c948", "high": "#ff8c5a", "crit": "#f1707b",
        "band": "#1d3550", "dg": ("#442726", "#fdd3d4", "#6e2b2d"),
        "okb": ("#1e3a1e", "#bfe3bd", "#2e5a2e"),
        "bar": "#11171e", "bar_fg": "#8fa3b8", "bar_on": "#ffffff", "bar_line": "#479ef5"},
}
C = {}
SEV_COLOR = {}
SEV_WEIGHT = {"crítico": 10, "alto": 5, "atenção": 2}


def apply_theme(name):
    C.clear()
    C.update(THEMES.get(name, THEMES["claro"]))
    SEV_COLOR.update({"crítico": C["crit"], "alto": C["high"], "atenção": C["warn"]})
    Btn.STY = {"primary": (C["accent"], C["on_accent"], C["accent_hv"]),
               "ghost": (C["input"], C["text"], C["border"]),
               "danger": C["dg"], "ok": C["okb"]}


def load_theme():
    return load_prefs().get("tema", "claro")


SETORES = ["Varejo", "Indústria", "Tecnologia", "Saúde", "Educação", "Finanças",
           "Logística", "Agronegócio", "Serviços", "Energia", "Outro"]
PORTES = ["MEI", "Microempresa", "Pequena", "Média", "Grande"]
CATEGORIAS = ["Financeiro", "Vendas", "Marketing", "Operações", "Clientes", "Pessoas",
              "Qualidade", "TI", "Importado", "Outro"]
SENTIDOS = {"maior": "Maior é melhor", "menor": "Menor é melhor", "neutro": "Neutro"}
TIPO_NOME = {"num": "Número", "data": "Data", "cat": "Texto"}
TIPO_INV = {v: k for k, v in TIPO_NOME.items()}

# (nome, unidade, categoria, sentido)
SETOR_KPIS = {
    "Varejo": [("Faturamento diário", "R$", "Financeiro", "maior"), ("Ticket médio", "R$", "Vendas", "maior"),
               ("Nº de vendas", "un", "Vendas", "maior"), ("Taxa de devolução", "%", "Qualidade", "menor"),
               ("Ruptura de estoque", "%", "Operações", "menor")],
    "Serviços": [("Faturamento", "R$", "Financeiro", "maior"), ("Novos clientes", "un", "Clientes", "maior"),
                 ("NPS", "pts", "Clientes", "maior"), ("Tempo de atendimento", "min", "Operações", "menor"),
                 ("Taxa de cancelamento", "%", "Clientes", "menor")],
    "Tecnologia": [("Receita recorrente (MRR)", "R$", "Financeiro", "maior"), ("Churn mensal", "%", "Clientes", "menor"),
                   ("Tempo de resposta", "ms", "TI", "menor"), ("Disponibilidade (uptime)", "%", "TI", "maior"),
                   ("Chamados abertos", "un", "Operações", "menor")],
    "Indústria": [("Produção diária", "un", "Operações", "maior"), ("Refugo", "%", "Qualidade", "menor"),
                  ("OEE", "%", "Operações", "maior"), ("Paradas de máquina", "h", "Operações", "menor"),
                  ("Custo por unidade", "R$", "Financeiro", "menor")],
    "Saúde": [("Atendimentos", "un", "Operações", "maior"), ("Faltas de pacientes", "%", "Clientes", "menor"),
              ("Tempo de espera", "min", "Clientes", "menor"), ("Satisfação", "pts", "Clientes", "maior"),
              ("Faturamento", "R$", "Financeiro", "maior")],
    "Outro": [("Faturamento", "R$", "Financeiro", "maior"), ("Despesas", "R$", "Financeiro", "menor"),
              ("Novos clientes", "un", "Clientes", "maior"), ("Satisfação do cliente", "pts", "Clientes", "maior"),
              ("Prazo de entrega", "dias", "Operações", "menor")],
}
DEMO = {"Vendas diárias": (55, "maior", "Vendas"), "Tempo de resposta": (200, "menor", "TI"),
        "Taxa de erros": (1.0, "menor", "Qualidade")}


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def fmt(x, d=2):
    """Formata número no padrão brasileiro (1.234,56)."""
    if x is None:
        return "—"
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_float(s):
    s = (s or "").strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):          # 1.234,56 (padrão brasileiro)
            s = s.replace(".", "").replace(",", ".")
        else:                                    # 1,234.56 (padrão americano)
            s = s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif s.count(",") > 1:
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    return float(s)


def parse_num_loose(s):
    """Número tolerante: 'R$ 1.234,56', '12%', '(300)' -> float. Vazio -> None."""
    s = re.sub(r"(?i)r\$|us\$|\$|%|\u00a0", "", s or "")
    s = re.sub(r"\s", "", s)
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    return parse_float(s)


def _is_num(c):
    try:
        return parse_num_loose(c) is not None
    except ValueError:
        return False


DATE_FORMATS = ["%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%d/%m/%y",
                "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S",
                "%d-%m-%Y", "%Y/%m/%d", "%Y-%m", "%m/%Y"]


def try_date(s):
    s = (s or "").strip()
    if not s:
        return None
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(s, f)
        except ValueError:
            pass
    return None


def parse_date(s):
    s = (s or "").strip()
    if not s:
        return datetime.now().replace(second=0, microsecond=0)
    d = try_date(s)
    if d is None:
        raise ValueError("Data inválida. Use dd/mm/aaaa ou aaaa-mm-dd.")
    return d


def ts_str(dt):
    return dt.strftime("%Y-%m-%d %H:%M")


def ts_show(ts):
    try:
        return datetime.strptime(ts, "%Y-%m-%d %H:%M").strftime("%d/%m/%y %H:%M")
    except (ValueError, TypeError):
        return ts or ""


# ----------------------------------------------------------------------------
# Estatística e indicadores de negócio
# ----------------------------------------------------------------------------
def quartiles(v):
    return statistics.quantiles(v, n=4, method="inclusive") if len(v) >= 2 else [v[0]] * 3


def slope(v):
    n = len(v)
    if n < 2:
        return 0.0
    mx, my = (n - 1) / 2, sum(v) / n
    den = sum((i - mx) ** 2 for i in range(n))
    return sum((i - mx) * (y - my) for i, y in enumerate(v)) / den if den else 0.0


def forecast(v, h=7):
    """Projeção linear simples dos próximos h pontos (últimos 30 pontos)."""
    k = min(len(v), 30)
    if k < 3:
        return []
    w = v[-k:]
    b, mx, my = slope(w), (k - 1) / 2, sum(w) / k
    return [my + b * (k - 1 + i - mx) for i in range(1, h + 1)]


def pearson(a, b):
    n = min(len(a), len(b))
    if n < 3:
        return None
    a, b = a[-n:], b[-n:]
    ma, mb = sum(a) / n, sum(b) / n
    sa = math.sqrt(sum((x - ma) ** 2 for x in a))
    sb = math.sqrt(sum((y - mb) ** 2 for y in b))
    if sa == 0 or sb == 0:
        return None
    return sum((x - ma) * (y - mb) for x, y in zip(a, b)) / (sa * sb)


def pearson_pairs(a, b):
    pr = [(x, y) for x, y in zip(a, b) if x is not None and y is not None]
    return pearson([p[0] for p in pr], [p[1] for p in pr])


def forca(r):
    f = abs(r)
    return "muito forte" if f >= .8 else "forte" if f >= .6 else "moderada" if f >= .4 else "fraca"


def describe(v):
    n = len(v)
    if n == 0:
        return None
    mu = statistics.fmean(v)
    sd = statistics.stdev(v) if n > 1 else 0.0
    q1, q2, q3 = quartiles(v)
    m2 = sum((x - mu) ** 2 for x in v) / n
    m3 = sum((x - mu) ** 3 for x in v) / n
    return {"n": n, "media": mu, "mediana": q2, "dp": sd, "cv": (sd / abs(mu) * 100) if mu else 0.0,
            "min": min(v), "max": max(v), "q1": q1, "q3": q3, "iqr": q3 - q1,
            "assim": m3 / m2 ** 1.5 if m2 > 0 else 0.0, "tend": slope(v), "ultimo": v[-1]}


# ----------------------------------------------------------------------------
# Preferências, leitura de texto e alertas em linguagem simples
# ----------------------------------------------------------------------------
SENS = {"Baixa": (2.5, 3.5), "Média": (2.0, 3.0), "Alta": (1.5, 2.5)}
SENS_NOW = ["Média"]   # sensibilidade dos avisos de "fora do normal" (lista para poder mudar em execução)
ALERT_WINDOW = 90      # só gera alertas para as últimas N medições (evita enxurrada em históricos longos)


def load_prefs():
    try:
        with open(PREFS_PATH, encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_prefs(**kw):
    d = load_prefs()
    d.update(kw)
    try:
        with open(PREFS_PATH, "w", encoding="utf-8") as f:
            json.dump(d, f)
    except OSError:
        pass


def read_text(path):
    """Lê um arquivo de texto tentando UTF-8, Windows-1252 e Latin-1."""
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def detect(vals, lmin, lmax):
    """Retorna lista de (indice, tipo, severidade, mensagem em português simples)."""
    out, n = [], len(vals)
    if n == 0:
        return out
    zw, zh = SENS[SENS_NOW[0]]
    mu = statistics.fmean(vals)
    sd = statistics.stdev(vals) if n > 1 else 0.0
    for i in range(max(0, n - ALERT_WINDOW), n):
        x = vals[i]
        if lmax is not None and x > lmax:
            out.append((i, "Limite", "crítico", f"{fmt(x)} passou do limite máximo que você definiu ({fmt(lmax)})"))
        elif lmin is not None and x < lmin:
            out.append((i, "Limite", "crítico", f"{fmt(x)} ficou abaixo do limite mínimo que você definiu ({fmt(lmin)})"))
        if n >= 8 and sd > 0:
            z = (x - mu) / sd
            if abs(z) >= zw:
                lado = "acima" if x > mu else "abaixo"
                faixa = f"o normal fica entre {fmt(mu - 2 * sd)} e {fmt(mu + 2 * sd)}"
                if abs(z) >= zh:
                    out.append((i, "Fora do normal", "alto", f"{fmt(x)} está muito {lado} do normal ({faixa})"))
                else:
                    out.append((i, "Fora do normal", "atenção", f"{fmt(x)} está {lado} do normal ({faixa})"))
    if n >= 8 and sd > 0:
        k = min(12, n)
        change = slope(vals[-k:]) * (k - 1)
        if abs(change) >= 1.5 * sd:
            out.append((n - 1, "Tendência", "atenção",
                        f"{'Subida' if change > 0 else 'Queda'} contínua nas últimas {k} medições ({fmt(change)} no total)"))
        last = vals[-7:]
        if len(last) == 7 and (all(x > mu for x in last) or all(x < mu for x in last)):
            lado = "acima" if last[-1] > mu else "abaixo"
            out.append((n - 1, "Sequência", "atenção", f"As últimas 7 medições ficaram todas {lado} da média"))
    return out[-200:]


def relacao_txt(r):
    f = abs(r)
    if f < 0.2:
        return "Quase nenhuma relação entre as duas"
    forca_ = "muito forte" if f >= .8 else "forte" if f >= .6 else "moderada" if f >= .4 else "fraca"
    return f"Relação {forca_}: " + ("quando uma sobe, a outra tende a subir" if r > 0 else "quando uma sobe, a outra tende a cair")


def explain_series(s, v, fc=None, comparativo=""):
    """Frases curtas, em português simples, sobre um indicador. Retorna [(nivel, frase)]."""
    un = f" {s['unidade']}" if s["unidade"] else ""
    if not v:
        return [("info", "Ainda não há medições neste indicador. Lance valores em Indicadores > + Medição ou "
                         "importe uma planilha em Planilhas.")]
    d = describe(v)
    out = [("n", f"O valor mais recente é {fmt(v[-1])}{un}.")]
    if d["n"] >= 8 and d["dp"] > 0:
        lo, hi = d["media"] - 2 * d["dp"], d["media"] + 2 * d["dp"]
        out.append(("n", f"Normalmente ele fica entre {fmt(lo)} e {fmt(hi)} (média de {fmt(d['media'])}). "
                         "Essa é a faixa normal."))
        if v[-1] > hi:
            out.append(("warn", "O último valor está ACIMA da faixa normal."))
        elif v[-1] < lo:
            out.append(("warn", "O último valor está ABAIXO da faixa normal."))
        else:
            out.append(("ok", "O último valor está dentro da faixa normal."))
    elif d["n"] < 8:
        out.append(("info", f"Há só {d['n']} medições. Com 8 ou mais o app consegue dizer o que é normal e o que não é."))
    var = variation(v)
    if var is not None and abs(var) >= 0.05:
        bom = trend_good(var, s["sentido"])
        out.append(("ok" if bom else "warn" if bom is False else "n",
                    f"Em relação à medição anterior, {'subiu' if var > 0 else 'caiu'} {fmt(abs(var), 1)}%"
                    + (" (bom sinal)." if bom else " (vale observar)." if bom is False else ".")))
    gp = goal_pct(v[-1], s["meta"], s["sentido"])
    if gp is not None:
        ideal = (f"O ideal é ficar em {fmt(s['meta'])}{un} ou menos" if s["sentido"] == "menor"
                 else f"A meta é chegar a {fmt(s['meta'])}{un}")
        if gp >= 100:
            out.append(("ok", f"Meta batida! {ideal}, e você está lá."))
        elif gp >= 90:
            out.append(("warn", f"Quase na meta ({fmt(gp, 0)}%). {ideal}; hoje está em {fmt(v[-1])}{un}."))
        else:
            out.append(("crit", f"Ainda longe da meta ({fmt(gp, 0)}%). {ideal}; hoje está em {fmt(v[-1])}{un}."))
    if d["n"] >= 8:
        k = min(12, d["n"])
        ch = slope(v[-k:]) * (k - 1)
        if d["dp"] > 0 and abs(ch) >= 1.5 * d["dp"]:
            bom = trend_good(ch, s["sentido"])
            out.append(("ok" if bom else "warn" if bom is False else "n",
                        f"Nas últimas {k} medições há uma tendência de {'alta' if ch > 0 else 'queda'}."))
        else:
            out.append(("n", "Não há tendência clara de alta ou de queda recentemente."))
        if d["cv"] > 40:
            out.append(("warn", f"Os valores oscilam muito (variação de {fmt(d['cv'], 0)}% em relação à média)."))
        elif d["cv"] < 10:
            out.append(("ok", "Os valores são bem estáveis."))
    if fc:
        out.append(("n", f"Se o ritmo atual continuar, daqui a {len(fc)} medições o valor deve ficar perto de "
                         f"{fmt(fc[-1])}{un}. É só uma estimativa, não uma garantia."))
    if comparativo:
        out.append(("n", comparativo))
    return out


# ----------------------------------------------------------------------------
# Ajuda: guia rápido e glossário em linguagem simples
# ----------------------------------------------------------------------------
AJUDA = [
    ("Comece por aqui", [
        ("Primeiros passos",
         "1. Ajustes: informe o nome e o setor da empresa.\n"
         "2. Indicadores: crie os números que você quer acompanhar (ex.: vendas do dia) ou use “Sugeridos para o meu setor”.\n"
         "3. Planilhas: se você já tem os dados em Excel ou CSV, importe o arquivo. O app entende as colunas sozinho.\n"
         "4. Painel: veja o resumo, os alertas e o que os números dizem.\n"
         "5. Relatórios: gere Excel, Power BI, Word ou um painel em HTML com um clique.\n\n"
         "Dica: passe o mouse sobre os botões e sobre o “?” para ver uma explicação rápida."),
        ("Como importar uma planilha",
         "Vá em Planilhas > Importar arquivo (ou aperte Ctrl+I) e escolha um arquivo .csv, .xlsx ou .json.\n"
         "Você também pode copiar células no Excel (Ctrl+C) e clicar em “Colar tabela copiada”.\n\n"
         "O app mostra o tipo de cada coluna (número, data ou texto). Se algum estiver errado, selecione a coluna, "
         "escolha o tipo certo e clique em Aplicar.\n\n"
         "Não tem uma planilha pronta? Clique em “Baixar planilha modelo”."),
        ("Da planilha ao indicador",
         "Em Planilhas, escolha o conjunto de dados e clique em “Criar indicadores”.\n"
         "• A planilha precisa ter uma coluna de data.\n"
         "• Cada coluna numérica vira um indicador (ex.: Valor, Quantidade).\n"
         "• Você escolhe se os números são somados, tirados a média, etc. por dia, semana ou mês.\n"
         "• Também dá para separar por uma coluna de texto, por exemplo um indicador por região."),
        ("Como definir metas e limites",
         "Em Indicadores, selecione um cartão e clique em Editar.\n"
         "• Meta: o valor que você quer alcançar.\n"
         "• Maior é melhor / Menor é melhor: vendas devem subir; erros e tempo de espera devem cair.\n"
         "• Limite mínimo e máximo: se algum valor passar deles, o app gera um alerta crítico."),
        ("Como gerar relatórios",
         "Em Relatórios, clique no formato desejado:\n"
         "• Excel: planilha com resumo, fórmulas e gráficos.\n"
         "• Power BI: pacote de dados + passo a passo para montar o painel.\n"
         "• Word: relatório executivo para imprimir ou enviar.\n"
         "• HTML: painel interativo que abre no navegador (dá para salvar em PDF).\n"
         "• JSON e CSV: para usar os dados em outros sistemas."),
        ("Onde ficam os meus dados",
         "Tudo fica no seu computador, na pasta .monitor_estatistico dentro da sua pasta de usuário. "
         "Nada é enviado pela internet.\n\n"
         "O app faz uma cópia de segurança automática por dia (guarda as últimas 7). "
         "Você também pode fazer backup manual em Ajustes > Conta."),
    ]),
    ("Entenda os termos", [
        ("Indicador", "Um número que você quer acompanhar ao longo do tempo. Exemplos: vendas do dia, tempo de resposta, "
                      "taxa de erros, número de clientes novos."),
        ("Medição", "Um valor de um indicador em uma data. Quanto mais medições, mais o app consegue entender o comportamento."),
        ("Meta", "O valor que você quer alcançar. “% da meta” mostra o quanto você já chegou: 100% significa meta batida. "
                 "Quando “menor é melhor” (erros, atrasos), o app inverte a conta automaticamente."),
        ("Limite mínimo e máximo", "A faixa que você considera aceitável. Se um valor passar do máximo ou ficar abaixo do mínimo, "
                                   "o app gera um alerta crítico."),
        ("Média", "A soma de todos os valores dividida pela quantidade deles. Representa o valor “típico”."),
        ("Valor do meio (mediana)", "Se você colocar os valores em ordem, é o que fica no meio: metade dos valores é menor e metade é maior. "
                                    "Ao contrário da média, não é distorcido por um valor muito alto ou muito baixo."),
        ("Variação típica (desvio padrão)", "Mostra o quanto os valores costumam se afastar da média. Quanto maior, mais os números oscilam."),
        ("Faixa normal", "O intervalo onde ficam cerca de 95% dos valores (média ± 2 variações típicas). "
                         "Valores fora dessa faixa são considerados fora do normal."),
        ("Oscilação (%)", "A variação típica comparada com a média, em porcentagem. Abaixo de 10% o indicador é estável; "
                          "acima de 40% ele oscila muito."),
        ("Fora do normal", "Um valor muito diferente do que costuma acontecer naquele indicador. Pode ser um problema real, um evento "
                           "especial (promoção, feriado) ou um erro de digitação. Vale conferir."),
        ("Tendência", "A direção geral dos últimos valores: subindo, caindo ou estável. Ignora as pequenas oscilações do dia a dia."),
        ("Estimativa (projeção)", "Uma continuação simples da tendência recente. Serve como referência do que pode acontecer se nada mudar. "
                                  "Não é uma previsão garantida."),
        ("Relação entre indicadores", "Mostra se dois números andam juntos. A força vai de -1 a +1: perto de +1, quando um sobe o outro sobe; "
                                      "perto de -1, quando um sobe o outro cai; perto de 0, não há relação. "
                                      "Atenção: relação não prova que um causa o outro."),
        ("Índice de saúde", "Uma nota de 0 a 100% para o conjunto dos indicadores. Começa em 100% e perde pontos por alerta ativo: "
                            "10 por crítico, 5 por alto e 2 por atenção. Ao tratar os alertas, a nota sobe."),
        ("Níveis de alerta", "Crítico: passou de um limite que você definiu.\nAlto: valor muito fora do normal.\n"
                             "Atenção: vale observar (fora do normal, tendência ou sequência acima/abaixo da média)."),
        ("Sensibilidade dos alertas", "Controla o quanto o app é exigente para avisar que um valor está fora do normal. "
                                      "Alta avisa mais cedo (mais avisos); Baixa só avisa em casos mais extremos. Muda em Ajustes > Preferências."),
        ("Tipo da coluna", "Número (pode ser somado e calculado), Data (permite criar indicadores ao longo do tempo) ou Texto "
                           "(nomes, categorias, regiões)."),
        ("Completude", "A porcentagem de células preenchidas em uma planilha. Quanto mais perto de 100%, mais confiáveis são as análises."),
        ("Valores duplicados e fora do comum", "Linhas repetidas inflam totais e contagens. Valores fora do comum podem ser erros de digitação. "
                                               "Em Planilhas > Tratar dados você remove ou corrige esses casos."),
        ("Power BI e modelo estrela", "O Power BI é um programa da Microsoft para montar painéis. O app entrega os dados organizados em tabelas "
                                      "(fatos e dimensões) para você carregar nele sem retrabalho."),
    ]),
]
GLOSS = {t: x for _, items in AJUDA for t, x in items}


def variation(v):
    """Variação % da última medição contra a anterior."""
    if len(v) < 2 or v[-2] == 0:
        return None
    return (v[-1] - v[-2]) / abs(v[-2]) * 100


def goal_pct(last, meta, sentido):
    """% da meta atingida (considera se 'menor é melhor')."""
    if last is None or not meta:
        return None
    if sentido == "menor":
        return meta / last * 100 if last else None
    return last / meta * 100


def arrow(var):
    return "—" if var is None else "▲" if var > 0 else "▼" if var < 0 else "■"


UI_UP, UI_DOWN = ("▲", "▼") if sys.platform.startswith(("win", "darwin")) else ("+", "-")


def arrow_ui(var):
    """Seta para a interface (cai para +/- se a fonte do sistema não tiver os glifos)."""
    return "—" if var is None else UI_UP if var > 0 else UI_DOWN if var < 0 else "="


def trend_good(var, sentido):
    if var is None or sentido == "neutro" or abs(var) < 0.05:
        return None
    return (var > 0) == (sentido != "menor")


def trend_color(var, sentido):
    g = trend_good(var, sentido)
    return C["muted"] if g is None else C["ok"] if g else C["crit"]


# ----------------------------------------------------------------------------
# Leitura de dados externos (CSV / TXT / JSON / XLSX) e tipagem de colunas
# ----------------------------------------------------------------------------
def finalize_table(rows):
    """Limpa, detecta cabeçalho e garante nomes únicos. Retorna (headers, linhas)."""
    rows = [[("" if c is None else str(c)).strip() for c in r] for r in rows]
    rows = [r for r in rows if any(r)]
    if not rows:
        return [], []
    w = max(len(r) for r in rows)
    rows = [r + [""] * (w - len(r)) for r in rows]
    first = rows[0]
    plain = lambda c: c == "" or _is_num(c) or try_date(c) is not None
    if not all(plain(c) for c in first):
        headers, body = first, rows[1:]
    else:
        headers, body = [f"Coluna {i + 1}" for i in range(w)], rows
    seen, out = {}, []
    for i, h in enumerate(headers):
        h = h or f"Coluna {i + 1}"
        k = seen.get(h, 0)
        seen[h] = k + 1
        out.append(h if k == 0 else f"{h} ({k + 1})")
    return out, body[:MAX_ROWS]


def read_delimited(path):
    text = read_text(path)
    first = next((l for l in text.splitlines() if l.strip()), "")
    delim = max(";\t,|", key=first.count)
    return finalize_table(list(csv.reader(io.StringIO(text), delimiter=delim)))


def read_json(path):
    with open(path, encoding="utf-8-sig") as f:
        data = json.load(f)
    if isinstance(data, dict):
        lst = next((v for v in data.values() if isinstance(v, list)), None)
        data = lst if lst is not None else [data]
    if not data:
        return [], []
    if isinstance(data[0], dict):
        keys = []
        for d in data:
            if isinstance(d, dict):
                keys += [k for k in d if k not in keys]
        rows = [keys] + [["" if d.get(k) is None else d.get(k) for k in keys]
                         for d in data if isinstance(d, dict)]
    else:
        rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in data]
    return finalize_table(rows)


def _col_idx(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(".//{*}si"):
                shared.append("".join(t.text or "" for t in si.findall(".//{*}t")))
        sheets = sorted((n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)),
                        key=lambda n: int(re.findall(r"\d+", n)[0]))
        if not sheets:
            raise ValueError("A planilha não tem abas legíveis.")
        root = ET.fromstring(z.read(sheets[0]))
    rows = []
    for r in root.findall(".//{*}row"):
        cells = {}
        for c in r.findall("{*}c"):
            ref, t, v = c.get("r") or "", c.get("t"), c.find("{*}v")
            if t == "s" and v is not None:
                val = shared[int(v.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.findall(".//{*}t"))
            else:
                val = (v.text or "") if v is not None else ""
            if ref:
                cells[_col_idx(ref)] = val
        if cells:
            row = [""] * (max(cells) + 1)
            for k, val in cells.items():
                row[k] = val
            rows.append(row)
    return finalize_table(rows)


def read_table(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        return read_xlsx(path)
    if ext == ".json":
        return read_json(path)
    return read_delimited(path)


def guess_type(h, sample):
    if not sample:
        return "cat"
    nums = [c for c in sample if _is_num(c)]
    if len(nums) / len(sample) >= 0.9:
        if re.search(r"(?i)\b(data|date|dia|mes|mês|periodo|período)\b", h):  # datas seriais do Excel
            xs = [parse_num_loose(c) for c in nums]
            if all(20000 < x < 80000 and x == int(x) for x in xs):
                return "data"
        return "num"
    nd = sum(try_date(c) is not None for c in sample)
    return "data" if nd / len(sample) >= 0.9 else "cat"


def convert(c, tipo):
    if c == "":
        return None
    if tipo == "num":
        try:
            return parse_num_loose(c)
        except ValueError:
            return None
    if tipo == "data":
        d = try_date(c)
        if d is None and _is_num(c):
            x = parse_num_loose(c)
            if x is not None and 20000 < x < 80000:
                d = datetime(1899, 12, 30) + timedelta(days=x)
        return ts_str(d) if d else None
    return c


def type_table(headers, raw, overrides=None):
    """Converte as células em número/data/texto. Retorna (colunas, linhas tipadas)."""
    overrides = overrides or {}
    cols, data = [], [[None] * len(headers) for _ in raw]
    for j, h in enumerate(headers):
        cells = [r[j] if j < len(r) else "" for r in raw]
        tipo = overrides.get(h) or guess_type(h, [c for c in cells if c][:500])
        for i, c in enumerate(cells):
            data[i][j] = convert(c, tipo)
        cols.append({"nome": h, "tipo": tipo})
    return cols, data


def save_dataset(db, uid, nome, fonte, cols, rows, caminho=""):
    did = db.run("INSERT INTO datasets(user_id,nome,fonte,criado,cols,n,caminho) VALUES(?,?,?,?,?,?,?)",
                 (uid, nome, fonte, ts_str(datetime.now()), json.dumps(cols, ensure_ascii=False), len(rows), caminho))
    db.con.executemany("INSERT INTO drows(dataset_id,dados) VALUES(?,?)",
                       ((did, json.dumps(r, ensure_ascii=False)) for r in rows))
    db.con.commit()
    return did


def load_dataset(db, did, limit=MAX_ROWS):
    meta = db.one("SELECT * FROM datasets WHERE id=?", (did,))
    if not meta:
        return None, [], []
    cols = json.loads(meta["cols"])
    rows = [json.loads(r["dados"]) for r in
            db.q("SELECT dados FROM drows WHERE dataset_id=? ORDER BY id LIMIT ?", (did, limit))]
    return meta, cols, rows


# ----------------------------------------------------------------------------
# Análise de dados externos
# ----------------------------------------------------------------------------
def profile_columns(cols, rows):
    out = []
    for j, c in enumerate(cols):
        vals = [r[j] for r in rows]
        pres = [v for v in vals if v is not None]
        d = {"nome": c["nome"], "tipo": c["tipo"], "n": len(vals), "vazios": len(vals) - len(pres),
             "unicos": len(set(pres)), "resumo": "", "outliers": 0}
        if c["tipo"] == "num" and pres:
            st = describe(pres)
            iqr = st["q3"] - st["q1"]
            d["outliers"] = sum(1 for x in pres if iqr > 0 and (x < st["q1"] - 1.5 * iqr or x > st["q3"] + 1.5 * iqr))
            d["resumo"] = (f"média {fmt(st['media'])} · mín {fmt(st['min'])} · máx {fmt(st['max'])}"
                           f" · fora do comum: {d['outliers']}")
        elif c["tipo"] == "data" and pres:
            d["resumo"] = f"de {ts_show(min(pres))[:8]} a {ts_show(max(pres))[:8]}"
        elif pres:
            d["resumo"] = "top: " + ", ".join(f"{k} ({n})" for k, n in Counter(pres).most_common(3))
        out.append(d)
    return out


def group(cvals, nvals, agg):
    """Agrupa por categoria. agg: Soma | Média | Contagem. Retorna [(cat, valor)] decrescente."""
    acc = {}
    for c, x in zip(cvals, nvals):
        if c is None:
            continue
        a = acc.setdefault(c, [0.0, 0])
        if agg == "Contagem":
            a[1] += 1
        elif x is not None:
            a[0] += x
            a[1] += 1
    out = [(k, a[1] if agg == "Contagem" else a[0] if agg == "Soma" else (a[0] / a[1] if a[1] else 0))
           for k, a in acc.items()]
    return sorted(out, key=lambda t: -t[1])


def corr_pairs(cols, rows, maxc=12):
    idx = [j for j, c in enumerate(cols) if c["tipo"] == "num"][:maxc]
    vals = {j: [r[j] for r in rows] for j in idx}
    out = []
    for a in range(len(idx)):
        for b in range(a + 1, len(idx)):
            r = pearson_pairs(vals[idx[a]], vals[idx[b]])
            if r is not None:
                out.append((cols[idx[a]]["nome"], cols[idx[b]]["nome"], r))
    return sorted(out, key=lambda t: -abs(t[2]))


def analyze_dataset(nome, cols, rows):
    out, n = [], len(rows)
    if not n:
        return out
    prof = profile_columns(cols, rows)
    for p in prof:
        if p["vazios"] / n >= 0.1:
            out.append({"nivel": "warn", "titulo": f"{nome}: “{p['nome']}” tem {fmt(p['vazios'] / n * 100, 0)}% vazio",
                        "texto": "Muitos valores ausentes podem distorcer médias e correlações. Vale completar ou excluir a coluna."})
        if p["outliers"] and p["outliers"] / n >= 0.02:
            out.append({"nivel": "info", "titulo": f"{nome}: {p['outliers']} valores fora do comum em “{p['nome']}”",
                        "texto": "Valores muito distantes da maioria. Confira se são erros de digitação ou casos reais."})
    dup = n - len({tuple(r) for r in rows})
    if dup and dup / n >= 0.01:
        out.append({"nivel": "warn", "titulo": f"{nome}: {dup} linhas duplicadas",
                    "texto": "Linhas idênticas inflam totais e contagens. Remova duplicatas na fonte antes de analisar."})
    for a, b, r in [t for t in corr_pairs(cols, rows) if abs(t[2]) >= 0.7][:2]:
        out.append({"nivel": "info", "titulo": f"{nome}: “{a}” e “{b}” têm relação {forca(r)}",
                    "texto": f"{relacao_txt(r)}. Isso não prova que uma causa a outra, mas mostra onde vale investigar."})
    ci = next((j for j, p in enumerate(prof) if cols[j]["tipo"] == "cat" and 2 <= p["unicos"] <= 50), None)
    ni = next((j for j, c in enumerate(cols) if c["tipo"] == "num"), None)
    if ci is not None and ni is not None:
        g = group([r[ci] for r in rows], [r[ni] for r in rows], "Soma")
        tot = sum(v for _, v in g if v > 0)
        if g and tot > 0 and g[0][1] / tot >= 0.5:
            out.append({"nivel": "info", "titulo": f"{nome}: “{g[0][0]}” concentra {fmt(g[0][1] / tot * 100, 0)}% de “{cols[ni]['nome']}”",
                        "texto": f"Alta concentração por “{cols[ci]['nome']}”: dependência de poucos itens é um risco de negócio."})
    return out


def build_insights(app):
    """Lê indicadores e dados externos e devolve conclusões em linguagem simples."""
    out = []

    def add(n, t, x):
        out.append({"nivel": n, "titulo": t, "texto": x})

    uid, hit, tot = app.user["id"], 0, 0
    vecs = {}
    for s in app.db.q("SELECT * FROM series WHERE user_id=? ORDER BY nome", (uid,)):
        pts = app.points(s["id"])
        v = [p["valor"] for p in pts]
        if len(pts) >= 3:  # dados parados?
            try:
                tss = [datetime.strptime(p["ts"], "%Y-%m-%d %H:%M") for p in pts[-11:]]
                gaps = sorted((b2 - a2).total_seconds() / 86400 for a2, b2 in zip(tss, tss[1:]))
                gap, idle = gaps[len(gaps) // 2], (datetime.now() - tss[-1]).total_seconds() / 86400
                if idle > max(3 * gap, 2):
                    add("warn", f"{s['nome']}: sem novas medições há {int(idle)} dias",
                        f"Normalmente chega uma medição a cada {max(gap, 1):.0f} dia(s). Confira se os dados pararam de ser lançados.")
            except ValueError:
                pass
        if len(v) < 2:
            continue
        vecs[s["nome"]] = v
        nome, un = s["nome"], s["unidade"] or ""
        var = variation(v)
        if var is not None and abs(var) >= 15:
            g = trend_good(var, s["sentido"])
            add("ok" if g else "warn" if g is False else "info",
                f"{nome}: {'alta' if var > 0 else 'queda'} de {fmt(abs(var), 1)}%",
                f"Última medição {fmt(v[-1])} {un} contra {fmt(v[-2])} {un} na anterior.")
        gp = goal_pct(v[-1], s["meta"], s["sentido"])
        if gp is not None:
            tot += 1
            hit += gp >= 100
            if gp < 90:
                add("crit" if gp < 70 else "warn", f"{nome} está em {fmt(gp, 0)}% da meta",
                    f"Atual {fmt(v[-1])} {un}; meta {fmt(s['meta'])} {un}" + (" (aqui, quanto menor, melhor)." if s["sentido"] == "menor" else "."))
        if len(v) >= 8:
            d = describe(v)
            k = min(12, len(v))
            ch = slope(v[-k:]) * (k - 1)
            if d["dp"] > 0 and abs(ch) >= 1.5 * d["dp"]:
                g = trend_good(ch, s["sentido"])
                add("ok" if g else "warn" if g is False else "info",
                    f"{nome} com tendência de {'alta' if ch > 0 else 'queda'}",
                    f"Variação acumulada de {fmt(ch)} {un} nas últimas {k} medições.")
            elif d["cv"] > 40:
                add("info", f"{nome} muito instável",
                    f"Oscilação de {fmt(d['cv'], 0)}% em relação à média: os valores variam bastante de uma medição para outra.")
    names = list(vecs)[:10]
    found = 0
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            r = pearson(vecs[names[i]], vecs[names[j]]) if min(len(vecs[names[i]]), len(vecs[names[j]])) >= 10 else None
            if r is not None and abs(r) >= 0.85 and found < 2:
                found += 1
                add("info", f"“{names[i]}” e “{names[j]}” se movem juntos (r = {fmt(r)})",
                    "Quando um muda, o outro costuma acompanhar. Útil para prever e para achar a causa de problemas.")
    for ds in app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id DESC LIMIT 5", (uid,)):
        meta, cols, rows = load_dataset(app.db, ds["id"], 20000)
        if meta:
            out += analyze_dataset(meta["nome"], cols, rows)
    if tot:
        out.insert(0, {"nivel": "ok" if hit == tot else "info", "titulo": f"{hit} de {tot} metas batidas",
                       "texto": "Resumo das metas dos indicadores que têm meta definida."})
    nc = app.summary()["crit"]
    if nc:
        out.insert(0, {"nivel": "crit", "titulo": f"{nc} alerta(s) crítico(s) ativo(s)",
                       "texto": "Valores fora dos limites que você definiu. Veja a aba Alertas."})
    rank = {"crit": 0, "warn": 1, "info": 2, "ok": 3}
    return sorted(out, key=lambda x: rank[x["nivel"]])[:40]


# ----------------------------------------------------------------------------
# Banco de dados e autenticação
# ----------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS users(
  id INTEGER PRIMARY KEY, username TEXT UNIQUE NOT NULL, nome TEXT, email TEXT,
  salt TEXT NOT NULL, hash TEXT NOT NULL, criado TEXT);
CREATE TABLE IF NOT EXISTS companies(
  user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
  nome TEXT, cnpj TEXT, setor TEXT, porte TEXT, cidade TEXT, responsavel TEXT,
  funcionarios TEXT, metas TEXT);
CREATE TABLE IF NOT EXISTS series(
  id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  nome TEXT NOT NULL, unidade TEXT, lmin REAL, lmax REAL, criado TEXT,
  meta REAL, sentido TEXT DEFAULT 'maior', categoria TEXT,
  UNIQUE(user_id, nome));
CREATE TABLE IF NOT EXISTS points(
  id INTEGER PRIMARY KEY, series_id INTEGER NOT NULL REFERENCES series(id) ON DELETE CASCADE,
  ts TEXT NOT NULL, valor REAL NOT NULL);
CREATE INDEX IF NOT EXISTS idx_points ON points(series_id, ts);
CREATE TABLE IF NOT EXISTS alerts(
  id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  series_id INTEGER NOT NULL REFERENCES series(id) ON DELETE CASCADE,
  point_id INTEGER NOT NULL REFERENCES points(id) ON DELETE CASCADE,
  ts TEXT, tipo TEXT, sev TEXT, msg TEXT, lido INTEGER DEFAULT 0,
  UNIQUE(series_id, point_id, tipo));
CREATE TABLE IF NOT EXISTS datasets(
  id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  nome TEXT NOT NULL, fonte TEXT, criado TEXT, cols TEXT, n INTEGER DEFAULT 0, caminho TEXT);
CREATE TABLE IF NOT EXISTS drows(
  id INTEGER PRIMARY KEY, dataset_id INTEGER NOT NULL REFERENCES datasets(id) ON DELETE CASCADE,
  dados TEXT);
CREATE INDEX IF NOT EXISTS idx_drows ON drows(dataset_id);
"""


class DB:
    def __init__(self, path=DB_PATH):
        self.con = sqlite3.connect(path)
        self.con.row_factory = sqlite3.Row
        self.con.execute("PRAGMA foreign_keys = ON")
        self.con.executescript(SCHEMA)
        cols = {r["name"] for r in self.q("PRAGMA table_info(series)")}  # migração da v2
        for c, t in (("meta", "REAL"), ("sentido", "TEXT DEFAULT 'maior'"), ("categoria", "TEXT")):
            if c not in cols:
                self.con.execute(f"ALTER TABLE series ADD COLUMN {c} {t}")
        if "caminho" not in {r["name"] for r in self.q("PRAGMA table_info(datasets)")}:
            self.con.execute("ALTER TABLE datasets ADD COLUMN caminho TEXT")
        self.con.commit()

    def q(self, sql, args=()):
        return self.con.execute(sql, args).fetchall()

    def one(self, sql, args=()):
        return self.con.execute(sql, args).fetchone()

    def run(self, sql, args=()):
        cur = self.con.execute(sql, args)
        self.con.commit()
        return cur.lastrowid


def hash_pw(pw, salt=None):
    salt = salt or os.urandom(16)
    return salt.hex(), hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, 150_000).hex()


def check_pw(pw, salt_hex, hash_hex):
    return hmac.compare_digest(hash_pw(pw, bytes.fromhex(salt_hex))[1], hash_hex)


def create_user(db, username, nome, email, pw, empresa):
    username = username.strip().lower()
    if len(username) < 3 or not re.fullmatch(r"[a-z0-9_.-]+", username):
        raise ValueError("Usuário: mínimo 3 caracteres (letras, números, _ . -).")
    if not nome.strip():
        raise ValueError("Informe seu nome.")
    if email and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email.strip()):
        raise ValueError("E-mail inválido.")
    if len(pw) < 6:
        raise ValueError("A senha precisa de pelo menos 6 caracteres.")
    if db.one("SELECT 1 FROM users WHERE username=?", (username,)):
        raise ValueError("Esse usuário já existe.")
    salt, h = hash_pw(pw)
    uid = db.run("INSERT INTO users(username,nome,email,salt,hash,criado) VALUES(?,?,?,?,?,?)",
                 (username, nome.strip(), email.strip(), salt, h, ts_str(datetime.now())))
    db.run("INSERT INTO companies(user_id,nome,cnpj,setor,porte,cidade) VALUES(?,?,?,?,?,?)",
           (uid, empresa.get("nome", ""), empresa.get("cnpj", ""), empresa.get("setor", ""),
            empresa.get("porte", ""), empresa.get("cidade", "")))
    return uid


def authenticate(db, login, pw):
    login = login.strip().lower()
    row = db.one("SELECT * FROM users WHERE username=? OR lower(email)=?", (login, login))
    return row if row and check_pw(pw, row["salt"], row["hash"]) else None


# ----------------------------------------------------------------------------
# Relatório interativo (HTML autossuficiente, estilo painel de BI)
# ----------------------------------------------------------------------------
REPORT_CSS = """
:root{--bg:#f3f2f1;--card:#fff;--text:#201f1e;--muted:#605e5c;--line:#e1dfdd;--accent:#0f6cbd;--violet:#5c2d91;
--ok:#107c10;--warn:#b58900;--crit:#c50f1f;--band:#e8f1fb;--hero:#1b2838}
body.dark{--bg:#1b1a19;--card:#292827;--text:#f3f2f1;--muted:#a19f9d;--line:#3b3a39;--accent:#479ef5;--violet:#b49ddb;
--ok:#92c353;--warn:#f7c948;--crit:#f1707b;--band:#1d3550;--hero:#11171e}
*{box-sizing:border-box}body{margin:0;font-family:'Segoe UI',Helvetica,Arial,sans-serif;background:var(--bg);color:var(--text)}
header{background:var(--hero);color:#fff;padding:22px 36px 0}header h1{margin:0;font-size:24px}
header p{margin:4px 0 16px;opacity:.8;font-size:13px}
nav{display:flex;gap:4px;align-items:flex-end}nav .sp{flex:1}
nav button{background:none;border:0;color:#9fb0c3;padding:10px 16px;font-size:13px;font-weight:600;cursor:pointer;
border-bottom:3px solid transparent}nav button.on{color:#fff;border-color:#6cb8f6}
nav button.t{border:1px solid #ffffff55;border-radius:6px;padding:5px 10px;margin:0 0 8px 6px;font-size:12px}
main{max-width:1200px;margin:auto;padding:24px 36px}.page{display:none}.page.on{display:block}
h2{font-size:13px;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin:26px 0 10px}
h3{margin:0 0 6px;font-size:14px}small,.muted{color:var(--muted)}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}
.kpi,.box,.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.kpi span{display:block;font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.05em}
.kpi b{font-size:26px}.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(340px,1fr));gap:14px}
.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:14px}
.big{font-size:24px;font-weight:700;margin:4px 0}.good{color:var(--ok)}.bad{color:var(--crit)}.neu{color:var(--muted)}
.ins{background:var(--card);border:1px solid var(--line);border-left:5px solid var(--accent);border-radius:8px;
padding:10px 14px;margin-bottom:8px}.ins b{display:block;font-size:14px}.ins span{font-size:13px;color:var(--muted)}
.ins.crit{border-left-color:var(--crit)}.ins.warn{border-left-color:var(--warn)}.ins.ok{border-left-color:var(--ok)}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.chip{border:1px solid var(--line);background:var(--card);color:var(--text);border-radius:999px;padding:5px 14px;
font-size:12px;cursor:pointer}.chip.on{background:var(--accent);color:#fff;border-color:var(--accent)}
table{width:100%;border-collapse:collapse;background:var(--card);border:1px solid var(--line);font-size:13px}
th{text-align:left;padding:8px 10px;font-size:11px;text-transform:uppercase;color:var(--muted);background:var(--bg)}
td{padding:8px 10px;border-top:1px solid var(--line)}.r{text-align:right}
.prog{height:7px;background:var(--bg);border-radius:4px;overflow:hidden;margin-top:6px}.prog i{display:block;height:100%}
.st{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--muted);margin-top:8px}.st b{color:var(--text)}
svg.ch{width:100%;height:auto;display:block}.t{fill:var(--text);font-size:12px}.mt{fill:var(--muted);font-size:11px}
.band{fill:var(--band)}.mean{stroke:var(--violet);stroke-dasharray:5 4;fill:none}.lim{stroke:var(--crit);stroke-dasharray:3 3}
.ln{stroke:var(--accent);fill:none;stroke-width:2}.dot{fill:var(--crit)}.fc{stroke:var(--warn);stroke-dasharray:4 3;fill:none;stroke-width:2}
.sev-crítico{color:var(--crit);font-weight:700}.sev-alto{color:#ea580c;font-weight:700}.sev-atenção{color:var(--warn);font-weight:700}
footer{text-align:center;color:var(--muted);font-size:12px;padding:26px}
@media print{header{-webkit-print-color-adjust:exact;print-color-adjust:exact}nav,.chips{display:none}
.page{display:block!important;page-break-after:always}}
"""
REPORT_JS = """
function show(id){document.querySelectorAll('.page').forEach(function(p){p.classList.toggle('on',p.id===id)});
document.querySelectorAll('nav button[data-p]').forEach(function(b){b.classList.toggle('on',b.dataset.p===id)});window.scrollTo(0,0)}
document.querySelectorAll('nav button[data-p]').forEach(function(b){b.onclick=function(){show(b.dataset.p)}});
function flt(c){document.querySelectorAll('.card[data-c]').forEach(function(e){e.style.display=(c==='*'||e.dataset.c===c)?'':'none'});
document.querySelectorAll('.chip').forEach(function(x){x.classList.toggle('on',x.dataset.c===c)})}
document.querySelectorAll('.chip').forEach(function(x){x.onclick=function(){flt(x.dataset.c)}});
document.getElementById('tg').onclick=function(){document.body.classList.toggle('dark')};
document.getElementById('pr').onclick=function(){window.print()};
"""


def svg_line(v, flags=(), mu=None, sd=None, lmin=None, lmax=None, fc=None, w=440, h=150):
    n = len(v)
    if n < 2:
        return "<p class=muted>Poucos dados para o gráfico.</p>"
    fc = fc or []
    cand = list(v) + list(fc) + ([mu - 2 * sd, mu + 2 * sd] if mu is not None and sd else []) \
        + [x for x in (lmin, lmax) if x is not None]
    lo, hi = min(cand), max(cand)
    if hi == lo:
        hi += 1
    pad, tot = 8, n + len(fc)
    X = lambda i: pad + i * (w - 2 * pad) / max(1, tot - 1)
    Y = lambda x: pad + (hi - x) / (hi - lo) * (h - 2 * pad)
    o = [f"<svg viewBox='0 0 {w} {h}' class=ch>"]
    if sd:
        o.append(f"<rect class=band x='{pad}' y='{Y(mu + 2 * sd):.1f}' width='{w - 2 * pad}' "
                 f"height='{max(1, Y(mu - 2 * sd) - Y(mu + 2 * sd)):.1f}'/>")
    if mu is not None:
        o.append(f"<line class=mean x1='{pad}' x2='{w - pad}' y1='{Y(mu):.1f}' y2='{Y(mu):.1f}'/>")
    for lim in (lmin, lmax):
        if lim is not None:
            o.append(f"<line class=lim x1='{pad}' x2='{w - pad}' y1='{Y(lim):.1f}' y2='{Y(lim):.1f}'/>")
    pts = " ".join(f"{X(i):.1f},{Y(x):.1f}" for i, x in enumerate(v))
    o.append(f"<polyline class=ln points='{pts}'/>")
    if fc:
        fp = " ".join(f"{X(n - 1 + i):.1f},{Y(x):.1f}" for i, x in enumerate([v[-1]] + list(fc)))
        o.append(f"<polyline class=fc points='{fp}'/>")
    for i in flags:
        o.append(f"<circle class=dot cx='{X(i):.1f}' cy='{Y(v[i]):.1f}' r='4'/>")
    return "".join(o) + "</svg>"


def svg_hbar(items, w=560, suffix="", dec=0):
    """items: [(rótulo, valor, 'accent'|'ok'|'warn'|'crit')]"""
    if not items:
        return "<p class=muted>Sem dados.</p>"
    rh, lw = 28, 170
    mx = max(abs(v) for _, v, _ in items) or 1
    o = [f"<svg viewBox='0 0 {w} {rh * len(items) + 6}' class=ch>"]
    for i, (k, v, col) in enumerate(items):
        y, bw = i * rh + 3, (w - lw - 80) * abs(v) / mx
        o.append(f"<text class=t x='{lw - 8}' y='{y + rh / 2 + 4:.1f}' text-anchor='end'>{escape(str(k)[:26])}</text>"
                 f"<rect x='{lw}' y='{y + 4}' width='{bw:.1f}' height='{rh - 9}' rx='3' style='fill:var(--{col})'/>"
                 f"<text class=t x='{lw + bw + 6:.1f}' y='{y + rh / 2 + 4:.1f}'>{fmt(v, dec)}{suffix}</text>")
    return "".join(o) + "</svg>"


def svg_hist(v, w=440, h=150):
    if len(v) < 3:
        return "<p class=muted>Poucos dados.</p>"
    nb = max(4, min(12, int(math.sqrt(len(v)))))
    lo, hi = min(v), max(v)
    hi = hi if hi > lo else lo + 1
    step, counts = (hi - lo) / nb, [0] * nb
    for x in v:
        counts[min(nb - 1, int((x - lo) / step))] += 1
    mx, bw = max(counts), (w - 20) / nb
    o = [f"<svg viewBox='0 0 {w} {h}' class=ch>"]
    for i, c in enumerate(counts):
        bh = c / mx * (h - 36)
        o.append(f"<rect x='{10 + i * bw + 2:.1f}' y='{h - 20 - bh:.1f}' width='{bw - 4:.1f}' height='{bh:.1f}' "
                 f"rx='2' style='fill:var(--violet)'/>"
                 f"<text class=mt x='{10 + i * bw + bw / 2:.1f}' y='{h - 24 - bh:.1f}' text-anchor='middle'>{c}</text>")
    o.append(f"<text class=mt x='10' y='{h - 5}'>{fmt(lo, 1)}</text>"
             f"<text class=mt x='{w - 10}' y='{h - 5}' text-anchor='end'>{fmt(hi, 1)}</text></svg>")
    return "".join(o)


def svg_heat(names, M):
    n, cs, lw = len(names), 46, 130
    o = [f"<svg viewBox='0 0 {lw + n * cs + 4} {26 + n * cs}' class=ch>"]
    for j in range(n):
        o.append(f"<text class=mt x='{lw + j * cs + cs / 2}' y='14' text-anchor='middle'>{j + 1}</text>")
    for i in range(n):
        o.append(f"<text class=t x='{lw - 6}' y='{26 + i * cs + cs / 2 + 4}' text-anchor='end'>{i + 1}. {escape(names[i][:14])}</text>")
        for j in range(n):
            r = M[i][j]
            x, y = lw + j * cs, 26 + i * cs
            if r is None:
                o.append(f"<rect x='{x}' y='{y}' width='{cs - 2}' height='{cs - 2}' style='fill:var(--line)'/>")
                continue
            col = "accent" if r >= 0 else "crit"
            o.append(f"<rect x='{x}' y='{y}' width='{cs - 2}' height='{cs - 2}' rx='4' "
                     f"style='fill:var(--{col});fill-opacity:{min(1, abs(r) * .85 + .05):.2f}'/>"
                     f"<text class=t x='{x + cs / 2 - 1}' y='{y + cs / 2 + 3}' text-anchor='middle' "
                     f"style='font-weight:600'>{fmt(r)}</text>")
    return "".join(o) + "</svg>"


def svg_donut(pct, col):
    dash = max(0, min(100, pct)) / 100 * 301.6
    return ("<svg viewBox='0 0 120 120' style='width:130px'><circle cx='60' cy='60' r='48' fill='none' "
            "style='stroke:var(--line)' stroke-width='12'/>"
            f"<circle cx='60' cy='60' r='48' fill='none' style='stroke:var(--{col})' stroke-width='12' "
            f"stroke-linecap='round' stroke-dasharray='{dash:.1f} 999' transform='rotate(-90 60 60)'/>"
            f"<text x='60' y='67' text-anchor='middle' class=t style='font-size:22px;font-weight:700'>{pct}%</text></svg>")


def html_report(app, title="", dias=None, with_data=True, with_insights=True):
    e, st, u = app.company(), app.summary(), app.user
    X = lambda t: escape(str(t)) if t not in (None, "") else "—"
    title = title.strip() or f"Relatório — {e['nome'] or 'Empresa'}"
    hit, tot = app.goal_stats()
    lim = ts_str(datetime.now() - timedelta(days=dias)) if dias else None
    cards, cats, goals = [], [], []
    for s in app.db.q("SELECT * FROM series WHERE user_id=? ORDER BY categoria, nome", (u["id"],)):
        pts = app.points(s["id"])
        if lim:
            pts = [p for p in pts if p["ts"] >= lim]
        v = [p["valor"] for p in pts]
        if not v:
            continue
        d, var = describe(v), variation(v)
        gp = goal_pct(v[-1], s["meta"], s["sentido"])
        cat = s["categoria"] or "Outro"
        if cat not in cats:
            cats.append(cat)
        g = trend_good(var, s["sentido"])
        vcls = "neu" if g is None else "good" if g else "bad"
        vtxt = f"{arrow(var)} {fmt(abs(var), 1)}% vs. anterior" if var is not None else "sem comparação"
        un = X(s["unidade"]) if s["unidade"] else ""
        flags = {i for i, *_ in detect(v, s["lmin"], s["lmax"])}
        goal = ""
        if gp is not None:
            gc = "ok" if gp >= 100 else "warn" if gp >= 90 else "crit"
            goals.append((s["nome"], gp, gc))
            goal = (f"<small>Meta {fmt(s['meta'])} {un} · {fmt(gp, 0)}% atingido</small>"
                    f"<div class=prog><i style='width:{min(gp, 100):.0f}%;background:var(--{gc})'></i></div>")
        cards.append(
            f"<div class=card data-c='{escape(cat)}'><small>{X(cat)}</small><h3>{X(s['nome'])}</h3>"
            f"<div class=big>{fmt(v[-1])} <small>{un}</small></div><div class={vcls}>{vtxt}</div>"
            f"{svg_line(v[-120:], {i - max(0, len(v) - 120) for i in flags if i >= len(v) - 120}, d['media'], d['dp'], s['lmin'], s['lmax'], forecast(v, 5) if len(v) >= 8 else None)}"
            f"{goal}<div class=st><span>Média <b>{fmt(d['media'])}</b></span><span>Valor do meio <b>{fmt(d['mediana'])}</b></span>"
            f"<span>Variação típica <b>{fmt(d['dp'])}</b></span><span>Menor <b>{fmt(d['min'])}</b></span>"
            f"<span>Maior <b>{fmt(d['max'])}</b></span><span>n <b>{d['n']}</b></span></div></div>")
    ins_html = ""
    if with_insights:
        ins_html = "".join(f"<div class='ins {i['nivel']}'><b>{X(i['titulo'])}</b><span>{X(i['texto'])}</span></div>"
                           for i in build_insights(app)) or "<p class=muted>Sem conclusões ainda — adicione medições ou dados externos.</p>"
    hc = "ok" if st["saude"] >= 80 else "warn" if st["saude"] >= 50 else "crit"
    nds = app.db.one("SELECT COUNT(*) c FROM datasets WHERE user_id=?", (u["id"],))["c"]
    chips = "<div class=chips><button class='chip on' data-c='*'>Todas</button>" + "".join(
        f"<button class=chip data-c='{escape(c)}'>{X(c)}</button>" for c in cats) + "</div>"
    arows = "".join(
        f"<tr><td>{ts_show(r['ts'])}</td><td>{X(r['sn'])}</td><td class='sev-{r['sev']}'>{r['sev']}</td>"
        f"<td>{X(r['tipo'])}</td><td>{X(r['msg'])}</td></tr>" for r in app.db.q(
            """SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id
               WHERE a.user_id=? AND a.lido=0 ORDER BY a.ts DESC LIMIT 60""", (u["id"],)))
    pages = [("p1", "Visão geral"), ("p2", "Indicadores")]
    if with_data and nds:
        pages.append(("p3", "Dados externos"))
    pages.append(("p4", "Alertas"))
    data_html = ""
    if with_data and nds:
        for ds in app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id", (u["id"],)):
            meta, cols, rows = load_dataset(app.db, ds["id"], 50000)
            if not meta or not rows:
                continue
            prof = profile_columns(cols, rows)
            miss = sum(p["vazios"] for p in prof)
            comp = 100 - miss / (len(rows) * len(cols)) * 100
            trs = "".join(
                f"<tr><td>{X(p['nome'])}</td><td>{TIPO_NOME[p['tipo']]}</td><td class=r>{fmt(p['vazios'] / p['n'] * 100, 0)}%</td>"
                f"<td class=r>{p['unicos']}</td><td>{X(p['resumo'])}</td></tr>" for p in prof)
            boxes = []
            ci = next((j for j, p in enumerate(prof) if cols[j]["tipo"] == "cat" and 2 <= p["unicos"] <= 60), None)
            nums = [j for j, c in enumerate(cols) if c["tipo"] == "num"]
            dj = next((j for j, c in enumerate(cols) if c["tipo"] == "data"), None)
            ni = nums[0] if nums else None
            if ci is not None:
                agg = "Soma" if ni is not None else "Contagem"
                g = group([r[ci] for r in rows], [r[ni] if ni is not None else None for r in rows], agg)[:8]
                sub = f" × {X(cols[ni]['nome'])} (soma)" if ni is not None else " (contagem)"
                boxes.append(f"<div class=box><h3>{X(cols[ci]['nome'])}{sub}</h3>"
                             f"{svg_hbar([(k, val, 'accent') for k, val in g], dec=0 if g and abs(g[0][1]) >= 1000 else 1)}</div>")
            if dj is not None and ni is not None:
                byday = {}
                for r in rows:
                    if r[dj] and r[ni] is not None:
                        byday[r[dj][:10]] = byday.get(r[dj][:10], 0) + r[ni]
                sv = [byday[k] for k in sorted(byday)]
                if len(sv) >= 2:
                    boxes.append(f"<div class=box><h3>{X(cols[ni]['nome'])} por dia (soma)</h3>{svg_line(sv[-200:])}</div>")
            if ni is not None:
                boxes.append(f"<div class=box><h3>Como se distribuem os valores de {X(cols[ni]['nome'])}</h3>"
                             f"{svg_hist([r[ni] for r in rows if r[ni] is not None])}</div>")
            if len(nums) >= 2:
                nm = nums[:8]
                names = [cols[j]["nome"] for j in nm]
                M = [[1.0 if a == b else pearson_pairs([r[a] for r in rows], [r[b] for r in rows]) for b in nm] for a in nm]
                boxes.append(f"<div class=box><h3>Relação entre as colunas</h3>{svg_heat(names, M)}<p class=muted>Quanto mais forte a cor, mais as colunas andam juntas: azul = sobem juntas; vermelho = uma sobe e a outra cai.</p></div>")
            dins = "".join(f"<div class='ins {i['nivel']}'><b>{X(i['titulo'])}</b><span>{X(i['texto'])}</span></div>"
                           for i in analyze_dataset(meta["nome"], cols, rows))
            data_html += (f"<h2>{X(meta['nome'])}</h2><div class=kpis><div class=kpi><span>Linhas</span><b>{len(rows)}</b></div>"
                          f"<div class=kpi><span>Colunas</span><b>{len(cols)}</b></div>"
                          f"<div class=kpi><span>Completude</span><b>{fmt(comp, 0)}%</b></div>"
                          f"<div class=kpi><span>Fonte</span><b style='font-size:14px'>{X(meta['fonte'])}</b></div></div>"
                          f"<div class=two style='margin-top:14px'>{''.join(boxes)}</div>{dins}"
                          f"<h2>Qualidade por coluna</h2><table><tr><th>Coluna</th><th>Tipo</th><th class=r>Vazios</th>"
                          f"<th class=r>Únicos</th><th>Resumo</th></tr>{trs}</table>")
    nav = "".join(f"<button data-p='{pid}'{' class=on' if i == 0 else ''}>{name}</button>" for i, (pid, name) in enumerate(pages))
    html = (
        f"<!doctype html><html lang='pt-BR'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'>"
        f"<title>{X(title)}</title><style>{REPORT_CSS}</style></head><body>"
        f"<header><h1>{X(title)}</h1><p>{X(e['nome'])} · {X(e['setor'])} · {X(e['porte'])} · {X(e['cidade'])} · "
        f"gerado em {datetime.now():%d/%m/%Y %H:%M} por {X(u['nome'])}</p>"
        f"<nav>{nav}<span class=sp></span><button class=t id=tg>◐ Tema</button><button class=t id=pr>Imprimir / PDF</button></nav></header><main>"
        f"<section class='page on' id=p1><div class=kpis><div class=kpi><span>Indicadores</span><b>{st['series']}</b></div>"
        f"<div class=kpi><span>Medições</span><b>{st['pontos']}</b></div><div class=kpi><span>Alertas ativos</span><b>{st['alertas']}</b></div>"
        f"<div class=kpi><span>Metas batidas</span><b>{hit}/{tot}</b></div><div class=kpi><span>Dados externos</span><b>{nds}</b></div>"
        f"<div class=kpi style='text-align:center'><span>Índice de saúde</span>{svg_donut(st['saude'], hc)}</div></div>"
        f"<div class=two><div><h2>O que os números dizem</h2>{ins_html}</div>"
        f"<div><h2>Atingimento das metas</h2><div class=box>{svg_hbar(goals, suffix='%')}</div></div></div></section>"
        f"<section class=page id=p2>{chips}<div class=grid>{''.join(cards) or '<p class=muted>Sem medições no período.</p>'}</div></section>"
        + (f"<section class=page id=p3>{data_html}</section>" if with_data and nds else "")
        + f"<section class=page id=p4><h2>Alertas ativos</h2><table><tr><th>Data</th><th>Indicador</th><th>Nível</th><th>Tipo</th>"
        f"<th>Detalhe</th></tr>{arows or '<tr><td colspan=5>Nenhum alerta ativo.</td></tr>'}</table>"
        + (f"<h2>Metas e observações</h2><div class=box>{X(e['metas']).replace(chr(10), '<br>')}</div>" if e["metas"] else "")
        + f"</section></main><footer>Gerado pelo {APP_NAME} v{VERSION}</footer><script>{REPORT_JS}</script></body></html>")
    return html


# ----------------------------------------------------------------------------
# Tratamento de dados (limpeza) e persistência
# ----------------------------------------------------------------------------
def replace_rows(db, did, cols, rows):
    db.con.execute("DELETE FROM drows WHERE dataset_id=?", (did,))
    db.con.executemany("INSERT INTO drows(dataset_id,dados) VALUES(?,?)",
                       ((did, json.dumps(r, ensure_ascii=False)) for r in rows))
    db.con.execute("UPDATE datasets SET cols=?, n=? WHERE id=?",
                   (json.dumps(cols, ensure_ascii=False), len(rows), did))
    db.con.commit()


FILL_OPTS = ["Não alterar", "Média", "Valor do meio", "Zero", "Valor anterior"]


def clean_rows(cols, rows, dup=False, empty_rows=False, drop_missing=False, fill="Não alterar", outliers=False):
    """Limpa linhas. Retorna (novas_linhas, [descrição do que foi feito])."""
    rows, log = [list(r) for r in rows], []

    def step(txt, before):
        if before != len(rows):
            log.append(f"{txt}: {before - len(rows)} linha(s)")

    if empty_rows:
        n = len(rows)
        rows = [r for r in rows if any(v is not None for v in r)]
        step("Linhas totalmente vazias removidas", n)
    if dup:
        n, seen, out = len(rows), set(), []
        for r in rows:
            k = tuple(r)
            if k not in seen:
                seen.add(k)
                out.append(r)
        rows = out
        step("Duplicadas removidas", n)
    if drop_missing:
        n = len(rows)
        rows = [r for r in rows if all(v is not None for v in r)]
        step("Linhas com valores vazios removidas", n)
    if fill != "Não alterar":
        filled = 0
        for j, c in enumerate(cols):
            if c["tipo"] != "num":
                continue
            pres = [r[j] for r in rows if r[j] is not None]
            if not pres:
                continue
            last = None
            ref = {"Média": statistics.fmean(pres), "Valor do meio": statistics.median(pres), "Zero": 0.0}.get(fill)
            for r in rows:
                if r[j] is None:
                    v = last if fill == "Valor anterior" else ref
                    if v is not None:
                        r[j] = v
                        filled += 1
                else:
                    last = r[j]
        if filled:
            log.append(f"Vazios numéricos preenchidos ({fill.lower()}): {filled} célula(s)")
    if outliers:
        n = len(rows)
        bounds = {}
        for j, c in enumerate(cols):
            pres = [r[j] for r in rows if r[j] is not None]
            if c["tipo"] == "num" and len(pres) >= 8:
                q1, _, q3 = quartiles(pres)
                if q3 > q1:
                    bounds[j] = (q1 - 1.5 * (q3 - q1), q3 + 1.5 * (q3 - q1))
        rows = [r for r in rows if all(r[j] is None or lo <= r[j] <= hi for j, (lo, hi) in bounds.items())]
        step("Valores muito fora do comum removidos", n)
    return rows, log


# ----------------------------------------------------------------------------
# Exportadores: Excel nativo (.xlsx), pacote Power BI, Word (.docx), JSON, CSV
# ----------------------------------------------------------------------------
NIVEL_TXT = {"crit": "Crítico", "warn": "Atenção", "info": "Informação", "ok": "Positivo"}
(S_HEAD, S_TITLE, S_NUM, S_DATE, S_DT, S_PCT, S_INT, S_BOLD, S_MUTED, S_WRAP,
 S_GOOD, S_BAD, S_WARN, S_TXT) = range(1, 15)
NIVEL_STY = {"crit": S_BAD, "warn": S_WARN, "ok": S_GOOD, "info": S_TXT}
XML_BAD = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro"]
DIAS = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]


def xesc(s):
    return escape(XML_BAD.sub("", str(s)), quote=False)


def xl_col(n):
    s, n = "", n + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def xl_serial(dt):
    d = dt - datetime(1899, 12, 30)
    return d.days + d.seconds / 86400


def slug(s, default="dados"):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_") or default


def safe_sheet(name, used):
    n = re.sub(r"[\[\]:*?/\\]", " ", name).strip()[:31] or "Dados"
    base, k = n, 2
    while n.lower() in used:
        n = f"{base[:28]} {k}"
        k += 1
    used.add(n.lower())
    return n


def meta_status(gp):
    return "" if gp is None else "Atingida" if gp >= 100 else "Atenção" if gp >= 90 else "Abaixo"


def series_rows(app, dias=None):
    """Todos os indicadores com pontos e estatísticas (base de todos os exportadores)."""
    lim = ts_str(datetime.now() - timedelta(days=dias)) if dias else None
    out = []
    for s in app.db.q("SELECT * FROM series WHERE user_id=? ORDER BY categoria, nome", (app.user["id"],)):
        pts = app.points(s["id"])
        if lim:
            pts = [p for p in pts if p["ts"] >= lim]
        v = [p["valor"] for p in pts]
        out.append({"s": s, "pts": pts, "v": v, "d": describe(v) if v else None, "var": variation(v),
                    "gp": goal_pct(v[-1] if v else None, s["meta"], s["sentido"]),
                    "al": app.db.one("SELECT COUNT(*) c FROM alerts WHERE series_id=? AND lido=0", (s["id"],))["c"]})
    return out


class Fx:
    """Célula com fórmula (guarda o valor calculado para visualizadores sem motor de cálculo)."""

    def __init__(self, f, v=None, s=0):
        self.f, self.v, self.s = f, v, s


class Sheet:
    def __init__(self, name, widths=None, freeze=None, filt=None, grid=True):
        self.name, self.widths, self.freeze, self.filt, self.grid = name, widths or [], freeze, filt, grid
        self.rows, self.charts = [], []

    def add(self, row):
        self.rows.append(row)
        return len(self.rows)


def _xcell(ref, v):
    st = 0
    if isinstance(v, tuple):
        v, st = v
    if isinstance(v, Fx):
        sa = f' s="{v.s}"' if v.s else ""
        f = xesc(v.f)
        if isinstance(v.v, str):
            return f'<c r="{ref}"{sa} t="str"><f>{f}</f><v>{xesc(v.v)}</v></c>'
        if isinstance(v.v, (int, float)) and math.isfinite(v.v):
            return f'<c r="{ref}"{sa}><f>{f}</f><v>{v.v!r}</v></c>'
        return f'<c r="{ref}"{sa}><f>{f}</f></c>'
    if isinstance(v, datetime):
        st = st or (S_DT if (v.hour or v.minute) else S_DATE)
        v = xl_serial(v)
    sa = f' s="{st}"' if st else ""
    if v is None or v == "":
        return f'<c r="{ref}"{sa}/>' if st else ""
    if isinstance(v, bool):
        return f'<c r="{ref}"{sa} t="b"><v>{int(v)}</v></c>'
    if isinstance(v, (int, float)):
        return f'<c r="{ref}"{sa}><v>{v!r}</v></c>' if math.isfinite(v) else ""
    return f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">{xesc(v)}</t></is></c>'


XL_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def sheet_xml(sh, drawing=False):
    ncol = max([len(r) for r in sh.rows] + [1])
    o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         f'<worksheet xmlns="{XL_NS}" xmlns:r="{REL_NS}">',
         f'<dimension ref="A1:{xl_col(ncol - 1)}{max(1, len(sh.rows))}"/>']
    pane = ""
    if sh.freeze:
        fr, fc = sh.freeze
        ap = "bottomRight" if fr and fc else "bottomLeft" if fr else "topRight"
        xs = f' xSplit="{fc}"' if fc else ""
        ys = f' ySplit="{fr}"' if fr else ""
        pane = (f'<pane{xs}{ys} topLeftCell="{xl_col(fc)}{fr + 1}" activePane="{ap}" state="frozen"/>'
                f'<selection pane="{ap}"/>')
    grid = "" if sh.grid else ' showGridLines="0"'
    o.append(f'<sheetViews><sheetView{grid} workbookViewId="0">{pane}</sheetView></sheetViews>'
             '<sheetFormatPr defaultRowHeight="15"/>')
    if sh.widths:
        o.append("<cols>" + "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
                                    for i, w in enumerate(sh.widths)) + "</cols>")
    o.append("<sheetData>")
    for i, row in enumerate(sh.rows, 1):
        cells = "".join(_xcell(f"{xl_col(j)}{i}", v) for j, v in enumerate(row))
        o.append(f'<row r="{i}">{cells}</row>' if cells else f'<row r="{i}"/>')
    o.append("</sheetData>")
    if sh.filt:
        o.append(f'<autoFilter ref="{sh.filt}"/>')
    o.append('<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
    if drawing:
        o.append('<drawing r:id="rId1"/>')
    return "".join(o) + "</worksheet>"


def _font(extra, sz, color):
    return f'<font>{extra}<sz val="{sz}"/><color rgb="FF{color}"/><name val="Segoe UI"/><family val="2"/></font>'


STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<styleSheet xmlns="{XL_NS}">'
    '<numFmts count="5"><numFmt numFmtId="164" formatCode="#,##0.00"/><numFmt numFmtId="165" formatCode="dd/mm/yyyy"/>'
    '<numFmt numFmtId="166" formatCode="dd/mm/yyyy\\ hh:mm"/><numFmt numFmtId="167" formatCode="0.0%"/>'
    '<numFmt numFmtId="168" formatCode="#,##0"/></numFmts>'
    '<fonts count="8">' + _font("", 10, "201F1E") + _font("<b/>", 10, "FFFFFF") + _font("<b/>", 16, "1B2838")
    + _font("<b/>", 10, "201F1E") + _font("", 9, "605E5C") + _font("<b/>", 10, "0E700E")
    + _font("<b/>", 10, "A4262C") + _font("<b/>", 10, "8A6100") + '</fonts>'
    '<fills count="7"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1B2838"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F2F1"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDFF6DD"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFDE7E9"/><bgColor indexed="64"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF4CE"/><bgColor indexed="64"/></patternFill></fill></fills>'
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFE1DFDD"/></bottom><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="15">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
    '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
    '<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
    '<xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
    '<xf numFmtId="168" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">'
    '<alignment vertical="top" wrapText="1"/></xf>'
    '<xf numFmtId="0" fontId="5" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="7" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')

C_NS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        f'xmlns:r="{REL_NS}"')


def chart_xml(ch):
    """ch: dict(kind line|bar, title, name, cat, val, color, cat_fmt, val_fmt)"""
    col = ch.get("color", "0F6CBD")
    cat_tag = "numRef" if ch["kind"] == "line" else "strRef"
    ser = (f'<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>{xesc(ch["name"])}</c:v></c:tx>')
    if ch["kind"] == "line":
        ser += (f'<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:round/></a:ln></c:spPr>'
                '<c:marker><c:symbol val="none"/></c:marker>')
    else:
        ser += f'<c:spPr><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>'
    ser += (f'<c:cat><c:{cat_tag}><c:f>{xesc(ch["cat"])}</c:f></c:{cat_tag}></c:cat>'
            f'<c:val><c:numRef><c:f>{xesc(ch["val"])}</c:f></c:numRef></c:val>')
    ser += '<c:smooth val="0"/></c:ser>' if ch["kind"] == "line" else "</c:ser>"
    if ch["kind"] == "line":
        plot = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{ser}<c:marker val="1"/>'
                '<c:axId val="10"/><c:axId val="20"/></c:lineChart>')
    else:
        plot = (f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{ser}'
                '<c:gapWidth val="60"/><c:axId val="10"/><c:axId val="20"/></c:barChart>')
    cat_fmt = ch.get("cat_fmt", "General")
    axes = (f'<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
            f'<c:axPos val="b"/><c:numFmt formatCode="{cat_fmt}" sourceLinked="0"/><c:majorTickMark val="none"/>'
            '<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="20"/><c:crosses val="autoZero"/>'
            '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
            '<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/>' + ('<c:min val="0"/>' if ch["kind"] == "bar" else '') + '</c:scaling><c:delete val="0"/>'
            '<c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E1DFDD"/>'
            f'</a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="{ch.get("val_fmt", "General")}" sourceLinked="0"/>'
            '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="10"/>'
            '<c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<c:chartSpace {C_NS}><c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr>'
            f'<a:r><a:rPr lang="pt-BR" sz="1200" b="1"/><a:t>{xesc(ch["title"])}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
            f'<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>{plot}{axes}</c:plotArea>'
            '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>')


def drawing_xml(n):
    anchors = []
    for i in range(n):
        c0, r0 = (i % 2) * 9 + 3, (i // 2) * 17 + 2
        anchors.append(
            f'<xdr:twoCellAnchor><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{c0 + 8}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0 + 16}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{i + 2}" name="Gráfico {i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId{i + 1}"/></a:graphicData>'
            '</a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL_NS}">' + "".join(anchors) + "</xdr:wsDr>")


def _rels(items):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            "".join(f'<Relationship Id="{i}" Type="{REL_NS}/{t}" Target="{tg}"/>' for i, t, tg in items) +
            "</Relationships>")


def write_xlsx(path, sheets):
    files, ct, nchart, ndraw = {}, [], 0, 0
    wb_sheets, wb_rels = [], []
    for i, sh in enumerate(sheets, 1):
        files[f"xl/worksheets/sheet{i}.xml"] = sheet_xml(sh, bool(sh.charts))
        ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        wb_sheets.append(f'<sheet name="{escape(sh.name)}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append((f"rId{i}", "worksheet", f"worksheets/sheet{i}.xml"))
        if sh.charts:
            ndraw += 1
            files[f"xl/worksheets/_rels/sheet{i}.xml.rels"] = _rels([("rId1", "drawing", f"../drawings/drawing{ndraw}.xml")])
            files[f"xl/drawings/drawing{ndraw}.xml"] = drawing_xml(len(sh.charts))
            crel = []
            for k, ch in enumerate(sh.charts, 1):
                nchart += 1
                files[f"xl/charts/chart{nchart}.xml"] = chart_xml(ch)
                crel.append((f"rId{k}", "chart", f"../charts/chart{nchart}.xml"))
                ct.append(f'<Override PartName="/xl/charts/chart{nchart}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
            files[f"xl/drawings/_rels/drawing{ndraw}.xml.rels"] = _rels(crel)
            ct.append(f'<Override PartName="/xl/drawings/drawing{ndraw}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
    wb_rels.append((f"rId{len(sheets) + 1}", "styles", "styles.xml"))
    files["xl/styles.xml"] = STYLES_XML
    files["xl/workbook.xml"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                f'<workbook xmlns="{XL_NS}" xmlns:r="{REL_NS}"><bookViews><workbookView/></bookViews>'
                                f'<sheets>{"".join(wb_sheets)}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
    files["xl/_rels/workbook.xml.rels"] = _rels(wb_rels)
    files["_rels/.rels"] = _rels([("rId1", "officeDocument", "xl/workbook.xml")])
    files["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + "".join(ct) + "</Types>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))
        for name, data in files.items():
            z.writestr(name, data)


def _head(cols):
    return [(c, S_HEAD) for c in cols]


def build_xlsx(app, path):
    """Pasta de trabalho Excel: Resumo, Indicadores (com fórmulas), Gráficos nativos, Medições, Alertas e dados externos."""
    e, st, u = app.company(), app.summary(), app.user
    hit, tot = app.goal_stats()
    nds = app.db.one("SELECT COUNT(*) c FROM datasets WHERE user_id=?", (u["id"],))["c"]
    rs, used, sheets = series_rows(app), set(), []

    # --- Resumo
    sh = Sheet(safe_sheet("Resumo", used), [26, 46, 100], grid=False)
    sh.add([("Relatório de indicadores", S_TITLE)])
    sh.add([(" · ".join(x for x in (e["nome"], e["setor"], e["porte"], e["cidade"]) if x) or "Empresa", S_MUTED)])
    sh.add([(f"Gerado em {datetime.now():%d/%m/%Y %H:%M} por {u['nome']}", S_MUTED)])
    sh.add([])
    sh.add(_head(["Indicador-chave", "Valor"]))
    for k, val, sty in (("Indicadores", st["series"], S_INT), ("Medições", st["pontos"], S_INT),
                        ("Alertas ativos", st["alertas"], S_INT), ("Metas batidas", f"{hit} de {tot}", S_TXT),
                        ("Dados externos (conjuntos)", nds, S_INT), ("Índice de saúde", st["saude"] / 100, S_PCT)):
        sh.add([(k, S_TXT), (val, sty)])
    sh.add([])
    sh.add(_head(["Nível", "Assunto", "Detalhe"]))
    for it in app.insights():
        sh.add([(NIVEL_TXT[it["nivel"]], NIVEL_STY[it["nivel"]]), (it["titulo"], S_WRAP), (it["texto"], S_WRAP)])
    sheets.append(sh)

    # --- Indicadores (com fórmulas)
    sh = Sheet(safe_sheet("Indicadores", used), [14, 28, 9, 13, 13, 12, 13, 9, 11, 12, 12, 12, 12, 12, 12, 10, 9],
               freeze=(4, 2), grid=False)
    sh.add([("Indicadores e metas", S_TITLE)])
    sh.add([("Variação e % da meta são fórmulas do Excel: altere meta ou valores e elas recalculam.", S_MUTED)])
    sh.add([])
    sh.add(_head(["Categoria", "Indicador", "Unidade", "Último", "Anterior", "Variação", "Meta", "Sentido",
                  "% da meta", "Status", "Menor valor", "Maior valor", "Média", "Valor do meio", "Variação típica", "Medições", "Alertas"]))
    gp_rows = []
    for r in rs:
        s, v, d = r["s"], r["v"], r["d"]
        if not d:
            continue
        n = len(sh.rows) + 1
        var = (v[-1] - v[-2]) / abs(v[-2]) if len(v) >= 2 and v[-2] != 0 else ""
        gp = r["gp"]
        sty = S_GOOD if gp is not None and gp >= 100 else S_WARN if gp is not None and gp >= 90 else S_BAD
        sh.add([(s["categoria"] or "", S_TXT), (s["nome"], S_BOLD), (s["unidade"] or "", S_TXT), (v[-1], S_NUM),
                (v[-2] if len(v) >= 2 else None, S_NUM),
                Fx(f'IF(OR(E{n}="",E{n}=0),"",(D{n}-E{n})/ABS(E{n}))', var, S_PCT),
                (s["meta"], S_NUM), (s["sentido"] or "maior", S_TXT),
                Fx(f'IF(OR(G{n}="",D{n}=0),"",IF(H{n}="menor",G{n}/D{n},D{n}/G{n}))', gp / 100 if gp is not None else "", S_PCT),
                (meta_status(gp), sty if gp is not None else S_TXT),
                (d["min"], S_NUM), (d["max"], S_NUM), (d["media"], S_NUM), (d["mediana"], S_NUM), (d["dp"], S_NUM),
                (d["n"], S_INT), (r["al"], S_INT)])
        if gp is not None:
            gp_rows.append((s["nome"], gp / 100))
    sh.filt = f"A4:Q{max(5, len(sh.rows))}"
    sheets.append(sh)

    # --- Medições (formato longo, ideal para tabela dinâmica / Power BI)
    med = Sheet(safe_sheet("Medicoes", used), [28, 18, 14, 10], freeze=(4, 0), grid=False)
    med.add([("Medições", S_TITLE)])
    med.add([("Uma linha por medição — pronto para tabela dinâmica.", S_MUTED)])
    med.add([])
    med.add(_head(["Indicador", "Data", "Valor", "Unidade"]))
    ranges = {}
    for r in rs:
        if not r["pts"]:
            continue
        start = len(med.rows) + 1
        for p in r["pts"]:
            try:
                dt = datetime.strptime(p["ts"], "%Y-%m-%d %H:%M")
            except ValueError:
                dt = None
            med.add([(r["s"]["nome"], S_TXT), (dt, S_DT), (p["valor"], S_NUM), (r["s"]["unidade"] or "", S_TXT)])
        ranges[r["s"]["id"]] = (start, len(med.rows))
    med.filt = f"A4:D{max(5, len(med.rows))}"

    # --- Gráficos nativos do Excel
    gr = Sheet(safe_sheet("Graficos", used), [30, 12], grid=False)
    gr.add([("Gráficos", S_TITLE)])
    gr.add([("Gráficos nativos do Excel ligados às abas Medicoes e Graficos.", S_MUTED)])
    gr.add([])
    gr.add(_head(["Indicador (com meta)", "% da meta"]))
    q = lambda name: "'" + name.replace("'", "''") + "'"
    for nome, pct in gp_rows:
        gr.add([(nome, S_TXT), (pct, S_PCT)])
    if gp_rows:
        gr.charts.append({"kind": "bar", "title": "Atingimento das metas", "name": "% da meta",
                          "cat": f"{q(gr.name)}!$A$5:$A${4 + len(gp_rows)}", "val": f"{q(gr.name)}!$B$5:$B${4 + len(gp_rows)}",
                          "color": "0F6CBD", "val_fmt": "0%"})
    for k, r in enumerate(x for x in rs if x["s"]["id"] in ranges and len(x["pts"]) >= 2):
        a, b = ranges[r["s"]["id"]]
        gr.charts.append({"kind": "line", "title": r["s"]["nome"], "name": r["s"]["nome"],
                          "cat": f"{q(med.name)}!$B${a}:$B${b}", "val": f"{q(med.name)}!$C${a}:$C${b}",
                          "color": ["0F6CBD", "107C10", "D83B01", "5C2D91", "038387", "C19C00"][k % 6], "cat_fmt": "dd/mm"})
        if len(gr.charts) >= 13:
            break
    sheets.append(gr)
    sheets.append(med)

    # --- Alertas
    al = Sheet(safe_sheet("Alertas", used), [18, 28, 12, 12, 70, 8], freeze=(4, 0), grid=False)
    al.add([("Alertas", S_TITLE)])
    al.add([])
    al.add([])
    al.add(_head(["Data", "Indicador", "Nível", "Tipo", "Detalhe", "Lido"]))
    sev_sty = {"crítico": S_BAD, "alto": S_WARN, "atenção": S_WARN}
    for r in app.db.q("""SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id
                         WHERE a.user_id=? ORDER BY a.ts DESC""", (u["id"],)):
        try:
            dt = datetime.strptime(r["ts"], "%Y-%m-%d %H:%M")
        except (ValueError, TypeError):
            dt = None
        al.add([(dt, S_DT), (r["sn"], S_TXT), (r["sev"], sev_sty.get(r["sev"], S_TXT)), (r["tipo"], S_TXT),
                (r["msg"], S_WRAP), ("sim" if r["lido"] else "não", S_TXT)])
    al.filt = f"A4:F{max(5, len(al.rows))}"
    sheets.append(al)

    # --- Dados externos: uma aba por conjunto (cabeçalho na linha 1, pronto para Power Query)
    for ds in app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id", (u["id"],)):
        meta, cols, rows = load_dataset(app.db, ds["id"], 200000)
        if not meta:
            continue
        d = Sheet(safe_sheet("DS " + meta["nome"], used), [max(12, min(40, len(c["nome"]) + 4)) for c in cols],
                  freeze=(1, 0))
        d.add(_head([c["nome"] for c in cols]))
        for r in rows:
            row = []
            for v, c in zip(r, cols):
                if v is None:
                    row.append(None)
                elif c["tipo"] == "num":
                    row.append((v, S_NUM))
                elif c["tipo"] == "data":
                    try:
                        row.append(datetime.strptime(v, "%Y-%m-%d %H:%M"))
                    except ValueError:
                        row.append(v)
                else:
                    row.append(v)
            d.add(row)
        d.filt = f"A1:{xl_col(max(0, len(cols) - 1))}{max(2, len(d.rows))}"
        sheets.append(d)
    write_xlsx(path, sheets)
    return path


# ----------------------------------------------------------------------------
# Pacote Power BI (modelo estrela em CSV + Power Query + DAX + atalho .pbids)
# ----------------------------------------------------------------------------
def _write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def _m_query(nome, pasta, tipos):
    ty = ", ".join(f'{{"{c}", {t}}}' for c, t in tipos)
    return (f"// ===== Consulta: {nome} =====\n"
            "let\n"
            f'    Origem = Csv.Document(File.Contents("{pasta}{nome}.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),\n'
            "    Cabecalho = Table.PromoteHeaders(Origem, [PromoteAllScalars=true]),\n"
            f'    Tipos = Table.TransformColumnTypes(Cabecalho, {{{ty}}}, "en-US")\n'
            "in\n    Tipos\n")


DAX_MEASURES = """// ===== Medidas DAX (Power BI Desktop > Modelagem > Nova medida) =====
// Cole uma por vez. Tabelas esperadas: fato_medicoes, dim_indicadores, fato_alertas, dim_calendario

Total de Medições = COUNTROWS(fato_medicoes)

Valor Total = SUM(fato_medicoes[valor])

Valor Médio = AVERAGE(fato_medicoes[valor])

Valor Máximo = MAX(fato_medicoes[valor])

Valor Mínimo = MIN(fato_medicoes[valor])

Última Data = MAX(fato_medicoes[data])

Último Valor =
VAR _ultima = MAX(fato_medicoes[data_hora])
RETURN CALCULATE(AVERAGE(fato_medicoes[valor]), fato_medicoes[data_hora] = _ultima)

Meta = AVERAGE(dim_indicadores[meta])

% da Meta = DIVIDE([Último Valor], [Meta])

Alertas Ativos = CALCULATE(COUNTROWS(fato_alertas), fato_alertas[lido] = 0)

Alertas Críticos = CALCULATE(COUNTROWS(fato_alertas), fato_alertas[nivel] = "crítico")

Valor Mês Anterior = CALCULATE([Valor Médio], DATEADD(dim_calendario[data], -1, MONTH))

Variação vs Mês Anterior = DIVIDE([Valor Médio] - [Valor Mês Anterior], [Valor Mês Anterior])

Média Móvel 7 Dias =
AVERAGEX(DATESINPERIOD(dim_calendario[data], MAX(dim_calendario[data]), -7, DAY), [Valor Médio])

Desvio Padrão = STDEV.S(fato_medicoes[valor])

Fora do Padrão (±2σ) =
VAR _m = [Valor Médio]
VAR _s = [Desvio Padrão]
RETURN COUNTROWS(FILTER(fato_medicoes, ABS(fato_medicoes[valor] - _m) > 2 * _s))
"""


def build_powerbi_pack(app, folder):
    """Cria a pasta do pacote e devolve o caminho. Não depende do Power BI estar instalado."""
    os.makedirs(folder, exist_ok=True)
    pasta = os.path.abspath(folder) + os.sep
    u, e = app.user, app.company()
    rs = series_rows(app)
    ids = {r["s"]["id"]: i for i, r in enumerate(rs, 1)}
    queries = []
    # dimensão de indicadores
    _write_csv(os.path.join(folder, "dim_indicadores.csv"),
               ["indicador_id", "indicador", "categoria", "unidade", "sentido", "meta", "limite_min", "limite_max"],
               [[ids[r["s"]["id"]], r["s"]["nome"], r["s"]["categoria"] or "", r["s"]["unidade"] or "",
                 r["s"]["sentido"] or "maior", r["s"]["meta"] if r["s"]["meta"] is not None else "",
                 r["s"]["lmin"] if r["s"]["lmin"] is not None else "", r["s"]["lmax"] if r["s"]["lmax"] is not None else ""]
                for r in rs])
    queries.append(("dim_indicadores", [("indicador_id", "Int64.Type"), ("indicador", "type text"), ("categoria", "type text"),
                                        ("unidade", "type text"), ("sentido", "type text"), ("meta", "type number"),
                                        ("limite_min", "type number"), ("limite_max", "type number")]))
    # fato de medições
    rows, days = [], []
    for r in rs:
        for p in r["pts"]:
            dtm = p["ts"] + ":00"
            rows.append([ids[r["s"]["id"]], dtm, p["ts"][:10], p["valor"]])
            days.append(p["ts"][:10])
    _write_csv(os.path.join(folder, "fato_medicoes.csv"), ["indicador_id", "data_hora", "data", "valor"], rows)
    queries.append(("fato_medicoes", [("indicador_id", "Int64.Type"), ("data_hora", "type datetime"),
                                      ("data", "type date"), ("valor", "type number")]))
    # fato de alertas
    arows = [[r["id"], ids.get(r["series_id"], ""), r["ts"] + ":00" if r["ts"] else "", r["sev"], r["tipo"], r["msg"], r["lido"]]
             for r in app.db.q("SELECT * FROM alerts WHERE user_id=? ORDER BY ts", (u["id"],))]
    _write_csv(os.path.join(folder, "fato_alertas.csv"),
               ["alerta_id", "indicador_id", "data_hora", "nivel", "tipo", "detalhe", "lido"], arows)
    queries.append(("fato_alertas", [("alerta_id", "Int64.Type"), ("indicador_id", "Int64.Type"), ("data_hora", "type datetime"),
                                     ("nivel", "type text"), ("tipo", "type text"), ("detalhe", "type text"), ("lido", "Int64.Type")]))
    # calendário
    today = datetime.now().date()
    d0 = datetime.strptime(min(days), "%Y-%m-%d").date() if days else today - timedelta(days=30)
    d1 = max(datetime.strptime(max(days), "%Y-%m-%d").date() if days else today, today)
    d0 = max(d0, d1 - timedelta(days=3660))
    cal, d = [], d0
    while d <= d1:
        iso = d.isocalendar()
        cal.append([d.isoformat(), d.year, (d.month - 1) // 3 + 1, d.month, MESES[d.month - 1], d.day,
                    d.isoweekday(), DIAS[d.weekday()], iso[1], f"{d.year}-{d.month:02d}"])
        d += timedelta(days=1)
    _write_csv(os.path.join(folder, "dim_calendario.csv"),
               ["data", "ano", "trimestre", "mes_num", "mes", "dia", "dia_semana_num", "dia_semana", "semana_iso", "ano_mes"], cal)
    queries.append(("dim_calendario", [("data", "type date"), ("ano", "Int64.Type"), ("trimestre", "Int64.Type"),
                                       ("mes_num", "Int64.Type"), ("mes", "type text"), ("dia", "Int64.Type"),
                                       ("dia_semana_num", "Int64.Type"), ("dia_semana", "type text"),
                                       ("semana_iso", "Int64.Type"), ("ano_mes", "type text")]))
    # análise geral
    _write_csv(os.path.join(folder, "insights.csv"), ["nivel", "assunto", "detalhe"],
               [[NIVEL_TXT[i["nivel"]], i["titulo"], i["texto"]] for i in app.insights()])
    queries.append(("insights", [("nivel", "type text"), ("assunto", "type text"), ("detalhe", "type text")]))
    # dados externos
    names = {"fato_medicoes", "dim_indicadores", "fato_alertas", "dim_calendario", "insights"}
    for ds in app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id", (u["id"],)):
        meta, cols, drows = load_dataset(app.db, ds["id"], 500000)
        if not meta:
            continue
        nm, k = "dados_" + slug(meta["nome"]), 2
        while nm in names:
            nm = f"dados_{slug(meta['nome'])}_{k}"
            k += 1
        names.add(nm)
        hdr = [slug(c["nome"], f"coluna{j + 1}") for j, c in enumerate(cols)]
        for j in range(len(hdr)):  # nomes de coluna únicos
            while hdr.count(hdr[j]) > 1:
                hdr[j] += "_"
        out = [[(v + ":00") if (v is not None and c["tipo"] == "data") else ("" if v is None else v)
                for v, c in zip(r, cols)] for r in drows]
        _write_csv(os.path.join(folder, nm + ".csv"), hdr, out)
        mt = {"num": "type number", "data": "type datetime", "cat": "type text"}
        queries.append((nm, [(h, mt[c["tipo"]]) for h, c in zip(hdr, cols)]))
    with open(os.path.join(folder, "consultas_power_query.txt"), "w", encoding="utf-8") as f:
        f.write("COMO USAR: no Power BI Desktop vá em Obter dados > Consulta em branco > Editor Avançado,\n"
                "apague o conteúdo e cole UMA consulta abaixo (da linha 'let' até 'in Tipos'). Renomeie a consulta\n"
                "com o nome indicado e repita para as demais. (Alternativa mais rápida: Obter dados > Pasta.)\n\n")
        for nm, tipos in queries:
            f.write(_m_query(nm, pasta, tipos) + "\n")
    with open(os.path.join(folder, "medidas.dax"), "w", encoding="utf-8") as f:
        f.write(DAX_MEASURES)
    with open(os.path.join(folder, "abrir_no_power_bi.pbids"), "w", encoding="utf-8") as f:
        json.dump({"version": "0.1", "connections": [{"details": {"protocol": "folder", "address": {"path": os.path.abspath(folder)}},
                                                      "mode": "Import"}]}, f, indent=2)
    with open(os.path.join(folder, "LEIA-ME.txt"), "w", encoding="utf-8") as f:
        f.write(f"""PACOTE POWER BI — {e['nome'] or 'Empresa'}  ({datetime.now():%d/%m/%Y %H:%M})
Gerado pelo {APP_NAME} v{VERSION}

CONTEÚDO
  dim_indicadores.csv   um registro por indicador (categoria, unidade, meta, limites)
  fato_medicoes.csv     todas as medições (indicador_id, data_hora, data, valor)
  fato_alertas.csv      alertas gerados pelo monitor
  dim_calendario.csv    calendário completo (ano, trimestre, mês, dia da semana, semana ISO)
  insights.csv          conclusões da análise geral
  dados_*.csv           um arquivo por conjunto de dados externos importado
  consultas_power_query.txt   consultas M com os tipos de coluna já definidos
  medidas.dax           medidas prontas (total, média, última, % da meta, média móvel, ±2σ...)
  abrir_no_power_bi.pbids     atalho que abre o Power BI Desktop já apontando para esta pasta

PASSO A PASSO (2 minutos)
  1. Dê duplo clique em abrir_no_power_bi.pbids (ou: Power BI Desktop > Obter dados > Pasta).
  2. Selecione "Combinar e Transformar"/"Carregar" para cada CSV desejado.
     Dica: para tipos corretos, use as consultas de consultas_power_query.txt.
  3. Modelo > crie as relações (muitos para um):
        fato_medicoes[indicador_id]  ->  dim_indicadores[indicador_id]
        fato_medicoes[data]          ->  dim_calendario[data]
        fato_alertas[indicador_id]   ->  dim_indicadores[indicador_id]
  4. Cole as medidas de medidas.dax (Modelagem > Nova medida).
  5. Monte o painel: cartões (Último Valor, % da Meta, Alertas Ativos), linha (data x Valor Médio),
     segmentação por categoria e por mês.

OBSERVAÇÕES
  - Arquivos .pbix só são gerados pelo próprio Power BI Desktop; por isso este pacote entrega os dados e o
    modelo prontos para carregar. Se mover a pasta, ajuste o caminho no início de cada consulta M.
  - O Excel exportado pelo app (aba Medicoes) também pode ser carregado em Obter dados > Pasta de trabalho do Excel.
  - Atualizar: gere o pacote de novo na mesma pasta e clique em "Atualizar" no Power BI.
""")
    return folder


# ----------------------------------------------------------------------------
# Word (.docx), JSON e CSV
# ----------------------------------------------------------------------------
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _wrun(text, bold=False, color=None, size=None):
    rpr = ("<w:b/>" if bold else "") + (f'<w:color w:val="{color}"/>' if color else "") + (f'<w:sz w:val="{size}"/>' if size else "")
    rpr = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{xesc(text)}</w:t></w:r>'


def _wpara(runs, style=None):
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{ppr}{runs}</w:p>"


def _wtable(headers, rows, widths=None):
    n, total = len(headers), 9638
    w = widths or [total // n] * n

    def cell(t, wd, head=False):
        shd = '<w:shd w:val="clear" w:color="auto" w:fill="1B2838"/>' if head else ""
        run = _wrun(t, True, "FFFFFF", 18) if head else _wrun(t, False, None, 18)
        return f'<w:tc><w:tcPr><w:tcW w:w="{wd}" w:type="dxa"/>{shd}</w:tcPr><w:p>{run}</w:p></w:tc>'

    grid = "".join(f'<w:gridCol w:w="{x}"/>' for x in w)
    out = [f'<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="{sum(w)}" w:type="dxa"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>',
           "<w:tr>" + "".join(cell(h, w[i], True) for i, h in enumerate(headers)) + "</w:tr>"]
    for r in rows:
        out.append("<w:tr>" + "".join(cell("" if c is None else str(c), w[i]) for i, c in enumerate(r)) + "</w:tr>")
    return "".join(out) + "</w:tbl>" + _wpara("")


DOCX_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:styles xmlns:w="{W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>'
    '<w:sz w:val="20"/><w:lang w:val="pt-BR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="264" w:lineRule="auto"/>'
    '</w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="1B2838"/><w:sz w:val="44"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="320" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="0F6CBD"/><w:sz w:val="28"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="1B2838"/><w:sz w:val="24"/></w:rPr></w:style>'
    '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>'
    + "".join(f'<w:{k} w:val="single" w:sz="4" w:space="0" w:color="C8C6C4"/>' for k in ("top", "left", "bottom", "right", "insideH", "insideV"))
    + '</w:tblBorders><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>')


def build_docx(app, path, title=""):
    e, st, u = app.company(), app.summary(), app.user
    hit, tot = app.goal_stats()
    title = title.strip() or f"Relatório de indicadores — {e['nome'] or 'Empresa'}"
    cor = {"crit": "A4262C", "warn": "8A6100", "ok": "0E700E", "info": "0F6CBD"}
    b = [_wpara(_wrun(title), "Title"),
         _wpara(_wrun(" · ".join(x for x in (e["nome"], e["setor"], e["porte"], e["cidade"]) if x), False, "605E5C")),
         _wpara(_wrun(f"Gerado em {datetime.now():%d/%m/%Y %H:%M} por {u['nome']}", False, "605E5C", 18)),
         _wpara(_wrun("Resumo executivo"), "Heading1"),
         _wtable(["Indicador", "Valor"], [["Indicadores monitorados", st["series"]], ["Medições registradas", st["pontos"]],
                                          ["Alertas ativos", f"{st['alertas']} ({st['crit']} críticos, {st['alto']} altos)"],
                                          ["Metas batidas", f"{hit} de {tot}"], ["Índice de saúde", f"{st['saude']}%"]],
                 [4819, 4819]),
         _wpara(_wrun("O que os números dizem"), "Heading1")]
    ins = app.insights()
    for it in ins[:25]:
        b.append(_wpara(_wrun(f"{NIVEL_TXT[it['nivel']].upper()}  ", True, cor[it["nivel"]], 18) + _wrun(it["titulo"], True) +
                        _wrun(" — " + it["texto"], False, "605E5C")))
    if not ins:
        b.append(_wpara(_wrun("Sem conclusões ainda: adicione medições ou dados externos.")))
    b.append(_wpara(_wrun("Indicadores"), "Heading1"))
    rows = []
    for r in series_rows(app):
        d = r["d"]
        if d:
            s = r["s"]
            rows.append([s["nome"], fmt(d["ultimo"]), f"{arrow(r['var'])} {fmt(abs(r['var']), 1)}%" if r["var"] is not None else "—",
                         fmt(s["meta"]) if s["meta"] is not None else "—", f"{fmt(r['gp'], 0)}%" if r["gp"] is not None else "—",
                         fmt(d["media"]), fmt(d["dp"]), r["al"]])
    b.append(_wtable(["Indicador", "Último", "Variação", "Meta", "% meta", "Média", "Variação típica", "Alertas"], rows,
                     [2438, 1000, 1100, 1000, 900, 1100, 1100, 1000]) if rows else _wpara(_wrun("Nenhum indicador com medições.")))
    arows = [[ts_show(r["ts"]), r["sn"], r["sev"], r["msg"]] for r in app.db.q(
        """SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id
           WHERE a.user_id=? AND a.lido=0 ORDER BY a.ts DESC LIMIT 30""", (u["id"],))]
    b.append(_wpara(_wrun("Alertas ativos"), "Heading1"))
    b.append(_wtable(["Data", "Indicador", "Nível", "Detalhe"], arows, [1500, 2200, 1000, 4938]) if arows
             else _wpara(_wrun("Nenhum alerta ativo.")))
    dsl = app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id", (u["id"],))
    if dsl:
        b.append(_wpara(_wrun("Dados externos"), "Heading1"))
    for ds in dsl:
        meta, cols, drows = load_dataset(app.db, ds["id"], 50000)
        if not meta or not drows:
            continue
        prof = profile_columns(cols, drows)
        comp = 100 - sum(p["vazios"] for p in prof) / (len(drows) * len(cols)) * 100
        b.append(_wpara(_wrun(meta["nome"]), "Heading2"))
        b.append(_wpara(_wrun(f"{len(drows)} linhas · {len(cols)} colunas · completude {fmt(comp, 0)}% · fonte {meta['fonte'] or '—'}", False, "605E5C")))
        b.append(_wtable(["Coluna", "Tipo", "Vazios", "Resumo"], [[p["nome"], TIPO_NOME[p["tipo"]], f"{fmt(p['vazios'] / p['n'] * 100, 0)}%", p["resumo"]]
                                                                   for p in prof[:25]], [2000, 900, 900, 5838]))
        for it in analyze_dataset(meta["nome"], cols, drows)[:6]:
            b.append(_wpara(_wrun(it["titulo"], True) + _wrun(" — " + it["texto"], False, "605E5C")))
    if e["metas"]:
        b += [_wpara(_wrun("Metas e observações"), "Heading1"), _wpara(_wrun(e["metas"]))]
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" '
            'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           f'<w:document xmlns:w="{W_NS}"><w:body>{"".join(b)}{sect}</w:body></w:document>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                   '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')
        z.writestr("_rels/.rels", _rels([("rId1", "officeDocument", "word/document.xml")]))
        z.writestr("word/_rels/document.xml.rels", _rels([("rId1", "styles", "styles.xml")]))
        z.writestr("word/document.xml", doc)
        z.writestr("word/styles.xml", DOCX_STYLES)
    return path


def build_json(app):
    e, u = app.company(), app.user
    data = {"gerado_em": ts_str(datetime.now()), "app": f"{APP_NAME} {VERSION}",
            "empresa": {k: e[k] for k in ("nome", "cnpj", "setor", "porte", "cidade", "responsavel", "funcionarios", "metas")},
            "resumo": app.summary(), "analise": app.insights(), "indicadores": [], "alertas": [], "dados_externos": []}
    for r in series_rows(app):
        s, d = r["s"], r["d"]
        data["indicadores"].append({
            "nome": s["nome"], "categoria": s["categoria"], "unidade": s["unidade"], "sentido": s["sentido"],
            "meta": s["meta"], "limite_min": s["lmin"], "limite_max": s["lmax"],
            "estatisticas": ({k: d[k] for k in ("n", "media", "mediana", "dp", "cv", "min", "max", "ultimo")} if d else None),
            "pct_meta": r["gp"], "medicoes": [{"data": p["ts"], "valor": p["valor"]} for p in r["pts"]]})
    for r in app.db.q("""SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id WHERE a.user_id=? ORDER BY a.ts DESC""", (u["id"],)):
        data["alertas"].append({"data": r["ts"], "indicador": r["sn"], "nivel": r["sev"], "tipo": r["tipo"], "detalhe": r["msg"], "lido": bool(r["lido"])})
    for ds in app.db.q("SELECT id FROM datasets WHERE user_id=? ORDER BY id", (u["id"],)):
        meta, cols, rows = load_dataset(app.db, ds["id"], 50000)
        if meta:
            data["dados_externos"].append({"nome": meta["nome"], "fonte": meta["fonte"], "colunas": cols,
                                           "perfil": [{k: p[k] for k in ("nome", "tipo", "vazios", "unicos", "resumo")} for p in profile_columns(cols, rows)],
                                           "linhas": rows})
    return data


def export_csvs(app, folder):
    """Três CSVs prontos para Excel brasileiro (; e vírgula decimal)."""
    br = lambda x: str(x).replace(".", ",") if isinstance(x, float) else x
    os.makedirs(folder, exist_ok=True)
    rs = series_rows(app)
    with open(os.path.join(folder, "indicadores_resumo.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["indicador", "categoria", "unidade", "ultimo", "variacao_pct", "meta", "pct_meta", "media", "desvio", "medicoes", "alertas"])
        for r in rs:
            d, s = r["d"], r["s"]
            if d:
                w.writerow([s["nome"], s["categoria"] or "", s["unidade"] or "", br(d["ultimo"]),
                            br(round(r["var"], 2)) if r["var"] is not None else "", br(s["meta"]) if s["meta"] is not None else "",
                            br(round(r["gp"], 1)) if r["gp"] is not None else "", br(round(d["media"], 4)), br(round(d["dp"], 4)), d["n"], r["al"]])
    with open(os.path.join(folder, "medicoes.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["indicador", "data_hora", "valor"])
        for r in rs:
            for p in r["pts"]:
                w.writerow([r["s"]["nome"], p["ts"], br(p["valor"])])
    with open(os.path.join(folder, "alertas.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["data_hora", "indicador", "nivel", "tipo", "detalhe", "lido"])
        for r in app.db.q("""SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id WHERE a.user_id=? ORDER BY a.ts""", (app.user["id"],)):
            w.writerow([r["ts"], r["sn"], r["sev"], r["tipo"], r["msg"], r["lido"]])
    return folder


def open_file(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except OSError:
        pass


# ----------------------------------------------------------------------------
# Widgets
# ----------------------------------------------------------------------------
def label(parent, text="", size=10, bold=False, color=None, **kw):
    return tk.Label(parent, text=text, font=(FF, size, "bold" if bold else "normal"),
                    fg=color or C["text"], bg=kw.pop("bg", parent.cget("bg")), **kw)


class Btn(tk.Label):
    STY = {}  # preenchido por apply_theme()

    def __init__(self, parent, text, cmd, kind="primary", **kw):
        bg, fg, hv = self.STY[kind]
        super().__init__(parent, text=text, bg=bg, fg=fg, font=(FF, 10, "bold"),
                         padx=16, pady=8, cursor="hand2", **kw)
        self._bg, self._hv = bg, hv
        self.bind("<Enter>", lambda e: self.config(bg=self._hv))
        self.bind("<Leave>", lambda e: self.config(bg=self._bg))
        self.bind("<Button-1>", lambda e: cmd())


def entry(parent, var=None, show=None, width=28):
    return tk.Entry(parent, textvariable=var, show=show or "", width=width, bg=C["input"],
                    fg=C["text"], insertbackground=C["text"], relief="flat",
                    highlightthickness=1, highlightbackground=C["border"],
                    highlightcolor=C["accent"], font=(FF, 11))


def combo(parent, var, values, width=26, readonly=True):
    return ttk.Combobox(parent, textvariable=var, values=values, width=width,
                        state="readonly" if readonly else "normal", font=(FF, 10))


def check(parent, text, var):
    return tk.Checkbutton(parent, text=text, variable=var, bg=parent.cget("bg"), fg=C["muted"],
                          selectcolor=C["input"], activebackground=parent.cget("bg"),
                          activeforeground=C["text"], font=(FF, 9))


def field(parent, row, col, text, widget_factory, span=1):
    f = tk.Frame(parent, bg=parent.cget("bg"))
    f.grid(row=row, column=col, columnspan=span, sticky="ew", padx=6, pady=5)
    label(f, text, 9, color=C["muted"]).pack(anchor="w", pady=(0, 3))
    w = widget_factory(f)
    w.pack(fill="x", ipady=5 if isinstance(w, tk.Entry) else 0)
    return w


def panel(parent, **kw):
    return tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"], **kw)


def sort_tree(tree, col):
    """Ordena a tabela ao clicar no cabeçalho (números, datas e texto)."""
    last = getattr(tree, "_sort", (None, True))
    rev = (not last[1]) if last[0] == col else False
    tree._sort = (col, rev)

    def key(k):
        t = tree.set(k, col)
        try:
            return (0, datetime.strptime(t, "%d/%m/%y %H:%M").timestamp(), "")
        except ValueError:
            pass
        try:
            x = parse_num_loose(re.sub(r"[▲▼■]", "", t))
            if x is not None:
                return (0, x, "")
        except ValueError:
            pass
        return (1, 0, t.lower())

    for i, k in enumerate(sorted(tree.get_children(""), key=key, reverse=rev)):
        tree.move(k, "", i)


def make_tree(parent, cols, widths, height=8, hscroll=False):
    frame = tk.Frame(parent, bg=C["card"])
    tree = ttk.Treeview(frame, columns=[c[0] for c in cols], show="headings", height=height)
    for (cid, title), w in zip(cols, widths):
        tree.heading(cid, text=title, command=lambda c=cid: sort_tree(tree, c))
        tree.column(cid, width=w, anchor="w", stretch=not hscroll)
    if hscroll:
        hb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(xscrollcommand=hb.set)
        hb.pack(side="bottom", fill="x")
    sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    for sev, col in SEV_COLOR.items():
        tree.tag_configure(sev, foreground=col)
    tree.tag_configure("lido", foreground=C["muted"])
    return frame, tree


class Logo(tk.Canvas):
    """Marca do app: curva normal (o "sino" da estatística) com o ponto da média em destaque."""

    def __init__(self, master, size=32, bg=None, tile=None, fg="#ffffff", dot="#ffb900"):
        super().__init__(master, width=size, height=size, bg=bg or master.cget("bg"), highlightthickness=0)
        s = size
        self.create_rectangle(0, 0, s, s, fill=tile or C["accent"], outline="")
        pts = []
        for i in range(41):
            z = (i - 20) / 7.2
            pts += [s * 0.14 + i * s * 0.72 / 40, s * 0.76 - s * 0.5 * math.exp(-z * z / 2)]
        self.create_line(*pts, fill=fg, width=max(2, s // 13), smooth=True)
        self.create_line(s * 0.14, s * 0.76, s * 0.86, s * 0.76, fill=fg, width=max(1, s // 22))
        r = s * 0.075
        self.create_oval(s * 0.5 - r, s * 0.26 - r, s * 0.5 + r, s * 0.26 + r, fill=dot, outline="")


def bind_tree(w, seq, fn):
    w.bind(seq, fn)
    for c in w.winfo_children():
        bind_tree(c, seq, fn)


class Scroll(tk.Frame):
    """Área com rolagem vertical (roda do mouse funciona sobre os filhos)."""

    def __init__(self, master, bg=None):
        super().__init__(master, bg=bg or C["bg"])
        self.cv = tk.Canvas(self, bg=self["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.cv, bg=self["bg"])
        win = self.cv.create_window(0, 0, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfig(win, width=e.width))
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind_all(seq, self._wheel, add="+")

    def _wheel(self, ev):
        try:
            w = self.winfo_containing(ev.x_root, ev.y_root)
            if w is None or not (str(w) + ".").startswith(str(self) + "."):
                return
            up = getattr(ev, "delta", 0) > 0 or ev.num == 4
            self.cv.yview_scroll(-1 if up else 1, "units")
        except tk.TclError:
            pass

    def clear(self):
        for w in self.inner.winfo_children():
            w.destroy()


class LineChart(tk.Canvas):
    """Linha com banda ±2 desvios, limites, pontos em alerta, projeção e tooltip."""

    def __init__(self, master, **kw):
        super().__init__(master, bg=C["card"], highlightthickness=0, **kw)
        self.v, self.labels, self.flag, self.fc = [], [], set(), []
        self.mu = self.sd = self.lmin = self.lmax = None
        self.pts = []
        self.bind("<Configure>", lambda e: self.draw())
        self.bind("<Motion>", self.hover)
        self.bind("<Leave>", lambda e: self.delete("tip"))

    def plot(self, v, labels, mu, sd, lmin, lmax, flag, fc=None):
        self.v, self.labels, self.mu, self.sd = v, labels, mu, sd
        self.lmin, self.lmax, self.flag, self.fc = lmin, lmax, flag, fc or []
        self.draw()

    def draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 80 or h < 60:
            return
        if not self.v:
            self.create_text(w / 2, h / 2, text="Sem dados neste período — lance medições em Indicadores",
                             fill=C["muted"], font=(FF, 11))
            return
        pl, pr, pt, pb = 56, 18, 18, 28
        cand = list(self.v) + list(self.fc)
        if self.mu is not None and self.sd:
            cand += [self.mu - 2 * self.sd, self.mu + 2 * self.sd]
        cand += [x for x in (self.lmin, self.lmax) if x is not None]
        lo, hi = min(cand), max(cand)
        if hi == lo:
            hi, lo = hi + 1, lo - 1
        m = (hi - lo) * 0.08
        lo, hi = lo - m, hi + m
        n = len(self.v)
        tot = n + len(self.fc)
        X = lambda i: pl + i * (w - pl - pr) / max(1, tot - 1)
        Y = lambda x: pt + (hi - x) / (hi - lo) * (h - pt - pb)
        for k in range(5):
            val = lo + (hi - lo) * k / 4
            self.create_line(pl, Y(val), w - pr, Y(val), fill=C["border"], dash=(2, 4))
            self.create_text(pl - 8, Y(val), text=fmt(val, 1), fill=C["muted"], anchor="e", font=(FF, 8))
        if self.sd:
            self.create_rectangle(pl, Y(self.mu + 2 * self.sd), w - pr, Y(self.mu - 2 * self.sd),
                                  fill=C["band"], outline="")
        if self.mu is not None:
            self.create_line(pl, Y(self.mu), w - pr, Y(self.mu), fill=C["violet"], dash=(6, 4))
        for lim in (self.lmin, self.lmax):
            if lim is not None:
                self.create_line(pl, Y(lim), w - pr, Y(lim), fill=C["crit"], dash=(3, 3))
        self.pts = [(X(i), Y(x)) for i, x in enumerate(self.v)]
        if n > 1:
            self.create_line(*[c for p in self.pts for c in p], fill=C["accent"], width=2)
        if self.fc:
            seq = [self.pts[-1]] + [(X(n - 1 + i), Y(x)) for i, x in enumerate(self.fc, 1)]
            self.create_line(*[c for p in seq for c in p], fill=C["warn"], width=2, dash=(5, 3))
            self.create_text(X(tot - 1), h - 10, text=f"+{len(self.fc)}", fill=C["warn"], font=(FF, 8, "bold"))
        for i, (x, y) in enumerate(self.pts):
            if i in self.flag:
                self.create_oval(x - 5, y - 5, x + 5, y + 5, fill=C["crit"], outline=C["card"], width=1)
            elif n <= 80:
                self.create_oval(x - 2.5, y - 2.5, x + 2.5, y + 2.5, fill=C["accent"], outline="")
        for i in sorted({0, n // 2, n - 1}):
            self.create_text(X(i), h - 10, text=self.labels[i], fill=C["muted"], font=(FF, 8))

    def hover(self, e):
        self.delete("tip")
        if not self.pts:
            return
        i = min(range(len(self.pts)), key=lambda k: abs(self.pts[k][0] - e.x))
        x, y = self.pts[i]
        self.create_oval(x - 7, y - 7, x + 7, y + 7, outline=C["text"], width=2, tags="tip")
        tx = min(max(x, 80), self.winfo_width() - 80)
        t = self.create_text(tx, max(y - 20, 14), text=f"{self.labels[i]}  •  {fmt(self.v[i])}",
                             fill=C["text"], font=(FF, 9, "bold"), tags="tip")
        bb = self.bbox(t)
        r = self.create_rectangle(bb[0] - 7, bb[1] - 3, bb[2] + 7, bb[3] + 3, fill=C["card"],
                                  outline=C["accent"], tags="tip")
        self.tag_raise(t, r)


class Histogram(tk.Canvas):
    def __init__(self, master, **kw):
        super().__init__(master, bg=C["card"], highlightthickness=0, **kw)
        self.v = []
        self.bind("<Configure>", lambda e: self.draw())

    def plot(self, v):
        self.v = v
        self.draw()

    def draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 80 or h < 60:
            return
        if len(self.v) < 3:
            self.create_text(w / 2, h / 2, text="Poucos dados", fill=C["muted"], font=(FF, 10))
            return
        nb = max(4, min(12, int(math.sqrt(len(self.v)))))
        lo, hi = min(self.v), max(self.v)
        if hi == lo:
            hi = lo + 1
        step = (hi - lo) / nb
        counts = [0] * nb
        for x in self.v:
            counts[min(nb - 1, int((x - lo) / step))] += 1
        pl, pr, pt, pb = 30, 10, 14, 24
        bw, mx = (w - pl - pr) / nb, max(counts)
        for i, c in enumerate(counts):
            x0, y1 = pl + i * bw + 2, h - pb
            y0 = y1 - (c / mx) * (h - pt - pb)
            self.create_rectangle(x0, y0, x0 + bw - 4, y1, fill=C["violet"], outline="")
            if c:
                self.create_text(x0 + (bw - 4) / 2, y0 - 7, text=str(c), fill=C["muted"], font=(FF, 8))
        self.create_text(pl, h - 9, text=fmt(lo, 1), fill=C["muted"], anchor="w", font=(FF, 8))
        self.create_text(w - pr, h - 9, text=fmt(hi, 1), fill=C["muted"], anchor="e", font=(FF, 8))


class BarChart(tk.Canvas):
    """Barras horizontais com cor por item e linha de referência opcional."""

    def __init__(self, master, **kw):
        super().__init__(master, bg=C["card"], highlightthickness=0, **kw)
        self.items, self.msg, self.suffix, self.ref = [], "", "", None
        self.bind("<Configure>", lambda e: self.draw())

    def plot(self, items, msg="", suffix="", ref=None, limit=10):
        self.items, self.msg, self.suffix, self.ref = items[:limit], msg, suffix, ref
        self.draw()

    def draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 120 or h < 50:
            return
        if not self.items:
            self.create_text(w / 2, h / 2, text=self.msg or "Sem dados", fill=C["muted"], font=(FF, 10))
            return
        mx = max([abs(it[1]) for it in self.items] + [self.ref or 0]) or 1
        rh, lw = min(30, (h - 16) / len(self.items)), 190
        span = max(10, w - lw - 90)
        for i, it in enumerate(self.items):
            k, v = it[0], it[1]
            col = it[2] if len(it) > 2 else C["accent"]
            y = 8 + i * rh
            bw = span * abs(v) / mx
            self.create_text(lw - 8, y + rh / 2, text=str(k)[:28], anchor="e", fill=C["text"], font=(FF, 9))
            self.create_rectangle(lw, y + 4, lw + bw, y + rh - 4, fill=col, outline="")
            self.create_text(lw + bw + 8, y + rh / 2, anchor="w", fill=C["muted"], font=(FF, 9, "bold"),
                             text=fmt(v, 0 if abs(v) >= 1000 or self.suffix or float(v).is_integer() else 1) + self.suffix)
        if self.ref:
            x = lw + span * self.ref / mx
            self.create_line(x, 4, x, h - 4, fill=C["muted"], dash=(4, 3))
            self.create_text(x, h - 2, text=f"{fmt(self.ref, 0)}{self.suffix}", anchor="s", fill=C["muted"], font=(FF, 8))


def draw_spark(c, v):
    c.delete("all")
    w, h = c.winfo_width(), c.winfo_height()
    if len(v) < 2 or w < 10:
        return
    lo, hi = min(v), max(v)
    hi = hi if hi != lo else lo + 1
    pts = [(2 + i * (w - 4) / (len(v) - 1), h - 4 - (x - lo) / (hi - lo) * (h - 8)) for i, x in enumerate(v)]
    c.create_line(*[q for p in pts for q in p], fill=C["accent"], width=2)
    x, y = pts[-1]
    c.create_oval(x - 3, y - 3, x + 3, y + 3, fill=C["accent"], outline="")


def insight_card(parent, it, wrap=620):
    col = {"crit": C["crit"], "warn": C["warn"], "ok": C["ok"], "info": C["accent"]}[it["nivel"]]
    box = tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
    tk.Frame(box, bg=col, width=5).pack(side="left", fill="y")
    inner = tk.Frame(box, bg=C["card"], padx=12, pady=8)
    inner.pack(side="left", fill="both", expand=True)
    label(inner, it["titulo"], 10, True, wraplength=wrap, justify="left").pack(anchor="w")
    label(inner, it["texto"], 9, color=C["muted"], wraplength=wrap, justify="left").pack(anchor="w")
    return box


# ----------------------------------------------------------------------------
# Páginas
# ----------------------------------------------------------------------------
class Page(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=C["bg"])
        self.app = app

    def header(self, title, subtitle=""):
        f = tk.Frame(self, bg=C["bg"])
        f.pack(fill="x", padx=32, pady=(22, 12))
        t = tk.Frame(f, bg=C["bg"])
        t.pack(side="left")
        label(t, title, 22, True).pack(anchor="w")
        self.sub = label(t, subtitle, 10, color=C["muted"])
        self.sub.pack(anchor="w")
        self.actions = tk.Frame(f, bg=C["bg"])
        self.actions.pack(side="right")

    def refresh(self):
        pass


class Tooltip:
    """Dica que aparece ao passar o mouse."""

    def __init__(self, widget, text, delay=450):
        self.w, self.text, self.delay, self.tip, self.job = widget, text, delay, None, None
        widget.bind("<Enter>", self.enter, add="+")
        widget.bind("<Leave>", self.leave, add="+")
        widget.bind("<ButtonPress>", self.leave, add="+")

    def enter(self, e=None):
        self.leave()
        self.job = self.w.after(self.delay, self.show)

    def show(self):
        try:
            if self.tip or not self.text:
                return
            x, y = self.w.winfo_rootx() + 12, self.w.winfo_rooty() + self.w.winfo_height() + 6
            self.tip = tk.Toplevel(self.w)
            self.tip.wm_overrideredirect(True)
            self.tip.wm_geometry(f"+{x}+{y}")
            tk.Label(self.tip, text=self.text, bg=C["bar"], fg=C["bar_on"], font=(FF, 9), justify="left",
                     wraplength=340, padx=10, pady=7).pack()
        except tk.TclError:
            self.tip = None

    def leave(self, e=None):
        try:
            if self.job:
                self.w.after_cancel(self.job)
            if self.tip:
                self.tip.destroy()
        except tk.TclError:
            pass
        self.job, self.tip = None, None


def help_icon(parent, termo):
    """Botãozinho “?” com explicação do termo (passe o mouse ou clique)."""
    txt = GLOSS.get(termo, "")
    l = tk.Label(parent, text="?", bg=C["border"], fg=C["muted"], font=(FF, 8, "bold"), width=2, cursor="hand2")
    Tooltip(l, f"{termo}: {txt}")
    l.bind("<Button-1>", lambda e: messagebox.showinfo(termo, txt))
    return l


def chip(parent, text, kind="info"):
    bg = {"ok": C["ok"], "warn": C["warn"], "crit": C["crit"], "info": C["accent"], "muted": C["muted"]}[kind]
    return tk.Label(parent, text=text, bg=bg, fg=C["on_accent"], font=(FF, 8, "bold"), padx=7, pady=2)


def headline(st, hit, tot, nds, below):
    """Resumo em uma frase para quem não quer ler números."""
    if st["series"] == 0 and nds == 0:
        return ("info", "Bem-vindo! Vamos começar?", "Importe uma planilha (CSV, Excel ou JSON) ou crie seus indicadores. "
                "Leva menos de dois minutos e o app explica tudo em português simples.", "Importar planilha", "data")
    if st["pontos"] == 0 and nds == 0:
        return ("info", "Falta lançar os primeiros números", "Seus indicadores já existem, mas ainda não têm medições. "
                "Lance valores ou importe uma planilha.", "Lançar medições", "ind")
    if st["crit"]:
        return ("crit", f"{st['crit']} alerta(s) crítico(s) pedem atenção", "Algum valor passou de um limite que você definiu. "
                "Veja quais na aba Alertas.", "Ver alertas", "alerts")
    if below:
        return ("warn", f"{below} indicador(es) abaixo da meta", "Veja ao lado quais estão mais longe da meta "
                "e o que mudou na última medição.", "Ver indicadores", "ind")
    if st["alertas"]:
        return ("warn", f"{st['alertas']} aviso(s) para observar", "Nada crítico, mas há valores fora do normal. "
                "Vale uma olhada com calma.", "Ver alertas", "alerts")
    return ("ok", "Tudo em ordem", "Nenhum alerta ativo" + (f" e {hit} de {tot} metas batidas" if tot else "") + ".",
            "Gerar relatório", "report")


LEVEL_TAG = {"crit": "Crítico", "warn": "Atenção", "info": "Informação", "ok": "Positivo"}


class DashboardPage(Page):
    """Painel: resumo em uma frase, números-chave, metas, alertas e o que os números dizem."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Painel", "Um resumo simples de como estão os seus números hoje.")
        b = Btn(self.actions, "Gerar relatório", lambda: app.show("report"))
        b.pack(side="left")
        Tooltip(b, "Cria Excel, Power BI, Word ou HTML com tudo que você acompanha.")
        Btn(self.actions, "Atualizar", lambda: app.changed(), "ghost").pack(side="left", padx=(6, 0))
        self.banner = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        self.banner.pack(fill="x", padx=32, pady=(0, 12))
        self.b_strip = tk.Frame(self.banner, width=6, bg=C["ok"])
        self.b_strip.pack(side="left", fill="y")
        inner = tk.Frame(self.banner, bg=C["card"], padx=16, pady=12)
        inner.pack(side="left", fill="both", expand=True)
        self.b_title = label(inner, "", 13, True)
        self.b_title.pack(anchor="w")
        self.b_text = label(inner, "", 10, color=C["muted"], wraplength=900, justify="left")
        self.b_text.pack(anchor="w")
        self.b_btn = tk.Frame(self.banner, bg=C["card"])
        self.b_btn.pack(side="right", padx=16)
        strip = tk.Frame(self, bg=C["bg"])
        strip.pack(fill="x", padx=32)
        self.tiles = []
        for i, (cap, col) in enumerate((("Indicadores", C["accent"]), ("Medições", C["accent"]),
                                        ("Alertas ativos", C["warn"]), ("Metas batidas", C["ok"]),
                                        ("Planilhas", C["violet"]), ("Índice de saúde", C["ok"]))):
            t = tk.Frame(strip, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))
            strip.columnconfigure(i, weight=1, uniform="k")
            tk.Frame(t, bg=col, height=3).pack(fill="x")
            inner = tk.Frame(t, bg=C["card"], padx=14, pady=10)
            inner.pack(fill="x")
            row = tk.Frame(inner, bg=C["card"])
            row.pack(anchor="w")
            label(row, cap.upper(), 8, True, C["muted"]).pack(side="left")
            if cap == "Índice de saúde":
                help_icon(row, "Índice de saúde").pack(side="left", padx=6)
            v = label(inner, "—", 22, True)
            v.pack(anchor="w")
            s = label(inner, "", 9, color=C["muted"])
            s.pack(anchor="w")
            self.tiles.append((v, s))
        mid = tk.Frame(self, bg=C["bg"])
        mid.pack(fill="both", expand=True, padx=32, pady=14)
        mid.columnconfigure(0, weight=3)
        mid.columnconfigure(1, weight=2)
        mid.rowconfigure(0, weight=2)
        mid.rowconfigure(1, weight=3)
        p1 = panel(mid)
        p1.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=(0, 10))
        label(p1, "Como estão as metas (as mais distantes primeiro)", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.goals = BarChart(p1, height=140)
        self.goals.pack(fill="both", expand=True, padx=6, pady=6)
        p2 = panel(mid)
        p2.grid(row=0, column=1, sticky="nsew", pady=(0, 10))
        row = tk.Frame(p2, bg=C["card"])
        row.pack(anchor="w", padx=14, pady=(10, 0))
        label(row, "Alertas ativos por gravidade", 10, True, C["muted"]).pack(side="left")
        help_icon(row, "Níveis de alerta").pack(side="left", padx=6)
        self.alv = BarChart(p2, height=140)
        self.alv.pack(fill="both", expand=True, padx=6, pady=6)
        p3 = panel(mid)
        p3.grid(row=1, column=0, columnspan=2, sticky="nsew")
        label(p3, "O que os números dizem (clique no título da coluna para ordenar)", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(10, 4))
        fr, self.tree = make_tree(p3, [("n", "Nível"), ("a", "Assunto"), ("d", "Explicação")], [100, 380, 760], 7)
        fr.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for k, col in (("Crítico", C["crit"]), ("Atenção", C["warn"]), ("Informação", C["accent"]), ("Positivo", C["ok"])):
            self.tree.tag_configure(k, foreground=col)

    def refresh(self):
        a = self.app
        st, (hit, tot) = a.summary(), a.goal_stats()
        uid = a.user["id"]
        nds = a.db.one("SELECT COUNT(*) c, COALESCE(SUM(n),0) l FROM datasets WHERE user_id=?", (uid,))
        hc = C["ok"] if st["saude"] >= 80 else C["warn"] if st["saude"] >= 50 else C["crit"]
        vals = [(st["series"], "números que você acompanha"), (st["pontos"], "valores já registrados"),
                (st["alertas"], f"{st['crit']} críticos · {st['alto']} altos"),
                (f"{hit}/{tot}", f"{fmt(hit / tot * 100, 0)}% das metas" if tot else "nenhuma meta definida"),
                (nds["c"], f"{nds['l']} linhas importadas"), (f"{st['saude']}%", "100% = nenhum alerta")]
        for (v, s), (val, sub) in zip(self.tiles, vals):
            v.config(text=str(val))
            s.config(text=sub)
        self.tiles[5][0].config(fg=hc)
        items, below = [], 0
        for s in a.db.q("SELECT * FROM series WHERE user_id=? AND meta IS NOT NULL", (uid,)):
            v = [p["valor"] for p in a.points(s["id"])]
            gp = goal_pct(v[-1] if v else None, s["meta"], s["sentido"])
            if gp is not None:
                below += gp < 90
                items.append((s["nome"], min(gp, 200), C["ok"] if gp >= 100 else C["warn"] if gp >= 90 else C["crit"]))
        self.goals.plot(sorted(items, key=lambda t: t[1]), "Defina metas nos indicadores para ver aqui o quanto falta", "%", ref=100)
        other = st["alertas"] - st["crit"] - st["alto"]
        self.alv.plot([("Crítico", st["crit"], C["crit"]), ("Alto", st["alto"], C["high"]), ("Atenção", other, C["warn"])]
                      if st["alertas"] else [], "Nenhum alerta ativo. Tudo dentro do esperado.")
        kind, title, text, btn, page = headline(st, hit, tot, nds["c"], below)
        self.b_strip.config(bg={"ok": C["ok"], "warn": C["warn"], "crit": C["crit"], "info": C["accent"]}[kind])
        self.b_title.config(text=title)
        self.b_text.config(text=text)
        for w in self.b_btn.winfo_children():
            w.destroy()
        Btn(self.b_btn, btn, lambda p=page: a.show(p), "primary" if kind in ("info", "crit") else "ghost").pack()
        self.tree.delete(*self.tree.get_children())
        for it in a.insights():
            lv = LEVEL_TAG[it["nivel"]]
            self.tree.insert("", "end", values=(lv, it["titulo"], it["texto"]), tags=(lv,))


class SeriesDialog(tk.Toplevel):
    def __init__(self, app, row=None):
        super().__init__(app, bg=C["panel"])
        self.app, self.row = app, row
        self.title("Editar indicador" if row else "Novo indicador")
        self.resizable(False, False)
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=22, pady=18)
        box.pack()
        label(box, self.title(), 14, True).grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=(0, 6))
        g = lambda k: "" if not row or row[k] is None else str(row[k]).replace(".", ",")
        self.v = {k: tk.StringVar(value=g(k)) for k in ("nome", "unidade", "lmin", "lmax", "meta", "categoria")}
        self.v["sentido"] = tk.StringVar(value=SENTIDOS[(row["sentido"] if row else None) or "maior"])
        field(box, 1, 0, "Nome do indicador", lambda p: entry(p, self.v["nome"], width=24))
        field(box, 1, 1, "Unidade (R$, ms, %...)", lambda p: entry(p, self.v["unidade"], width=16))
        field(box, 2, 0, "Categoria", lambda p: combo(p, self.v["categoria"], CATEGORIAS, 22, False))
        field(box, 2, 1, "O que é melhor?", lambda p: combo(p, self.v["sentido"], list(SENTIDOS.values()), 16))
        field(box, 3, 0, "Meta (opcional)", lambda p: entry(p, self.v["meta"], width=24))
        field(box, 4, 0, "Limite mínimo (alerta se ficar abaixo)", lambda p: entry(p, self.v["lmin"], width=24))
        field(box, 4, 1, "Limite máximo (alerta se passar)", lambda p: entry(p, self.v["lmax"], width=16))
        bt = tk.Frame(box, bg=C["panel"])
        bt.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        Btn(bt, "Cancelar", self.destroy, "ghost").pack(side="left", padx=6)
        Btn(bt, "Salvar", self.save).pack(side="left")

    def save(self):
        try:
            nome = self.v["nome"].get().strip()
            if not nome:
                raise ValueError("Dê um nome para o indicador.")
            lmin, lmax, meta = (parse_float(self.v[k].get()) for k in ("lmin", "lmax", "meta"))
            if lmin is not None and lmax is not None and lmin >= lmax:
                raise ValueError("O limite mínimo precisa ser menor que o máximo.")
            sentido = {v: k for k, v in SENTIDOS.items()}[self.v["sentido"].get()]
            vals = (nome, self.v["unidade"].get().strip(), lmin, lmax, meta, sentido,
                    self.v["categoria"].get().strip())
            db = self.app.db
            if self.row:
                db.run("UPDATE series SET nome=?,unidade=?,lmin=?,lmax=?,meta=?,sentido=?,categoria=? WHERE id=?",
                       vals + (self.row["id"],))
                self.app.sync_alerts(self.row["id"])
            else:
                self.app.sel_series = db.run(
                    "INSERT INTO series(nome,unidade,lmin,lmax,meta,sentido,categoria,user_id,criado) "
                    "VALUES(?,?,?,?,?,?,?,?,?)", vals + (self.app.user["id"], ts_str(datetime.now())))
        except sqlite3.IntegrityError:
            return messagebox.showerror("Indicador", "Já existe um indicador com esse nome.", parent=self)
        except ValueError as e:
            msg = str(e)
            return messagebox.showerror("Indicador", msg if "ndicador" in msg or "limite" in msg
                                        else "Use apenas números em meta e limites.", parent=self)
        self.destroy()
        self.app.changed()


class MeasureDialog(tk.Toplevel):
    """Lançar e excluir medições de um indicador."""

    def __init__(self, app, sid):
        super().__init__(app, bg=C["panel"])
        self.app, self.sid = app, sid
        s = app.db.one("SELECT * FROM series WHERE id=?", (sid,))
        self.title("Medições")
        self.geometry("480x540")
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=20, pady=16)
        box.pack(fill="both", expand=True)
        label(box, s["nome"] + (f"  ({s['unidade']})" if s["unidade"] else ""), 14, True).pack(anchor="w")
        form = tk.Frame(box, bg=C["panel"])
        form.pack(fill="x", pady=8)
        self.vv, self.vd = tk.StringVar(), tk.StringVar()
        e1 = field(form, 0, 0, "Valor", lambda p: entry(p, self.vv, width=14))
        e2 = field(form, 0, 1, "Data (vazio = agora)", lambda p: entry(p, self.vd, width=18))
        Btn(form, "Adicionar", self.add).grid(row=0, column=2, padx=6, pady=(20, 0))
        for e in (e1, e2):
            e.bind("<Return>", lambda ev: self.add())
        e1.focus_set()
        fr, self.tree = make_tree(box, [("d", "Data"), ("v", "Valor")], [220, 140], 12)
        fr.pack(fill="both", expand=True)
        row = tk.Frame(box, bg=C["panel"])
        row.pack(fill="x", pady=(10, 0))
        Btn(row, "Excluir selecionada", self.delete, "ghost").pack(side="left")
        Btn(row, "Fechar", self.destroy).pack(side="right")
        self.load()

    def load(self):
        self.tree.delete(*self.tree.get_children())
        for p in reversed(self.app.points(self.sid)[-200:]):
            self.tree.insert("", "end", iid=str(p["id"]), values=(ts_show(p["ts"]), fmt(p["valor"])))

    def add(self):
        try:
            val = parse_float(self.vv.get())
            if val is None:
                raise ValueError("Informe o valor.")
            dt = parse_date(self.vd.get())
        except ValueError as e:
            m = str(e)
            return messagebox.showerror("Medição", m if "Data" in m or "Informe" in m else "Valor numérico inválido.",
                                        parent=self)
        self.app.db.run("INSERT INTO points(series_id,ts,valor) VALUES(?,?,?)", (self.sid, ts_str(dt), val))
        self.vv.set("")
        self.vd.set("")
        self.app.sync_alerts(self.sid)
        self.load()
        self.app.changed()

    def delete(self):
        for i in self.tree.selection():
            self.app.db.run("DELETE FROM points WHERE id=?", (int(i),))
        self.app.sync_alerts(self.sid)
        self.load()
        self.app.changed()


class IndicatorsPage(Page):
    """Cartões executivos: valor atual, variação, meta e mini-gráfico. Clique seleciona; duplo clique edita."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Indicadores", "Clique em um cartão para selecioná-lo. Duplo clique edita.")
        a = self.actions
        Btn(a, "+ Novo", lambda: SeriesDialog(app)).pack(side="left")
        Btn(a, "+ Medição", self.measure, "ghost").pack(side="left", padx=6)
        Btn(a, "Editar", self.edit, "ghost").pack(side="left")
        Btn(a, "Excluir", self.delete, "danger").pack(side="left", padx=6)
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=32, pady=(0, 8))
        Btn(bar, "Sugeridos para o meu setor", self.template, "ghost").pack(side="left")
        Btn(bar, "Dados de demonstração", self.demo, "ghost").pack(side="left", padx=6)
        Btn(bar, "Importar CSV para este indicador", self.import_csv, "ghost").pack(side="left")
        Btn(bar, "Exportar CSV", self.export_csv, "ghost").pack(side="left", padx=6)
        self.q, self.cat = tk.StringVar(), tk.StringVar(value="Todas")
        self.cat_cb = combo(bar, self.cat, ["Todas"], 14)
        self.cat_cb.pack(side="right")
        self.cat_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        se = entry(bar, self.q, width=22)
        se.pack(side="right", padx=8, ipady=4)
        se.bind("<KeyRelease>", lambda e: self.refresh())
        label(bar, "Filtrar", 9, color=C["muted"]).pack(side="right")
        self.grid_area = Scroll(self)
        self.grid_area.pack(fill="both", expand=True, padx=32, pady=(0, 18))

    def current(self):
        return self.app.sel_series

    def measure(self):
        if self.current():
            MeasureDialog(self.app, self.current())
        else:
            messagebox.showinfo("Medição", "Selecione (ou crie) um indicador primeiro.")

    def edit(self):
        if self.current():
            SeriesDialog(self.app, self.app.db.one("SELECT * FROM series WHERE id=?", (self.current(),)))

    def delete(self):
        sid = self.current()
        if sid and messagebox.askyesno("Excluir", "Excluir o indicador e todas as suas medições?"):
            self.app.db.run("DELETE FROM series WHERE id=?", (sid,))
            self.app.sel_series = None
            self.app.changed()

    def template(self):
        setor, n = self.app.add_template()
        messagebox.showinfo("Modelos", f"{n} indicadores do setor “{setor}” adicionados. Agora é só lançar as medições."
                            if n else "Todos os indicadores sugeridos já existem.")
        self.app.changed()

    def demo(self):
        self.app.seed_demo()
        self.app.changed()

    def import_csv(self):
        sid = self.current()
        if not sid:
            return messagebox.showinfo("Importar", "Selecione o indicador que vai receber os dados.")
        path = filedialog.askopenfilename(filetypes=[("CSV / texto", "*.csv *.txt"), ("Todos", "*.*")])
        if not path:
            return
        added = 0
        with io.StringIO(read_text(path)) as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                sep = ";" if ";" in line else ("\t" if "\t" in line else ",")
                parts = [p.strip() for p in line.split(sep)]
                try:
                    if len(parts) >= 2:
                        dt, val = parse_date(parts[0]), parse_float(parts[1])
                    else:
                        dt, val = datetime.now() + timedelta(seconds=added), parse_float(parts[0])
                    if val is None:
                        continue
                except ValueError:
                    continue  # cabeçalho ou linha inválida
                self.app.db.con.execute("INSERT INTO points(series_id,ts,valor) VALUES(?,?,?)",
                                        (sid, ts_str(dt), val))
                added += 1
        self.app.db.con.commit()
        self.app.sync_alerts(sid)
        self.app.changed()
        messagebox.showinfo("Importar", f"{added} medições importadas.")

    def export_csv(self):
        sid = self.current()
        if not sid:
            return
        s = self.app.db.one("SELECT nome FROM series WHERE id=?", (sid,))
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile=f"{s['nome']}.csv")
        if path:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["data", "valor"])
                for p in self.app.points(sid):
                    w.writerow([p["ts"], str(p["valor"]).replace(".", ",")])

    def card(self, s):
        a = self.app
        v = [p["valor"] for p in a.points(s["id"])]
        var = variation(v)
        gp = goal_pct(v[-1] if v else None, s["meta"], s["sentido"])
        n_al = a.db.one("SELECT COUNT(*) c FROM alerts WHERE series_id=? AND lido=0", (s["id"],))["c"]
        un = s["unidade"] or ""
        sel = s["id"] == a.sel_series
        box = tk.Frame(self.grid_area.inner, bg=C["card"], padx=16, pady=14, highlightthickness=2 if sel else 1,
                       highlightbackground=C["accent"] if sel else C["border"])
        top = tk.Frame(box, bg=C["card"])
        top.pack(fill="x")
        label(top, (s["categoria"] or "Indicador").upper(), 8, True, C["muted"]).pack(side="left")
        if n_al:
            chip(top, f"{n_al} alerta(s)", "warn").pack(side="right")
        if gp is not None:
            chip(top, "Meta batida" if gp >= 100 else "Quase lá" if gp >= 90 else "Abaixo da meta",
                 "ok" if gp >= 100 else "warn" if gp >= 90 else "crit").pack(side="right", padx=(0, 6))
        label(box, s["nome"], 11, True).pack(anchor="w", pady=(4, 0))
        label(box, f"{fmt(v[-1]) if v else '—'} {un}", 22, True).pack(anchor="w")
        if var is not None:
            label(box, f"{arrow_ui(var)} {fmt(abs(var), 1)}% em relação à medição anterior", 9, True,
                  trend_color(var, s["sentido"])).pack(anchor="w")
        else:
            label(box, "só há uma medição por enquanto", 9, color=C["muted"]).pack(anchor="w")
        sp = tk.Canvas(box, height=44, bg=C["card"], highlightthickness=0)
        sp.pack(fill="x", pady=8)
        sp.bind("<Configure>", lambda e, c=sp, vv=v[-30:]: draw_spark(c, vv))
        if gp is not None:
            label(box, f"Meta {fmt(s['meta'])} {un}  •  {fmt(gp, 0)}% atingido", 9, color=C["muted"]).pack(anchor="w")
            col = C["ok"] if gp >= 100 else C["warn"] if gp >= 90 else C["crit"]
            bar = tk.Canvas(box, height=8, bg=C["input"], highlightthickness=0)
            bar.pack(fill="x", pady=(4, 0))
            bar.bind("<Configure>", lambda e, b=bar, c=col, g=gp: (
                b.delete("all"), b.create_rectangle(0, 0, e.width * min(g, 100) / 100, 8, fill=c, outline="")))
        else:
            label(box, "Sem meta — defina em Editar", 9, color=C["muted"]).pack(anchor="w")

        def pick(ev, sid=s["id"]):
            a.sel_series = sid
            self.refresh()

        def edit(ev, sid=s["id"]):
            a.sel_series = sid
            self.edit()

        bind_tree(box, "<Button-1>", pick)
        bind_tree(box, "<Double-1>", edit)
        return box

    def refresh(self):
        a = self.app
        self.grid_area.clear()
        allrows = a.db.q("SELECT * FROM series WHERE user_id=? ORDER BY categoria, nome", (a.user["id"],))
        cats = sorted({r["categoria"] or "Outro" for r in allrows})
        self.cat_cb.config(values=["Todas"] + cats)
        if self.cat.get() not in ["Todas"] + cats:
            self.cat.set("Todas")
        q = self.q.get().strip().lower()
        rows = [r for r in allrows if self.cat.get() in ("Todas", r["categoria"] or "Outro") and q in r["nome"].lower()]
        if not rows:
            label(self.grid_area.inner, "Nenhum indicador para mostrar. Use “Sugeridos para o meu setor”, “Dados de "
                                        "demonstração” — ou importe um arquivo em Planilhas e converta colunas em indicadores."
                                        if not allrows else "Nenhum indicador corresponde ao filtro.",
                  11, color=C["muted"], wraplength=700, justify="left").pack(pady=40, anchor="w")
            return
        if a.sel_series not in {r["id"] for r in rows}:
            a.sel_series = a.default_series(rows)
        for c in range(3):
            self.grid_area.inner.columnconfigure(c, weight=1, uniform="c")
        for i, s in enumerate(rows):
            self.card(s).grid(row=i // 3, column=i % 3, sticky="nsew", padx=6, pady=6)


PERIODOS = {"Últimos 7 dias": 7, "Últimos 30 dias": 30, "Últimos 90 dias": 90, "Tudo": None}


class ExplorePage(Page):
    """Gráficos: evolução do indicador + leitura em português simples."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Gráficos", "Veja como cada indicador evoluiu e leia, em português simples, o que isso significa.")
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=32, pady=(0, 10))
        self.var, self.per = tk.StringVar(), tk.StringVar(value="Tudo")
        self.fcv = tk.BooleanVar(value=True)
        label(bar, "Indicador", 9, color=C["muted"]).pack(side="left")
        self.cb = combo(bar, self.var, [], 30)
        self.cb.pack(side="left", padx=(8, 14))
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.pick())
        label(bar, "Período", 9, color=C["muted"]).pack(side="left")
        pc = combo(bar, self.per, list(PERIODOS), 15)
        pc.pack(side="left", padx=8)
        pc.bind("<<ComboboxSelected>>", lambda e: self.draw())
        tk.Checkbutton(bar, text="Mostrar estimativa dos próximos pontos", variable=self.fcv, command=self.draw,
                       bg=C["bg"], fg=C["muted"], selectcolor=C["input"], activebackground=C["bg"],
                       activeforeground=C["text"], font=(FF, 9)).pack(side="left", padx=6)
        help_icon(bar, "Estimativa (projeção)").pack(side="left")
        mid = tk.Frame(self, bg=C["bg"])
        mid.pack(fill="both", expand=True, padx=32, pady=(0, 18))
        mid.columnconfigure(0, weight=3)
        mid.columnconfigure(1, weight=2)
        mid.rowconfigure(0, weight=3)
        mid.rowconfigure(1, weight=2)
        left = panel(mid)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12), pady=(0, 12))
        label(left, "Faixa clara = variação normal   ·   pontos vermelhos = fora do normal   ·   tracejado roxo = média   ·   "
                    "tracejado amarelo = estimativa", 8, color=C["muted"], wraplength=640, justify="left").pack(
            side="bottom", anchor="w", padx=14, pady=(0, 8))
        self.chart = LineChart(left, height=240)
        self.chart.pack(fill="both", expand=True, padx=8, pady=8)
        right = panel(mid)
        right.grid(row=0, column=1, sticky="nsew", pady=(0, 12))
        label(right, "Em português simples", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(12, 0))
        self.say = tk.Text(right, wrap="word", bg=C["card"], fg=C["text"], relief="flat", font=(FF, 10),
                           highlightthickness=0, state="disabled", padx=14, pady=6, spacing3=2)
        self.say.pack(fill="both", expand=True)
        for tag, col in (("ok", C["ok"]), ("warn", C["warn"]), ("crit", C["crit"]), ("info", C["muted"])):
            self.say.tag_configure(tag, foreground=col)
        low = tk.Frame(mid, bg=C["bg"])
        low.grid(row=1, column=0, columnspan=2, sticky="nsew")
        for c in range(3):
            low.columnconfigure(c, weight=1, uniform="l")
        low.rowconfigure(0, weight=1)
        hp = panel(low)
        hp.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        label(hp, "Com que frequência cada valor aparece", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.hist = Histogram(hp, height=120)
        self.hist.pack(fill="both", expand=True, padx=8, pady=8)
        sp = panel(low)
        sp.grid(row=0, column=1, sticky="nsew", padx=(0, 12))
        row = tk.Frame(sp, bg=C["card"])
        row.pack(anchor="w", padx=14, pady=(10, 0))
        label(row, "Números detalhados", 10, True, C["muted"]).pack(side="left")
        help_icon(row, "Variação típica (desvio padrão)").pack(side="left", padx=6)
        self.stats = tk.Text(sp, height=8, bg=C["card"], fg=C["text"], relief="flat", font=("Courier New", 10),
                             highlightthickness=0, state="disabled")
        self.stats.pack(fill="both", expand=True, padx=14, pady=8)
        cor = panel(low)
        cor.grid(row=0, column=2, sticky="nsew")
        row = tk.Frame(cor, bg=C["card"])
        row.pack(anchor="w", padx=14, pady=(10, 4))
        label(row, "Dois indicadores andam juntos?", 10, True, C["muted"]).pack(side="left")
        help_icon(row, "Relação entre indicadores").pack(side="left", padx=6)
        self.a, self.b = tk.StringVar(), tk.StringVar()
        self.ca, self.cb2 = combo(cor, self.a, [], 26), combo(cor, self.b, [], 26)
        self.ca.pack(padx=14, anchor="w")
        label(cor, "comparado com", 9, color=C["muted"], bg=C["card"]).pack(anchor="w", padx=14)
        self.cb2.pack(padx=14, anchor="w")
        Btn(cor, "Ver relação", self.calc).pack(anchor="w", padx=14, pady=8)
        self.res = label(cor, "", 10, True, wraplength=300, justify="left")
        self.res.pack(anchor="w", padx=14)

    def calc(self):
        m = self.app.series_by_name()
        if self.a.get() not in m or self.b.get() not in m:
            return self.res.config(text="Escolha dois indicadores.", fg=C["muted"])
        r = pearson([p["valor"] for p in self.app.points(m[self.a.get()])],
                    [p["valor"] for p in self.app.points(m[self.b.get()])])
        if r is None:
            return self.res.config(text="Poucos dados em comum (precisa de ao menos 3 medições que variem).", fg=C["warn"])
        self.res.config(text=f"{relacao_txt(r)}\n(força: {fmt(r, 2)} numa escala de -1 a +1)",
                        fg=C["ok"] if abs(r) >= .6 else C["text"])

    def pick(self):
        self.app.sel_series = self.app.series_by_name().get(self.var.get())
        self.draw()

    def compare(self, sid, dias):
        allp = self.app.points(sid)
        if dias:
            now = datetime.now()
            t1, t0 = ts_str(now - timedelta(days=dias)), ts_str(now - timedelta(days=2 * dias))
            cur = [p["valor"] for p in allp if p["ts"] >= t1]
            prev = [p["valor"] for p in allp if t0 <= p["ts"] < t1]
        else:
            h = len(allp) // 2
            prev, cur = [p["valor"] for p in allp[:h]], [p["valor"] for p in allp[h:]]
        if not cur or not prev:
            return ""
        mc, mp = statistics.fmean(cur), statistics.fmean(prev)
        dlt = (mc - mp) / abs(mp) * 100 if mp else 0
        if abs(dlt) < 0.05:
            return "A média ficou igual à do período anterior."
        return (f"Comparando com o período anterior, a média {'subiu' if dlt > 0 else 'caiu'} {fmt(abs(dlt), 1)}% "
                f"(de {fmt(mp)} para {fmt(mc)}).")

    def draw(self):
        a, sid = self.app, self.app.sel_series
        for t in (self.say, self.stats):
            t.config(state="normal")
            t.delete("1.0", "end")
        if not sid:
            self.chart.plot([], [], None, None, None, None, set())
            self.hist.plot([])
            self.say.insert("end", "Escolha um indicador acima.", "info")
        else:
            s = a.db.one("SELECT * FROM series WHERE id=?", (sid,))
            dias = PERIODOS.get(self.per.get())
            pts = a.points(sid)
            if dias:
                lim = ts_str(datetime.now() - timedelta(days=dias))
                pts = [p for p in pts if p["ts"] >= lim]
            pts = pts[-400:]
            v = [p["valor"] for p in pts]
            d = describe(v)
            fc = forecast(v, 7) if self.fcv.get() else []
            flag = {i for i, *_ in detect(v, s["lmin"], s["lmax"])}
            self.chart.plot(v, [ts_show(p["ts"])[:8] for p in pts], d["media"] if d else None,
                            d["dp"] if d else None, s["lmin"], s["lmax"], flag, fc)
            self.hist.plot(v)
            for nivel, frase in explain_series(s, v, fc, self.compare(sid, dias)):
                self.say.insert("end", "•  " + frase + "\n", "info" if nivel == "info" else nivel)
            if d:
                faixa = f"{fmt(d['media'] - 2 * d['dp'])} a {fmt(d['media'] + 2 * d['dp'])}" if d["n"] >= 8 else "—"
                rows = [("Quantidade de medições", d["n"]), ("Média", fmt(d["media"])), ("Valor do meio", fmt(d["mediana"])),
                        ("Menor valor", fmt(d["min"])), ("Maior valor", fmt(d["max"])), ("Variação típica", fmt(d["dp"])),
                        ("Oscilação", f"{fmt(d['cv'], 1)}%"), ("Faixa normal", faixa),
                        ("Meta", fmt(s["meta"])), ("Limites", f"{fmt(s['lmin'])} a {fmt(s['lmax'])}")]
                self.stats.insert("end", "\n".join(f"{k:<24}{x}" for k, x in rows))
        self.say.config(state="disabled")
        self.stats.config(state="disabled")

    def refresh(self):
        a = self.app
        sm = a.series_by_name()
        self.cb.config(values=list(sm))
        self.ca.config(values=list(sm))
        self.cb2.config(values=list(sm))
        if a.sel_series not in sm.values():
            a.sel_series = a.default_series()
        self.var.set(next((k for k, v in sm.items() if v == a.sel_series), ""))
        self.draw()


def period_key(day, p):
    if p == "Mês":
        return day[:7] + "-01"
    if p == "Semana":
        d = datetime.strptime(day, "%Y-%m-%d").date()
        return (d - timedelta(days=d.weekday())).isoformat()
    return day


class ToSeriesDialog(tk.Toplevel):
    """Transforma colunas numéricas de uma planilha em indicadores acompanhados ao longo do tempo."""

    def __init__(self, app, meta, cols, rows):
        super().__init__(app, bg=C["panel"])
        self.app, self.meta, self.cols, self.rows = app, meta, cols, rows
        self.title("Criar indicadores a partir da planilha")
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=22, pady=18)
        box.pack()
        label(box, "Criar indicadores a partir da planilha", 14, True).grid(row=0, column=0, columnspan=2, sticky="w", padx=6)
        label(box, "Cada coluna de números escolhida vira um indicador que o app acompanha no tempo,\n"
                   "com gráficos, metas e alertas. Os valores de um mesmo período são juntados.", 9,
              color=C["muted"], justify="left").grid(row=1, column=0, columnspan=2, sticky="w", padx=6, pady=(0, 8))
        dcols = [c["nome"] for c in cols if c["tipo"] == "data"]
        ccols = [c["nome"] for c in cols if c["tipo"] == "cat"]
        self.dv, self.pv = tk.StringVar(value=dcols[0] if dcols else ""), tk.StringVar(value="Dia")
        self.av, self.sv = tk.StringVar(value="Somar"), tk.StringVar(value="(não separar)")
        field(box, 2, 0, "Coluna com a data", lambda p: combo(p, self.dv, dcols, 26))
        field(box, 2, 1, "Agrupar por", lambda p: combo(p, self.pv, ["Dia", "Semana", "Mês"], 16))
        field(box, 3, 0, "Como juntar os valores do mesmo período", lambda p: combo(p, self.av, ["Somar", "Média", "Maior valor", "Menor valor"], 26))
        field(box, 3, 1, "Criar um indicador para cada…", lambda p: combo(p, self.sv, ["(não separar)"] + ccols, 16))
        nf = tk.Frame(box, bg=C["panel"])
        nf.grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=6)
        label(nf, "Colunas de números", 9, color=C["muted"]).pack(anchor="w")
        self.cv = {}
        for j, c in enumerate(cols):
            if c["tipo"] == "num":
                self.cv[j] = tk.BooleanVar(value=len(self.cv) < 6)
                check(nf, c["nome"], self.cv[j]).pack(anchor="w")
        bt = tk.Frame(box, bg=C["panel"])
        bt.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        Btn(bt, "Cancelar", self.destroy, "ghost").pack(side="left", padx=6)
        Btn(bt, "Criar indicadores", self.run).pack(side="left")

    def run(self):
        a = self.app
        di = next((j for j, c in enumerate(self.cols) if c["nome"] == self.dv.get() and c["tipo"] == "data"), None)
        picked = [j for j, v in self.cv.items() if v.get()]
        if di is None or not picked:
            return messagebox.showerror("Indicadores", "Escolha a coluna de data e ao menos uma coluna de números.", parent=self)
        fn = {"Somar": sum, "Média": statistics.fmean, "Maior valor": max, "Menor valor": min}[self.av.get()]
        ci = next((j for j, c in enumerate(self.cols) if c["nome"] == self.sv.get()), None)
        groups = [(None, self.rows)]
        if ci is not None:
            top = [k for k, _ in Counter(r[ci] for r in self.rows if r[ci] is not None).most_common(30)]
            groups = [(k, [r for r in self.rows if r[ci] == k]) for k in top]
        made = skipped = 0
        for j in picked:
            for cat, rows in groups:
                acc = {}
                for r in rows:
                    if r[di] and r[j] is not None:
                        acc.setdefault(period_key(r[di][:10], self.pv.get()), []).append(r[j])
                if not acc:
                    continue
                nome = self.cols[j]["nome"] + (f" · {cat}" if cat is not None else "")
                if a.db.one("SELECT 1 FROM series WHERE user_id=? AND nome=?", (a.user["id"], nome)):
                    nome = f"{nome} ({self.meta['nome']})"
                if a.db.one("SELECT 1 FROM series WHERE user_id=? AND nome=?", (a.user["id"], nome)):
                    skipped += 1
                    continue
                sid = a.db.run("INSERT INTO series(user_id,nome,unidade,categoria,sentido,criado) VALUES(?,?,?,?,?,?)",
                               (a.user["id"], nome, "", "Importado", "maior", ts_str(datetime.now())))
                a.db.con.executemany("INSERT INTO points(series_id,ts,valor) VALUES(?,?,?)",
                                     [(sid, f"{d} 00:00", round(fn(vs), 4)) for d, vs in sorted(acc.items())])
                a.db.con.commit()
                a.sync_alerts(sid)
                made += 1
        self.destroy()
        a.changed()
        messagebox.showinfo("Indicadores", f"{made} indicador(es) criado(s)" + (f"; {skipped} já existiam." if skipped else ".") +
                            "\nEles aparecem na aba Indicadores. Defina metas e limites clicando em Editar.")


class ImportDialog(tk.Toplevel):
    def __init__(self, app, path, headers, raw, done):
        super().__init__(app, bg=C["panel"])
        self.app, self.path, self.headers, self.raw, self.done = app, path, headers, raw, done
        self.over = {}
        self.title("Importar dados")
        self.geometry("780x580")
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=22, pady=18)
        box.pack(fill="both", expand=True)
        label(box, "Importar dados externos", 14, True).pack(anchor="w")
        self.info = label(box, "", 9, color=C["muted"])
        self.info.pack(anchor="w", pady=(0, 6))
        row = tk.Frame(box, bg=C["panel"])
        row.pack(fill="x")
        row.columnconfigure(0, weight=1)
        self.nome = tk.StringVar(value=os.path.splitext(os.path.basename(path))[0])
        field(row, 0, 0, "Nome do conjunto de dados", lambda p: entry(p, self.nome, width=50))
        fr, self.tree = make_tree(box, [("c", "Coluna"), ("t", "Tipo detectado"), ("e", "Exemplo"), ("v", "Vazios")],
                                  [200, 110, 280, 70], 10)
        fr.pack(fill="both", expand=True, pady=8)
        r2 = tk.Frame(box, bg=C["panel"])
        r2.pack(fill="x")
        label(r2, "Corrigir tipo da coluna selecionada:", 9, color=C["muted"]).pack(side="left")
        self.tv = tk.StringVar(value="Número")
        combo(r2, self.tv, list(TIPO_NOME.values()), 12).pack(side="left", padx=8)
        Btn(r2, "Aplicar", self.apply, "ghost").pack(side="left")
        bt = tk.Frame(box, bg=C["panel"])
        bt.pack(fill="x", pady=(14, 0))
        Btn(bt, "Importar", self.confirm).pack(side="right")
        Btn(bt, "Cancelar", self.destroy, "ghost").pack(side="right", padx=8)
        self.retype()

    def retype(self):
        self.cols, self.data = type_table(self.headers, self.raw, self.over)
        self.tree.delete(*self.tree.get_children())
        for j, c in enumerate(self.cols):
            ex = next((r[j] for r in self.raw if r[j].strip()), "")
            miss = sum(1 for r in self.data if r[j] is None)
            self.tree.insert("", "end", iid=str(j), values=(c["nome"], TIPO_NOME[c["tipo"]], ex[:40], miss))
        self.info.config(text=f"{os.path.basename(self.path)} · {len(self.raw)} linhas · {len(self.headers)} colunas"
                              f" · confira os tipos detectados antes de importar")

    def apply(self):
        sel = self.tree.selection()
        if sel:
            j = int(sel[0])
            self.over[self.headers[j]] = TIPO_INV[self.tv.get()]
            self.retype()
            self.tree.selection_set(str(j))

    def confirm(self):
        nome = self.nome.get().strip()
        if not nome:
            return messagebox.showerror("Importar", "Dê um nome ao conjunto de dados.", parent=self)
        did = save_dataset(self.app.db, self.app.user["id"], nome, os.path.basename(self.path), self.cols, self.data, self.path)
        self.destroy()
        self.done(did)


class CleanDialog(tk.Toplevel):
    """Tratamento de dados: duplicadas, vazios, preenchimento e valores atípicos."""

    def __init__(self, app, did, cols, rows, done):
        super().__init__(app, bg=C["panel"])
        self.app, self.did, self.cols, self.rows, self.done = app, did, cols, rows, done
        self.title("Tratar dados")
        self.resizable(False, False)
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=24, pady=20)
        box.pack()
        label(box, "Tratar dados", 14, True).pack(anchor="w")
        label(box, f"{len(rows)} linhas · escolha o que aplicar. A alteração fica salva no conjunto.", 9,
              color=C["muted"]).pack(anchor="w", pady=(0, 10))
        self.v = {k: tk.BooleanVar(value=d) for k, d in (("dup", True), ("empty", True), ("miss", False), ("out", False))}
        for k, t in (("empty", "Remover linhas totalmente vazias"), ("dup", "Remover linhas duplicadas"),
                     ("miss", "Remover linhas que tenham algum valor vazio"),
                     ("out", "Remover valores muito fora do comum (possíveis erros de digitação)")):
            check(box, t, self.v[k]).pack(anchor="w", pady=2)
        self.fill = tk.StringVar(value="Não alterar")
        row = tk.Frame(box, bg=C["panel"])
        row.pack(anchor="w", pady=(10, 0))
        label(row, "Preencher vazios numéricos com:", 9, color=C["muted"]).pack(side="left")
        combo(row, self.fill, FILL_OPTS, 14).pack(side="left", padx=8)
        bt = tk.Frame(box, bg=C["panel"])
        bt.pack(anchor="e", pady=(16, 0), fill="x")
        Btn(bt, "Aplicar", self.run).pack(side="right")
        Btn(bt, "Cancelar", self.destroy, "ghost").pack(side="right", padx=8)

    def run(self):
        new, log = clean_rows(self.cols, self.rows, self.v["dup"].get(), self.v["empty"].get(),
                              self.v["miss"].get(), self.fill.get(), self.v["out"].get())
        if not log:
            return messagebox.showinfo("Tratar dados", "Nada a alterar com essas opções.", parent=self)
        if not messagebox.askyesno("Tratar dados", "\n".join(log) + f"\n\nO conjunto ficará com {len(new)} linhas. "
                                   "Aplicar? (para voltar ao original, use “Atualizar do arquivo”)", parent=self):
            return
        replace_rows(self.app.db, self.did, self.cols, new)
        self.destroy()
        self.done()


class DatasetsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Planilhas e dados", "Traga planilhas (CSV, Excel ou JSON), limpe os dados, descubra padrões e transforme colunas em indicadores.")
        a = self.actions
        Btn(a, "Importar arquivo", self.import_file).pack(side="left")
        Btn(a, "Tratar dados", self.clean, "ghost").pack(side="left", padx=6)
        Btn(a, "Atualizar do arquivo", self.reimport, "ghost").pack(side="left")
        Btn(a, "Exportar CSV", self.export_csv, "ghost").pack(side="left", padx=6)
        Btn(a, "Criar indicadores", self.to_series, "ghost").pack(side="left")
        Btn(a, "Excluir", self.delete, "danger").pack(side="left", padx=6)
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=32, pady=(0, 18))
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        L = panel(body, width=310)
        L.grid(row=0, column=0, sticky="ns", padx=(0, 12))
        L.pack_propagate(False)
        label(L, "Conjuntos de dados", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(12, 6))
        fr, self.list = make_tree(L, [("n", "Nome"), ("l", "Linhas"), ("c", "Col.")], [150, 60, 40], 14)
        fr.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.list.bind("<<TreeviewSelect>>", lambda e: self.select())
        pb = Btn(L, "Colar tabela copiada", self.paste, "ghost")
        pb.pack(fill="x", padx=12, pady=(0, 6))
        Tooltip(pb, "Copie células no Excel (Ctrl+C) e clique aqui para importar sem salvar arquivo.")
        mb = Btn(L, "Baixar planilha modelo", self.template, "ghost")
        mb.pack(fill="x", padx=12, pady=(0, 8))
        Tooltip(mb, "Um exemplo de planilha já no formato certo, para você preencher com os seus dados.")
        label(L, "Aceita .csv .txt .json .xlsx. O app descobre\nsozinho se cada coluna é número, data ou\ntexto (Ctrl+I importa).",
              9, color=C["muted"], justify="left").pack(anchor="w", padx=14, pady=(0, 12))
        R = panel(body)
        R.grid(row=0, column=1, sticky="nsew")
        self.nb = ttk.Notebook(R)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)
        tabs = [tk.Frame(self.nb, bg=C["card"]) for _ in range(5)]
        self.t_prev, self.t_cols, self.t_grp, self.t_dist, self.t_cor = tabs
        for f, t in zip(tabs, ("Prévia", "Colunas e qualidade", "Agrupar e somar", "Como se distribuem", "Relações entre colunas")):
            self.nb.add(f, text=t)
        sb = tk.Frame(self.t_prev, bg=C["card"])
        sb.pack(fill="x", padx=8, pady=(8, 2))
        self.sq = tk.StringVar()
        label(sb, "Buscar", 9, color=C["muted"], bg=C["card"]).pack(side="left")
        se = entry(sb, self.sq, width=30)
        se.pack(side="left", padx=8, ipady=3)
        se.bind("<KeyRelease>", lambda e: self.fill_preview())
        self.pinfo = label(sb, "", 9, color=C["muted"], bg=C["card"])
        self.pinfo.pack(side="right")
        self.prev_holder = tk.Frame(self.t_prev, bg=C["card"])
        self.prev_holder.pack(fill="both", expand=True, padx=4, pady=4)
        self.ptree = None
        fr2, self.ctree = make_tree(self.t_cols, [("c", "Coluna"), ("t", "Tipo"), ("v", "Vazios"), ("u", "Únicos"),
                                                  ("r", "Resumo")], [170, 70, 70, 70, 480], 12)
        fr2.pack(fill="both", expand=True, padx=4, pady=4)
        gb = tk.Frame(self.t_grp, bg=C["card"])
        gb.pack(fill="x", padx=10, pady=10)
        self.gc, self.gn, self.ga = tk.StringVar(), tk.StringVar(), tk.StringVar(value="Soma")
        self.gcc, self.gnc = combo(gb, self.gc, [], 22), combo(gb, self.gn, [], 22)
        label(gb, "Agrupar por", 9, color=C["muted"], bg=C["card"]).pack(side="left")
        self.gcc.pack(side="left", padx=6)
        label(gb, "Valor", 9, color=C["muted"], bg=C["card"]).pack(side="left", padx=(8, 0))
        self.gnc.pack(side="left", padx=6)
        combo(gb, self.ga, ["Soma", "Média", "Contagem"], 10).pack(side="left", padx=6)
        Btn(gb, "Atualizar", self.draw_group).pack(side="left", padx=6)
        self.bars = BarChart(self.t_grp)
        self.bars.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        db_ = tk.Frame(self.t_dist, bg=C["card"])
        db_.pack(fill="x", padx=10, pady=10)
        self.dv = tk.StringVar()
        label(db_, "Coluna numérica", 9, color=C["muted"], bg=C["card"]).pack(side="left")
        self.dcb = combo(db_, self.dv, [], 28)
        self.dcb.pack(side="left", padx=8)
        self.dcb.bind("<<ComboboxSelected>>", lambda e: self.draw_dist())
        self.dstat = label(db_, "", 9, color=C["muted"], bg=C["card"])
        self.dstat.pack(side="left", padx=10)
        self.dhist = Histogram(self.t_dist)
        self.dhist.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        fr3, self.rtree = make_tree(self.t_cor, [("a", "Coluna A"), ("b", "Coluna B"), ("r", "Força"),
                                                 ("f", "O que significa")], [180, 180, 70, 440], 12)
        fr3.pack(fill="both", expand=True, padx=4, pady=4)
        self.cur = None

    # ---- ações
    def paste(self):
        try:
            txt = self.app.clipboard_get()
        except tk.TclError:
            return messagebox.showinfo("Colar tabela", "Não há nada copiado. Selecione as células no Excel, aperte Ctrl+C e tente de novo.")
        lines = [l for l in txt.splitlines() if l.strip()]
        if len(lines) < 2:
            return messagebox.showinfo("Colar tabela", "Copie pelo menos duas linhas: o cabeçalho (nomes das colunas) e os dados.")
        headers, raw = finalize_table(list(csv.reader(io.StringIO(txt), delimiter=max("\t;,|", key=lines[0].count))))
        if not raw:
            return messagebox.showinfo("Colar tabela", "Não encontrei linhas de dados no texto copiado.")
        ImportDialog(self.app, "Tabela colada.csv", headers, raw, self.after_import)

    def template(self):
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="planilha_modelo.csv")
        if not path:
            return
        rows = [["Data", "Região", "Produto", "Valor", "Quantidade"]]
        for i, (reg, prod, val, q) in enumerate([("Sul", "A", "1500,50", 12), ("Norte", "B", "980,00", 7), ("Sul", "B", "1210,75", 9),
                                                 ("Norte", "A", "1330,00", 11), ("Sul", "A", "1620,30", 14), ("Norte", "B", "1015,90", 8)]):
            rows.append([(date(2026, 1, 1) + timedelta(days=i // 2)).strftime("%d/%m/%Y"), reg, prod, val, q])
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f, delimiter=";").writerows(rows)
        messagebox.showinfo("Planilha modelo", "Modelo salvo. Preencha com os seus dados, mantendo a primeira linha (nomes das colunas), "
                                               "e importe aqui em Planilhas.")

    def import_file(self):
        path = filedialog.askopenfilename(filetypes=[("Dados", "*.csv *.txt *.tsv *.json *.xlsx"), ("Todos", "*.*")])
        if not path:
            return
        try:
            headers, raw = read_table(path)
        except (OSError, ValueError, KeyError, IndexError, zipfile.BadZipFile, ET.ParseError) as e:
            return messagebox.showerror("Importar", f"Não consegui ler o arquivo:\n{e}")
        if not raw:
            return messagebox.showerror("Importar", "O arquivo não tem linhas de dados.")
        if len(raw) >= MAX_ROWS:
            messagebox.showinfo("Importar", f"Arquivo grande: foram lidas as primeiras {MAX_ROWS:,} linhas.".replace(",", "."))
        ImportDialog(self.app, path, headers, raw, self.after_import)

    def after_import(self, did):
        self.app.sel_dataset = did
        self.app.changed()

    def clean(self):
        if not self.cur:
            return messagebox.showinfo("Tratar dados", "Selecione um conjunto de dados.")
        meta, cols, rows = self.cur
        CleanDialog(self.app, meta["id"], cols, rows, self.app.changed)

    def reimport(self):
        if not self.cur:
            return messagebox.showinfo("Atualizar", "Selecione um conjunto de dados.")
        meta, cols, _ = self.cur
        path = meta["caminho"] or ""
        if not path or not os.path.exists(path):
            return messagebox.showinfo("Atualizar", "O arquivo de origem não foi encontrado neste computador.\n"
                                                    "Use “Importar arquivo” para carregar novamente.")
        try:
            headers, raw = read_table(path)
        except (OSError, ValueError, KeyError, IndexError, zipfile.BadZipFile, ET.ParseError) as e:
            return messagebox.showerror("Atualizar", f"Não consegui ler o arquivo:\n{e}")
        ncols, data = type_table(headers, raw, {c["nome"]: c["tipo"] for c in cols})
        replace_rows(self.app.db, meta["id"], ncols, data)
        self.app.changed()
        messagebox.showinfo("Atualizar", f"Dados atualizados a partir de {os.path.basename(path)}: {len(data)} linhas.")

    def export_csv(self):
        if not self.cur:
            return messagebox.showinfo("Exportar", "Selecione um conjunto de dados.")
        meta, cols, rows = self.cur
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile=f"{slug(meta['nome'])}.csv")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow([c["nome"] for c in cols])
            for r in rows:
                w.writerow(["" if v is None else (str(v).replace(".", ",") if isinstance(v, float) else v) for v in r])
        messagebox.showinfo("Exportar", "CSV salvo.")

    def delete(self):
        did = self.app.sel_dataset
        if did and messagebox.askyesno("Excluir", "Excluir este conjunto de dados? (os indicadores já criados permanecem)"):
            self.app.db.run("DELETE FROM datasets WHERE id=?", (did,))
            self.app.sel_dataset = None
            self.app.changed()

    def to_series(self):
        if not self.cur:
            return messagebox.showinfo("Indicadores", "Selecione um conjunto de dados.")
        meta, cols, rows = self.cur
        if not any(c["tipo"] == "data" for c in cols):
            return messagebox.showinfo("Indicadores", "Este conjunto não tem coluna de data. Reimporte e corrija o "
                                                      "tipo de uma coluna para “Data”.")
        if not any(c["tipo"] == "num" for c in cols):
            return messagebox.showinfo("Indicadores", "Este conjunto não tem colunas numéricas.")
        ToSeriesDialog(self.app, meta, cols, rows)

    # ---- exibição
    def select(self):
        sel = self.list.selection()
        if sel:
            self.app.sel_dataset = int(sel[0])
            self.load()

    @staticmethod
    def cell(v, c):
        if v is None:
            return ""
        if c["tipo"] == "num":
            return fmt(v, 0 if v == int(v) and abs(v) < 1e15 else 2)
        if c["tipo"] == "data":
            try:
                d = datetime.strptime(v, "%Y-%m-%d %H:%M")
                return d.strftime("%d/%m/%Y") + ("" if (d.hour, d.minute) == (0, 0) else d.strftime(" %H:%M"))
            except ValueError:
                return str(v)
        return str(v)

    def fill_preview(self):
        if not self.cur or self.ptree is None:
            return
        q = self.sq.get().strip().lower()
        self.ptree.delete(*self.ptree.get_children())
        n = 0
        for r in self.cur[2]:
            row = [self.cell(v, c) for v, c in zip(r, self.cur[1])]
            if q and not any(q in c.lower() for c in row):
                continue
            self.ptree.insert("", "end", values=row)
            n += 1
            if n >= 300:
                break
        self.pinfo.config(text=f"{n} linha(s) exibida(s) de {len(self.cur[2])}")

    def load(self):
        did = self.app.sel_dataset
        meta, cols, rows = load_dataset(self.app.db, did) if did else (None, [], [])
        self.cur = (meta, cols, rows) if meta else None
        for w in self.prev_holder.winfo_children():
            w.destroy()
        self.ptree = None
        self.ctree.delete(*self.ctree.get_children())
        self.rtree.delete(*self.rtree.get_children())
        if not meta:
            label(self.prev_holder, "Importe um arquivo para começar (Ctrl+I).", 11, color=C["muted"]).pack(pady=40)
            self.pinfo.config(text="")
            self.bars.plot([], "Selecione um conjunto de dados")
            self.dhist.plot([])
            return
        fr, self.ptree = make_tree(self.prev_holder, [(f"c{j}", c["nome"]) for j, c in enumerate(cols)],
                                   [130 if c["tipo"] == "data" else max(90, min(220, len(c["nome"]) * 11)) for c in cols], 14, hscroll=True)
        fr.pack(fill="both", expand=True)
        self.fill_preview()
        for p in profile_columns(cols, rows):
            self.ctree.insert("", "end", values=(p["nome"], TIPO_NOME[p["tipo"]],
                                                 f"{fmt(p['vazios'] / p['n'] * 100, 0)}%" if p["n"] else "—",
                                                 p["unicos"], p["resumo"]))
        for a, b, r in corr_pairs(cols, rows):
            self.rtree.insert("", "end", values=(a, b, fmt(r, 2), relacao_txt(r)))
        cats = [c["nome"] for c in cols if c["tipo"] == "cat"]
        nums = [c["nome"] for c in cols if c["tipo"] == "num"]
        self.gcc.config(values=cats)
        self.gnc.config(values=nums)
        self.dcb.config(values=nums)
        self.gc.set(cats[0] if cats else "")
        self.gn.set(nums[0] if nums else "")
        self.dv.set(nums[0] if nums else "")
        self.draw_group()
        self.draw_dist()

    def draw_group(self):
        if not self.cur:
            return
        meta, cols, rows = self.cur
        idx = {c["nome"]: j for j, c in enumerate(cols)}
        if self.gc.get() not in idx:
            return self.bars.plot([], "Este conjunto não tem coluna de texto para agrupar")
        agg = self.ga.get()
        nj = idx.get(self.gn.get())
        if nj is None and agg != "Contagem":
            return self.bars.plot([], "Escolha uma coluna numérica (ou use Contagem)")
        cj = idx[self.gc.get()]
        self.bars.plot(group([r[cj] for r in rows], [r[nj] if nj is not None else None for r in rows], agg), limit=12)

    def draw_dist(self):
        if not self.cur:
            return
        meta, cols, rows = self.cur
        idx = {c["nome"]: j for j, c in enumerate(cols)}
        j = idx.get(self.dv.get())
        if j is None:
            self.dstat.config(text="")
            return self.dhist.plot([])
        v = [r[j] for r in rows if r[j] is not None]
        self.dhist.plot(v)
        d = describe(v)
        self.dstat.config(text=f"média {fmt(d['media'])} · valor do meio {fmt(d['mediana'])} · variação típica {fmt(d['dp'])}" if d else "")

    def refresh(self):
        a = self.app
        self.list.delete(*self.list.get_children())
        for d in a.db.q("SELECT * FROM datasets WHERE user_id=? ORDER BY id DESC", (a.user["id"],)):
            self.list.insert("", "end", iid=str(d["id"]), values=(d["nome"], d["n"], len(json.loads(d["cols"]))))
        ids = {int(i) for i in self.list.get_children()}
        if a.sel_dataset not in ids:
            a.sel_dataset = max(ids) if ids else None
        if a.sel_dataset:
            self.list.selection_set(str(a.sel_dataset))
        self.load()


class AlertsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Alertas", "Avisos quando algum número foge do esperado. Crítico = passou de um limite seu · Alto = muito fora do normal · Atenção = vale observar.")
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=32, pady=(0, 10))
        self.f = tk.StringVar(value="Não lidos")
        cb = combo(bar, self.f, ["Não lidos", "Todos", "crítico", "alto", "atenção"], 16)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        Btn(bar, "Marcar selecionados como lidos", self.mark, "ok").pack(side="left", padx=10)
        Btn(bar, "Marcar todos", self.mark_all, "ghost").pack(side="left")
        Btn(bar, "Apagar lidos", self.clear, "danger").pack(side="left", padx=10)
        card = panel(self)
        card.pack(fill="both", expand=True, padx=32, pady=(0, 22))
        fr, self.tree = make_tree(card, [("data", "Data"), ("serie", "Indicador"), ("tipo", "Tipo"),
                                         ("sev", "Nível"), ("msg", "Detalhe"), ("st", "Status")],
                                  [130, 190, 100, 80, 520, 70], 18)
        fr.pack(fill="both", expand=True, padx=10, pady=10)

    def mark(self):
        for i in self.tree.selection():
            self.app.db.con.execute("UPDATE alerts SET lido=1 WHERE id=?", (int(i),))
        self.app.db.con.commit()
        self.app.changed()

    def mark_all(self):
        self.app.db.run("UPDATE alerts SET lido=1 WHERE user_id=?", (self.app.user["id"],))
        self.app.changed()

    def clear(self):
        self.app.db.run("DELETE FROM alerts WHERE user_id=? AND lido=1", (self.app.user["id"],))
        self.app.changed()

    def refresh(self):
        a, f = self.app, self.f.get()
        sql = """SELECT a.*, s.nome AS sn FROM alerts a JOIN series s ON s.id=a.series_id WHERE a.user_id=?"""
        args = [a.user["id"]]
        if f == "Não lidos":
            sql += " AND a.lido=0"
        elif f in SEV_COLOR:
            sql += " AND a.sev=?"
            args.append(f)
        self.tree.delete(*self.tree.get_children())
        for r in a.db.q(sql + " ORDER BY a.ts DESC, a.id DESC LIMIT 500", args):
            self.tree.insert("", "end", iid=str(r["id"]),
                             values=(ts_show(r["ts"]), r["sn"], r["tipo"], r["sev"], r["msg"],
                                     "lido" if r["lido"] else "novo"),
                             tags=("lido",) if r["lido"] else (r["sev"],))


class ReportPage(Page):
    """Central de relatórios: Excel, Power BI, Word, HTML interativo, JSON e CSV."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Relatórios e exportação", "Gere relatórios em Excel, Power BI, Word, HTML interativo, JSON e CSV com um clique.")
        opt = panel(self, padx=18, pady=10)
        opt.pack(fill="x", padx=32)
        opt.columnconfigure(0, weight=2)
        opt.columnconfigure(1, weight=1)
        self.title_v, self.per = tk.StringVar(), tk.StringVar(value="Tudo")
        field(opt, 0, 0, "Título do relatório (Word e HTML — opcional)", lambda p: entry(p, self.title_v, width=50))
        field(opt, 0, 1, "Período dos indicadores (HTML)", lambda p: combo(p, self.per, ["30 dias", "90 dias", "Tudo"], 14))
        cards = tk.Frame(self, bg=C["bg"])
        cards.pack(fill="x", padx=32, pady=12)
        for c in range(3):
            cards.columnconfigure(c, weight=1, uniform="f")
        formats = [
            ("Excel (.xlsx)", "Resumo, indicadores com fórmulas, gráficos nativos, medições, alertas e uma aba por conjunto de dados.", "Gerar Excel", self.do_xlsx),
            ("Power BI", "Pacote com modelo estrela em CSV, calendário, consultas Power Query, medidas DAX e atalho .pbids.", "Gerar pacote Power BI", self.do_pbi),
            ("Relatório interativo (HTML)", "Painel navegável com abas, filtro por categoria e modo escuro. Imprima para salvar em PDF.", "Gerar HTML", self.do_html),
            ("Word (.docx)", "Relatório executivo com resumo, análise geral, indicadores, alertas e dados externos.", "Gerar Word", self.do_docx),
            ("JSON", "Todos os dados e análises em formato estruturado, para integrar com outros sistemas.", "Gerar JSON", self.do_json),
            ("CSV", "Resumo dos indicadores, medições e alertas em CSV (ponto e vírgula, vírgula decimal).", "Gerar CSVs", self.do_csv)]
        for i, (t, d, b, cmd) in enumerate(formats):
            box = panel(cards, padx=16, pady=14)
            box.grid(row=i // 3, column=i % 3, sticky="nsew", padx=(0 if i % 3 == 0 else 8, 0), pady=(0 if i < 3 else 8, 0))
            label(box, t, 11, True).pack(anchor="w")
            label(box, d, 9, color=C["muted"], wraplength=380, justify="left").pack(anchor="w", pady=(4, 10))
            Btn(box, b, cmd, "primary" if i < 2 else "ghost").pack(anchor="w", side="bottom")
        label(self, "ANÁLISE QUE ENTRA NOS RELATÓRIOS", 9, True, C["muted"]).pack(anchor="w", padx=32, pady=(4, 6))
        card = panel(self)
        card.pack(fill="both", expand=True, padx=32, pady=(0, 18))
        fr, self.tree = make_tree(card, [("n", "Nível"), ("a", "Assunto"), ("d", "Detalhe")], [100, 380, 760], 6)
        fr.pack(fill="both", expand=True, padx=10, pady=10)
        for k, col in (("Crítico", C["crit"]), ("Atenção", C["warn"]), ("Informação", C["accent"]), ("Positivo", C["ok"])):
            self.tree.tag_configure(k, foreground=col)

    def base(self):
        return slug(self.app.company()["nome"] or "relatorio", "relatorio") + f"_{datetime.now():%Y%m%d}"

    def ask(self, ext, label_):
        return filedialog.asksaveasfilename(defaultextension=ext, initialfile=self.base() + ext, filetypes=[(label_, "*" + ext)])

    def run(self, fn, path, msg, opener=True):
        try:
            fn()
        except (OSError, ValueError, KeyError, zipfile.BadZipFile) as e:
            return messagebox.showerror("Exportar", f"Não foi possível gerar o arquivo:\n{e}")
        if opener:
            open_file(path)
        messagebox.showinfo("Exportar", f"{msg}\n\n{path}")

    def do_xlsx(self):
        p = self.ask(".xlsx", "Excel")
        if p:
            self.run(lambda: build_xlsx(self.app, p), p, "Pasta de trabalho do Excel gerada (resumo, indicadores, gráficos, medições, alertas e dados).")

    def do_pbi(self):
        folder = filedialog.askdirectory(title="Onde criar a pasta do pacote Power BI?")
        if not folder:
            return
        target = os.path.join(folder, "PowerBI_" + self.base())
        self.run(lambda: build_powerbi_pack(self.app, target), target,
                 "Pacote Power BI gerado.\n1) Abra “abrir_no_power_bi.pbids” (ou Obter dados > Pasta)\n"
                 "2) Crie as relações descritas no LEIA-ME.txt\n3) Cole as medidas de medidas.dax")

    def do_html(self):
        p = self.ask(".html", "Página HTML")
        if p:
            dias = {"30 dias": 30, "90 dias": 90}.get(self.per.get())

            def go():
                with open(p, "w", encoding="utf-8") as f:
                    f.write(html_report(self.app, self.title_v.get(), dias))
                webbrowser.open(Path(p).resolve().as_uri())

            self.run(go, p, "Relatório interativo gerado. Use “Imprimir / PDF” no navegador para salvar em PDF.", False)

    def do_docx(self):
        p = self.ask(".docx", "Word")
        if p:
            self.run(lambda: build_docx(self.app, p, self.title_v.get()), p, "Relatório Word gerado.")

    def do_json(self):
        p = self.ask(".json", "JSON")
        if p:
            def go():
                with open(p, "w", encoding="utf-8") as f:
                    json.dump(build_json(self.app), f, ensure_ascii=False, indent=2)

            self.run(go, p, "JSON gerado.", False)

    def do_csv(self):
        folder = filedialog.askdirectory(title="Onde salvar os CSVs?")
        if folder:
            self.run(lambda: export_csvs(self.app, folder), folder, "CSVs gerados (indicadores_resumo, medicoes, alertas).")

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for it in self.app.insights():
            lv = LEVEL_TAG[it["nivel"]]
            self.tree.insert("", "end", values=(lv, it["titulo"], it["texto"]), tags=(lv,))


class CompanyPanel(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=C["card"], padx=22, pady=18)
        self.app = app
        for c in (0, 1):
            self.columnconfigure(c, weight=1)
        self.v = {k: tk.StringVar() for k in ("nome", "cnpj", "setor", "porte", "cidade", "responsavel",
                                              "funcionarios")}
        field(self, 0, 0, "Nome da empresa", lambda p: entry(p, self.v["nome"]), 2)
        field(self, 1, 0, "CNPJ", lambda p: entry(p, self.v["cnpj"]))
        field(self, 1, 1, "Cidade / UF", lambda p: entry(p, self.v["cidade"]))
        field(self, 2, 0, "Setor", lambda p: combo(p, self.v["setor"], SETORES, 30, False))
        field(self, 2, 1, "Porte", lambda p: combo(p, self.v["porte"], PORTES, 30))
        field(self, 3, 0, "Responsável", lambda p: entry(p, self.v["responsavel"]))
        field(self, 3, 1, "Nº de funcionários", lambda p: entry(p, self.v["funcionarios"]))
        self.metas = field(self, 4, 0, "Metas / observações (aparecem no relatório)", lambda p: tk.Text(
            p, height=5, bg=C["input"], fg=C["text"], insertbackground=C["text"], relief="flat",
            highlightthickness=1, highlightbackground=C["border"], highlightcolor=C["accent"],
            font=(FF, 11)), 2)
        Btn(self, "Salvar dados da empresa", self.save).grid(row=5, column=0, sticky="w", padx=6, pady=12)

    def save(self):
        a = self.app
        a.db.run("""UPDATE companies SET nome=?,cnpj=?,setor=?,porte=?,cidade=?,responsavel=?,
                    funcionarios=?,metas=? WHERE user_id=?""",
                 (*[self.v[k].get().strip() for k in ("nome", "cnpj", "setor", "porte", "cidade",
                                                      "responsavel", "funcionarios")],
                  self.metas.get("1.0", "end").strip(), a.user["id"]))
        messagebox.showinfo("Empresa", "Dados da empresa salvos.")
        a.changed()

    def refresh(self):
        e = self.app.company()
        for k in self.v:
            self.v[k].set(e[k] or "")
        self.metas.delete("1.0", "end")
        self.metas.insert("1.0", e["metas"] or "")


class AccountPanel(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=C["card"], padx=22, pady=18)
        self.app = app
        for c in (0, 1):
            self.columnconfigure(c, weight=1)
        self.v = {k: tk.StringVar() for k in ("nome", "email", "atual", "nova", "nova2")}
        self.ul = label(self, "", 10, color=C["muted"])
        self.ul.grid(row=0, column=0, columnspan=2, sticky="w", padx=6)
        field(self, 1, 0, "Nome", lambda p: entry(p, self.v["nome"], width=30))
        field(self, 1, 1, "E-mail", lambda p: entry(p, self.v["email"], width=30))
        Btn(self, "Salvar perfil", self.save_profile).grid(row=2, column=0, sticky="w", padx=6, pady=(4, 14))
        label(self, "Alterar senha", 11, True).grid(row=3, column=0, sticky="w", padx=6)
        field(self, 4, 0, "Senha atual", lambda p: entry(p, self.v["atual"], "•", 30))
        field(self, 5, 0, "Nova senha", lambda p: entry(p, self.v["nova"], "•", 30))
        field(self, 5, 1, "Repetir nova senha", lambda p: entry(p, self.v["nova2"], "•", 30))
        Btn(self, "Trocar senha", self.change_pw, "ghost").grid(row=6, column=0, sticky="w", padx=6, pady=(4, 14))
        label(self, "Aparência e backup", 11, True).grid(row=7, column=0, sticky="w", padx=6)
        bk = tk.Frame(self, bg=C["card"])
        bk.grid(row=8, column=0, columnspan=2, sticky="w", padx=6, pady=(6, 14))
        Btn(bk, "Alternar tema claro / escuro", lambda: app.after(10, app.toggle_theme), "ghost").pack(side="left")
        Btn(bk, "Fazer backup", self.backup, "ghost").pack(side="left", padx=10)
        Btn(bk, "Restaurar backup", self.restore, "ghost").pack(side="left")
        bt = tk.Frame(self, bg=C["card"])
        bt.grid(row=9, column=0, columnspan=2, sticky="w", padx=6)
        Btn(bt, "Sair da conta", app.logout, "ghost").pack(side="left")
        Btn(bt, "Excluir minha conta", self.delete_account, "danger").pack(side="left", padx=10)

    def save_profile(self):
        em = self.v["email"].get().strip()
        if em and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", em):
            return messagebox.showerror("Conta", "E-mail inválido.")
        if not self.v["nome"].get().strip():
            return messagebox.showerror("Conta", "Informe seu nome.")
        self.app.db.run("UPDATE users SET nome=?, email=? WHERE id=?",
                        (self.v["nome"].get().strip(), em, self.app.user["id"]))
        self.app.reload_user()
        messagebox.showinfo("Conta", "Perfil atualizado.")
        self.app.changed()

    def change_pw(self):
        u = self.app.user
        if not check_pw(self.v["atual"].get(), u["salt"], u["hash"]):
            return messagebox.showerror("Senha", "Senha atual incorreta.")
        if len(self.v["nova"].get()) < 6 or self.v["nova"].get() != self.v["nova2"].get():
            return messagebox.showerror("Senha", "A nova senha precisa ter 6+ caracteres e ser repetida igual.")
        salt, h = hash_pw(self.v["nova"].get())
        self.app.db.run("UPDATE users SET salt=?, hash=? WHERE id=?", (salt, h, u["id"]))
        self.app.reload_user()
        for k in ("atual", "nova", "nova2"):
            self.v[k].set("")
        messagebox.showinfo("Senha", "Senha alterada.")

    def backup(self):
        path = filedialog.asksaveasfilename(defaultextension=".db", initialfile=f"backup_{datetime.now():%Y%m%d}.db")
        if path:
            dst = sqlite3.connect(path)
            self.app.db.con.backup(dst)
            dst.close()
            messagebox.showinfo("Backup", "Backup salvo. Guarde uma cópia em local seguro (ex.: nuvem).")

    def restore(self):
        path = filedialog.askopenfilename(filetypes=[("Backup", "*.db"), ("Todos", "*.*")])
        if not path or not messagebox.askyesno("Restaurar", "Isso substitui TODOS os dados atuais. Continuar?"):
            return
        try:
            src = sqlite3.connect(path)
            src.execute("SELECT COUNT(*) FROM users")
            src.backup(self.app.db.con)
            src.close()
        except sqlite3.Error:
            return messagebox.showerror("Restaurar", "Arquivo de backup inválido.")
        self.app.db = DB(DB_PATH)
        messagebox.showinfo("Restaurar", "Dados restaurados. Entre novamente na sua conta.")
        self.app.logout()

    def delete_account(self):
        if messagebox.askyesno("Excluir conta", "Isso apaga a conta, a empresa, os indicadores, os dados externos e "
                                                "todo o resto. Não dá para desfazer. Continuar?"):
            self.app.db.run("DELETE FROM users WHERE id=?", (self.app.user["id"],))
            self.app.logout()

    def refresh(self):
        u = self.app.user
        self.ul.config(text=f"Usuário: @{u['username']}   •   conta criada em {ts_show(u['criado'])}")
        self.v["nome"].set(u["nome"] or "")
        self.v["email"].set(u["email"] or "")


class HelpPage(Page):
    """Guia rápido e glossário em linguagem simples."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Ajuda", "Guia rápido e explicação dos termos — sem complicação.")
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=32, pady=(0, 18))
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        L = panel(body, width=340)
        L.grid(row=0, column=0, sticky="ns", padx=(0, 12))
        L.pack_propagate(False)
        sb = ttk.Scrollbar(L, orient="vertical")
        sb.pack(side="right", fill="y", pady=8)
        self.tree = ttk.Treeview(L, show="tree", yscrollcommand=sb.set)
        sb.config(command=self.tree.yview)
        self.tree.pack(fill="both", expand=True, padx=(8, 0), pady=8)
        self.items = {}
        for g, items in AJUDA:
            gid = self.tree.insert("", "end", text=g, open=True)
            for t, x in items:
                self.items[self.tree.insert(gid, "end", text="   " + t)] = (t, x)
        self.tree.bind("<<TreeviewSelect>>", self.show_item)
        R = panel(body)
        R.grid(row=0, column=1, sticky="nsew")
        self.txt = tk.Text(R, wrap="word", bg=C["card"], fg=C["text"], relief="flat", font=(FF, 11), padx=28,
                           pady=22, highlightthickness=0, state="disabled", spacing2=4)
        self.txt.pack(fill="both", expand=True)
        self.txt.tag_configure("h", font=(FF, 17, "bold"), spacing3=12)

    def show_item(self, e=None):
        sel = self.tree.selection()
        if not sel or sel[0] not in self.items:
            return
        t, x = self.items[sel[0]]
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.insert("end", t + "\n", "h")
        self.txt.insert("end", x)
        self.txt.config(state="disabled")

    def refresh(self):
        if not self.tree.selection() and self.items:
            self.tree.selection_set(next(iter(self.items)))


class PrefsPanel(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=C["card"], padx=22, pady=18)
        self.app = app
        row = tk.Frame(self, bg=C["card"])
        row.grid(row=0, column=0, sticky="w", padx=6)
        label(row, "Sensibilidade dos alertas", 11, True).pack(side="left")
        help_icon(row, "Sensibilidade dos alertas").pack(side="left", padx=8)
        label(self, "Define o quanto o app é exigente para avisar que um valor está fora do normal.", 9,
              color=C["muted"]).grid(row=1, column=0, sticky="w", padx=6, pady=(2, 8))
        self.sens = tk.StringVar(value=SENS_NOW[0])
        cb = combo(self, self.sens, list(SENS), 12)
        cb.grid(row=2, column=0, sticky="w", padx=6)
        self.expl = label(self, "", 9, color=C["muted"], wraplength=560, justify="left")
        self.expl.grid(row=3, column=0, sticky="w", padx=6, pady=(6, 10))
        cb.bind("<<ComboboxSelected>>", lambda e: self.explain())
        Btn(self, "Salvar preferências", self.save).grid(row=4, column=0, sticky="w", padx=6, pady=(0, 20))
        label(self, "Cópia de segurança automática", 11, True).grid(row=5, column=0, sticky="w", padx=6)
        label(self, "Uma vez por dia o app guarda uma cópia dos seus dados (as últimas 7). Para restaurar, use "
                    "Ajustes > Conta > Restaurar backup e escolha um arquivo da pasta abaixo.", 9, color=C["muted"],
              wraplength=560, justify="left").grid(row=6, column=0, sticky="w", padx=6, pady=(2, 8))
        Btn(self, "Abrir pasta das cópias", lambda: (os.makedirs(os.path.join(APP_DIR, "backups"), exist_ok=True),
                                                      open_file(os.path.join(APP_DIR, "backups"))), "ghost").grid(
            row=7, column=0, sticky="w", padx=6)

    def explain(self):
        self.expl.config(text={"Baixa": "Baixa: só avisa em casos bem extremos. Menos avisos, mas você pode perder alguns desvios.",
                               "Média": "Média: equilíbrio entre avisos úteis e excesso de alarmes (recomendado).",
                               "Alta": "Alta: avisa cedo, até em variações pequenas. Mais avisos para olhar."}[self.sens.get()])

    def save(self):
        SENS_NOW[0] = self.sens.get()
        save_prefs(sens=SENS_NOW[0])
        self.app.sync_all()
        self.app.changed()
        messagebox.showinfo("Preferências", "Preferências salvas. Os alertas foram recalculados.")

    def refresh(self):
        self.sens.set(SENS_NOW[0])
        self.explain()


class SettingsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Ajustes", "Dados da empresa, conta, tema e backup.")
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=32, pady=(0, 22))
        self.company, self.account, self.prefs = CompanyPanel(nb, app), AccountPanel(nb, app), PrefsPanel(nb, app)
        nb.add(self.company, text="Empresa")
        nb.add(self.account, text="Conta, tema e backup")
        nb.add(self.prefs, text="Preferências")

    def refresh(self):
        self.company.refresh()
        self.account.refresh()
        self.prefs.refresh()


# ----------------------------------------------------------------------------
# Aplicação
# ----------------------------------------------------------------------------
NAV = [("home", "Painel", DashboardPage), ("ind", "Indicadores", IndicatorsPage), ("exp", "Gráficos", ExplorePage),
       ("data", "Planilhas", DatasetsPage), ("alerts", "Alertas", AlertsPage),
       ("report", "Relatórios", ReportPage), ("set", "Ajustes", SettingsPage), ("help", "Ajuda", HelpPage)]


class App(tk.Tk):
    def __init__(self, db_path=DB_PATH):
        super().__init__()
        self.title(f"{APP_NAME} {VERSION}")
        try:
            self._icon = tk.PhotoImage(data=ICON_PNG)
            self.iconphoto(True, self._icon)
        except tk.TclError:
            pass
        self.status = None
        self.geometry("1360x860")
        self.minsize(1180, 720)
        self.tema = load_theme()
        sens = load_prefs().get("sens")
        if sens in SENS:
            SENS_NOW[0] = sens
        apply_theme(self.tema)
        self.configure(bg=C["bg"])
        self.db = DB(db_path)
        self.user = None
        self.sel_series = self.sel_dataset = None
        self._ins = None
        self.pages, self.items, self.current = {}, {}, None
        self.style_setup()
        self.container = tk.Frame(self, bg=C["bg"])
        self.container.pack(fill="both", expand=True)
        if not self.auto_login():
            self.show_login()

    # ---- estilo e tema ----
    def style_setup(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                    rowheight=30, borderwidth=0, font=(FF, 10))
        s.configure("Treeview.Heading", background=C["bg"], foreground=C["muted"], relief="flat",
                    font=(FF, 9, "bold"), padding=7)
        s.map("Treeview", background=[("selected", C["sel"])], foreground=[("selected", C["sel_fg"])])
        s.map("Treeview.Heading", background=[("active", C["input"])])
        s.configure("TCombobox", fieldbackground=C["input"], background=C["input"], foreground=C["text"],
                    arrowcolor=C["text"], bordercolor=C["border"], lightcolor=C["input"],
                    darkcolor=C["input"], padding=5)
        s.map("TCombobox", fieldbackground=[("readonly", C["input"])], foreground=[("readonly", C["text"])],
              selectbackground=[("readonly", C["input"])], selectforeground=[("readonly", C["text"])])
        for orient in ("Vertical", "Horizontal"):
            s.configure(f"{orient}.TScrollbar", background=C["input"], troughcolor=C["card"],
                        bordercolor=C["card"], arrowcolor=C["muted"], lightcolor=C["input"], darkcolor=C["input"])
        s.configure("TNotebook", background=C["card"], borderwidth=0)
        s.configure("TNotebook.Tab", background=C["bg"], foreground=C["muted"], padding=(16, 9),
                    font=(FF, 10, "bold"), borderwidth=0)
        s.map("TNotebook.Tab", background=[("selected", C["card"])], foreground=[("selected", C["accent"])])
        for opt, val in (("Background", C["input"]), ("Foreground", C["text"]),
                         ("selectBackground", C["sel"]), ("selectForeground", C["sel_fg"])):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)

    def toggle_theme(self):
        self.set_theme("escuro" if self.tema == "claro" else "claro")

    def set_theme(self, nome):
        self.tema = nome
        apply_theme(nome)
        save_prefs(tema=nome)
        self.style_setup()
        self.configure(bg=C["bg"])
        self.container.config(bg=C["bg"])
        if self.user:
            key = self.current or "home"
            self.show_main()
            self.show(key)
        else:
            self.show_login()

    def clear(self):
        for w in self.container.winfo_children():
            w.destroy()
        self.pages, self.items, self.current, self.status = {}, {}, None, None

    # ---- sessão ----
    def auto_login(self):
        try:
            with open(SESSION_PATH, encoding="utf-8") as f:
                uid = json.load(f).get("user_id")
            row = self.db.one("SELECT * FROM users WHERE id=?", (uid,))
            if row:
                self.user = row
                self.show_main()
                return True
        except (OSError, ValueError):
            pass
        return False

    def reload_user(self):
        self.user = self.db.one("SELECT * FROM users WHERE id=?", (self.user["id"],))

    def logout(self):
        try:
            os.remove(SESSION_PATH)
        except OSError:
            pass
        self.user, self.sel_series, self.sel_dataset = None, None, None
        self.show_login()

    def start_session(self, row, keep):
        self.user = row
        self.sel_series = self.sel_dataset = None
        if keep:
            with open(SESSION_PATH, "w", encoding="utf-8") as f:
                json.dump({"user_id": row["id"]}, f)
        self.show_main()

    # ---- telas de acesso ----
    def show_login(self):
        self.clear()
        root = tk.Frame(self.container, bg=C["bg"])
        root.pack(fill="both", expand=True)
        box = tk.Frame(root, bg=C["panel"], highlightthickness=1, highlightbackground=C["border"])
        box.place(relx=.5, rely=.5, anchor="center")
        left = tk.Frame(box, bg=C["hero"], width=340)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        Logo(left, 46, C["hero"], C["accent"]).pack(anchor="w", padx=34, pady=(44, 0))
        label(left, "Monitor\nEstatístico", 22, True, "#ffffff", justify="left").pack(anchor="w", padx=34, pady=6)
        label(left, "Seus indicadores e seus dados\nexternos em um só lugar, com\nrelatórios no estilo Power BI.",
              10, color="#a9b8c9", justify="left").pack(anchor="w", padx=34, pady=8)
        for t in ("• Importa CSV, Excel e JSON", "• Metas, alertas e projeções", "• Análise geral automática",
                  "• Relatório interativo em HTML/PDF"):
            label(left, t, 10, color="#dbe5f0").pack(anchor="w", padx=34, pady=3)
        label(left, "", 4).pack(expand=True)
        tg = tk.Label(left, text="Alternar tema claro / escuro", bg=C["hero"], fg="#8fa3b8", font=(FF, 9), cursor="hand2")
        tg.pack(anchor="w", padx=34, pady=18)
        tg.bind("<Button-1>", lambda e: self.after(10, self.toggle_theme))
        right = tk.Frame(box, bg=C["panel"], padx=38, pady=30)
        right.pack(side="left")
        tabs = tk.Frame(right, bg=C["panel"])
        tabs.pack(fill="x", pady=(0, 14))
        self.tab_lbl = {}
        for key, text in (("in", "Entrar"), ("up", "Criar conta")):
            l = tk.Label(tabs, text=text, font=(FF, 13, "bold"), bg=C["panel"], cursor="hand2", padx=4)
            l.pack(side="left", padx=(0, 22))
            l.bind("<Button-1>", lambda e, k=key: self.switch_tab(k))
            self.tab_lbl[key] = l
        self.f_in = tk.Frame(right, bg=C["panel"])
        self.f_up = tk.Frame(right, bg=C["panel"])
        self.build_login_form(self.f_in)
        self.build_register_form(self.f_up)
        self.switch_tab("in")

    def switch_tab(self, key):
        for k, l in self.tab_lbl.items():
            l.config(fg=C["accent"] if k == key else C["muted"])
        self.f_in.pack_forget()
        self.f_up.pack_forget()
        (self.f_in if key == "in" else self.f_up).pack()

    def build_login_form(self, f):
        self.lv = {"user": tk.StringVar(), "pw": tk.StringVar(), "keep": tk.BooleanVar(value=True)}
        f.columnconfigure(0, weight=1)
        e1 = field(f, 0, 0, "Usuário ou e-mail", lambda p: entry(p, self.lv["user"], width=36))
        e2 = field(f, 1, 0, "Senha", lambda p: entry(p, self.lv["pw"], "•", 36))
        check(f, "Manter conectado neste computador", self.lv["keep"]).grid(row=2, column=0, sticky="w", padx=6)
        Btn(f, "Entrar", self.do_login).grid(row=3, column=0, sticky="ew", padx=6, pady=(14, 6))
        label(f, "Ainda não tem conta? Clique em “Criar conta”.", 9, color=C["muted"]).grid(
            row=4, column=0, sticky="w", padx=6)
        for e in (e1, e2):
            e.bind("<Return>", lambda ev: self.do_login())
        e1.focus_set()

    def do_login(self):
        row = authenticate(self.db, self.lv["user"].get(), self.lv["pw"].get())
        if not row:
            return messagebox.showerror("Entrar", "Usuário/e-mail ou senha incorretos.")
        self.start_session(row, self.lv["keep"].get())

    def build_register_form(self, f):
        self.rv = {x: tk.StringVar() for x in ("nome", "email", "user", "pw", "pw2", "emp", "cnpj", "setor",
                                               "porte", "cidade")}
        self.rv["demo"] = tk.BooleanVar(value=False)
        for c in (0, 1):
            f.columnconfigure(c, weight=1)
        label(f, "SEUS DADOS", 8, True, C["muted"]).grid(row=0, column=0, sticky="w", padx=6)
        field(f, 1, 0, "Nome completo", lambda p: entry(p, self.rv["nome"], width=24))
        field(f, 1, 1, "E-mail", lambda p: entry(p, self.rv["email"], width=24))
        field(f, 2, 0, "Usuário", lambda p: entry(p, self.rv["user"], width=24))
        field(f, 2, 1, "Senha (6+ caracteres)", lambda p: entry(p, self.rv["pw"], "•", 24))
        field(f, 3, 0, "Repetir senha", lambda p: entry(p, self.rv["pw2"], "•", 24))
        label(f, "SUA EMPRESA", 8, True, C["muted"]).grid(row=4, column=0, sticky="w", padx=6, pady=(10, 0))
        field(f, 5, 0, "Nome da empresa", lambda p: entry(p, self.rv["emp"], width=24))
        field(f, 5, 1, "CNPJ (opcional)", lambda p: entry(p, self.rv["cnpj"], width=24))
        field(f, 6, 0, "Setor", lambda p: combo(p, self.rv["setor"], SETORES, 22, False))
        field(f, 6, 1, "Porte", lambda p: combo(p, self.rv["porte"], PORTES, 22))
        field(f, 7, 0, "Cidade / UF", lambda p: entry(p, self.rv["cidade"], width=24))
        check(f, "Incluir dados de demonstração", self.rv["demo"]).grid(row=7, column=1, sticky="w", padx=6)
        Btn(f, "Criar conta e entrar", self.do_register).grid(row=8, column=0, columnspan=2, sticky="ew",
                                                              padx=6, pady=(14, 0))

    def do_register(self):
        v = self.rv
        try:
            if v["pw"].get() != v["pw2"].get():
                raise ValueError("As senhas não conferem.")
            uid = create_user(self.db, v["user"].get(), v["nome"].get(), v["email"].get(), v["pw"].get(),
                              {"nome": v["emp"].get().strip(), "cnpj": v["cnpj"].get().strip(),
                               "setor": v["setor"].get(), "porte": v["porte"].get(),
                               "cidade": v["cidade"].get().strip()})
        except ValueError as e:
            return messagebox.showerror("Criar conta", str(e))
        self.user = self.db.one("SELECT * FROM users WHERE id=?", (uid,))
        if v["demo"].get():
            self.seed_demo()
        else:
            self.add_template()  # já começa com os indicadores típicos do setor
        self.start_session(self.user, True)

    # ---- shell principal: barra superior + abas + barra de status ----
    def show_main(self):
        self.clear()
        self._ins = None
        bar = tk.Frame(self.container, bg=C["bar"])
        bar.pack(fill="x")
        brand = tk.Frame(bar, bg=C["bar"])
        brand.pack(side="left", padx=(18, 24), pady=8)
        Logo(brand, 30, C["bar"], C["accent"]).pack(side="left")
        tk.Label(brand, text="Monitor Estatístico", bg=C["bar"], fg=C["bar_on"], font=(FF, 12, "bold")).pack(side="left", padx=(10, 0))
        for key, text, _ in NAV:
            self.items[key] = self.nav_item(bar, key, text)
        emp = self.company()
        right = tk.Frame(bar, bg=C["bar"])
        right.pack(side="right", padx=18)
        tg = tk.Label(right, text="Tema", bg=C["bar"], fg=C["bar_fg"], font=(FF, 9), cursor="hand2")
        tg.pack(side="right", padx=(14, 0))
        tg.bind("<Button-1>", lambda e: self.after(10, self.toggle_theme))
        tk.Label(right, text=f"{(emp['nome'] or 'Sua empresa')[:30]}  ·  {self.user['nome'].split()[0]}",
                 bg=C["bar"], fg=C["bar_fg"], font=(FF, 9)).pack(side="right")
        sbar = tk.Frame(self.container, bg=C["panel"], highlightthickness=1, highlightbackground=C["border"])
        sbar.pack(side="bottom", fill="x")
        self.status = label(sbar, "", 9, color=C["muted"])
        self.status.pack(anchor="w", padx=14, pady=4)
        content = tk.Frame(self.container, bg=C["bg"])
        content.pack(fill="both", expand=True)
        for key, _, cls in NAV:
            self.pages[key] = cls(content, self)
        for i, (key, _, _) in enumerate(NAV, 1):
            self.bind_all(f"<Control-Key-{i}>", lambda e, k=key: self.user and self.show(k))
        self.bind_all("<Control-t>", lambda e: self.after(10, self.toggle_theme))
        self.bind_all("<Control-i>", lambda e: self.user and self.import_shortcut())
        self.bind_all("<F5>", lambda e: self.user and self.changed())
        self.sync_all()
        self.auto_backup()
        self.show("home")

    def import_shortcut(self):
        self.show("data")
        self.pages["data"].import_file()

    def nav_item(self, parent, key, text):
        cell = tk.Frame(parent, bg=C["bar"], cursor="hand2")
        cell.pack(side="left")
        lab = tk.Label(cell, text=text, bg=C["bar"], fg=C["bar_fg"], font=(FF, 10, "bold"), padx=14, pady=15)
        lab.pack()
        line = tk.Frame(cell, bg=C["bar"], height=3)
        line.pack(fill="x", side="bottom")
        item = {"lab": lab, "text": text}

        def paint(hover=False):
            act = self.current == key
            lab.config(fg=C["bar_on"] if act or hover else C["bar_fg"])
            line.config(bg=C["bar_line"] if act else C["bar"])

        item["paint"] = paint
        for w in (cell, lab):
            w.bind("<Button-1>", lambda e, k=key: self.show(k))
            w.bind("<Enter>", lambda e: paint(True))
            w.bind("<Leave>", lambda e: paint())
        return item

    def show(self, key):
        if self.current:
            self.pages[self.current].pack_forget()
        self.current = key
        self.pages[key].pack(fill="both", expand=True)
        self.pages[key].refresh()
        for it in self.items.values():
            it["paint"]()
        self.update_badges()

    def update_badges(self):
        st = self.summary()
        n = st["alertas"]
        it = self.items.get("alerts")
        if it:
            it["lab"].config(text=it["text"] + (f"  ({n})" if n else ""))
        if self.status is not None:
            emp = self.company()["nome"] or "Sua empresa"
            self.status.config(text=f"{emp}   |   {st['series']} indicadores   {st['pontos']} medições   {n} alertas ativos   |   "
                                    f"v{VERSION}   |   Ctrl+1..8 navegam · Ctrl+I importa · Ctrl+T tema · F5 atualiza")

    def changed(self):
        self._ins = None
        if self.current:
            self.pages[self.current].refresh()
        self.update_badges()

    # ---- dados ----
    def company(self):
        return self.db.one("SELECT * FROM companies WHERE user_id=?", (self.user["id"],))

    def auto_backup(self):
        """Uma cópia do banco por dia (guarda as 7 últimas)."""
        try:
            d = os.path.join(APP_DIR, "backups")
            os.makedirs(d, exist_ok=True)
            path = os.path.join(d, f"dados_{datetime.now():%Y%m%d}.db")
            if not os.path.exists(path):
                dst = sqlite3.connect(path)
                self.db.con.backup(dst)
                dst.close()
                for f in sorted(x for x in os.listdir(d) if x.startswith("dados_") and x.endswith(".db"))[:-7]:
                    os.remove(os.path.join(d, f))
        except (OSError, sqlite3.Error):
            pass

    def default_series(self, rows=None):
        """Primeiro indicador que já tem medições (senão o primeiro da lista)."""
        rows = rows or self.db.q("SELECT * FROM series WHERE user_id=? ORDER BY categoria, nome", (self.user["id"],))
        for r in rows:
            if self.db.one("SELECT 1 FROM points WHERE series_id=? LIMIT 1", (r["id"],)):
                return r["id"]
        return rows[0]["id"] if rows else None

    def series_by_name(self):
        return {r["nome"]: r["id"] for r in
                self.db.q("SELECT id,nome FROM series WHERE user_id=? ORDER BY nome", (self.user["id"],))}

    def points(self, sid):
        return self.db.q("SELECT id,ts,valor FROM points WHERE series_id=? ORDER BY ts,id", (sid,))

    def insights(self):
        if self._ins is None:
            self._ins = build_insights(self)
        return self._ins

    def goal_stats(self):
        hit = tot = 0
        for s in self.db.q("SELECT * FROM series WHERE user_id=? AND meta IS NOT NULL", (self.user["id"],)):
            v = [p["valor"] for p in self.points(s["id"])]
            gp = goal_pct(v[-1] if v else None, s["meta"], s["sentido"])
            if gp is not None:
                tot += 1
                hit += gp >= 100
        return hit, tot

    def sync_alerts(self, sid):
        s = self.db.one("SELECT * FROM series WHERE id=?", (sid,))
        if not s:
            return
        pts = self.points(sid)
        self.db.con.execute("DELETE FROM alerts WHERE series_id=? AND lido=0", (sid,))
        for i, tipo, sev, msg in detect([p["valor"] for p in pts], s["lmin"], s["lmax"]):
            self.db.con.execute(
                "INSERT OR IGNORE INTO alerts(user_id,series_id,point_id,ts,tipo,sev,msg,lido) "
                "VALUES(?,?,?,?,?,?,?,0)", (self.user["id"], sid, pts[i]["id"], pts[i]["ts"], tipo, sev, msg))
        self.db.con.commit()

    def sync_all(self):
        for sid in self.series_by_name().values():
            self.sync_alerts(sid)

    def summary(self):
        uid = self.user["id"]
        ns = self.db.one("SELECT COUNT(*) c FROM series WHERE user_id=?", (uid,))["c"]
        npt = self.db.one("""SELECT COUNT(*) c FROM points p JOIN series s ON s.id=p.series_id
                             WHERE s.user_id=?""", (uid,))["c"]
        cnt = {r["sev"]: r["c"] for r in self.db.q(
            "SELECT sev, COUNT(*) c FROM alerts WHERE user_id=? AND lido=0 GROUP BY sev", (uid,))}
        penal = sum(SEV_WEIGHT[k] * v for k, v in cnt.items())
        return {"series": ns, "pontos": npt, "alertas": sum(cnt.values()),
                "crit": cnt.get("crítico", 0), "alto": cnt.get("alto", 0),
                "saude": max(0, 100 - penal) if ns else 100}

    def add_template(self):
        """Cria os indicadores típicos do setor da empresa (sem medições)."""
        setor = self.company()["setor"] or "Outro"
        added = 0
        for nome, un, cat, sent in SETOR_KPIS.get(setor, SETOR_KPIS["Outro"]):
            if not self.db.one("SELECT 1 FROM series WHERE user_id=? AND nome=?", (self.user["id"], nome)):
                self.db.con.execute(
                    "INSERT INTO series(user_id,nome,unidade,categoria,sentido,criado) VALUES(?,?,?,?,?,?)",
                    (self.user["id"], nome, un, cat, sent, ts_str(datetime.now())))
                added += 1
        self.db.con.commit()
        return setor, added

    def seed_demo(self):
        """Cria 3 indicadores de exemplo com 60 dias de dados e algumas anomalias."""
        rnd = random.Random(42)
        end = datetime.now().replace(hour=12, minute=0, second=0, microsecond=0)
        specs = [("Vendas diárias", "R$ mil", 50, 8, 20, 85, 0.0),
                 ("Tempo de resposta", "ms", 220, 25, None, 330, 0.8),
                 ("Taxa de erros", "%", 1.2, 0.3, None, 2.5, 0.0)]
        for nome, un, base, sd, lmin, lmax, drift in specs:
            if self.db.one("SELECT 1 FROM series WHERE user_id=? AND nome=?", (self.user["id"], nome)):
                continue
            meta, sent, cat = DEMO[nome]
            sid = self.db.run(
                "INSERT INTO series(user_id,nome,unidade,lmin,lmax,meta,sentido,categoria,criado) "
                "VALUES(?,?,?,?,?,?,?,?,?)",
                (self.user["id"], nome, un, lmin, lmax, meta, sent, cat, ts_str(datetime.now())))
            for d in range(60):
                x = rnd.gauss(base, sd) + drift * max(0, d - 45) * sd / 6
                if d in (17, 41):
                    x += rnd.choice((-1, 1)) * sd * 3.4
                if d == 58 and nome == "Taxa de erros":
                    x = lmax + 0.6
                self.db.con.execute("INSERT INTO points(series_id,ts,valor) VALUES(?,?,?)",
                                    (sid, ts_str(end - timedelta(days=59 - d)), round(max(x, 0), 2)))
            self.db.con.commit()
            self.sync_alerts(sid)
        self.sel_series = self.sel_series or next(iter(self.series_by_name().values()), None)


if __name__ == "__main__":
    App().mainloop()
