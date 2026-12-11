#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Monitor Estatístico Pro  v4.0
-----------------------------
App desktop (Python + Tkinter, SEM dependências externas) para analisar os
dados de uma empresa: indicadores com metas, dados externos (CSV / Excel / JSON),
alertas automáticos, insights e relatório interativo estilo Power BI.

Novidades da v4.0
  * Interface nova: navegação por abas no topo, visual "papel + verde-petróleo"
    (claro) e escuro, tela de Início com índice de saúde e análise geral
  * DADOS EXTERNOS: importe CSV / TXT / JSON / XLSX, o app detecta colunas
    (número, data, texto), mostra perfil de qualidade, agrupamentos e correlações
  * Converta qualquer coluna numérica em indicador monitorado (com alertas)
  * Motor de insights: lê TUDO (indicadores + dados externos) e escreve conclusões
  * Explorar: banda ±2σ, anomalias, projeção dos próximos pontos, correlação
  * Relatório interativo em HTML (abas, filtro por categoria, modo escuro,
    gráficos SVG, mapa de correlação) -> Imprimir -> Salvar como PDF
  * Os dados da v2/v3 continuam valendo (mesma pasta ~/.monitor_estatistico)

Rodar:  python monitor_estatistico.py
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
import sys
import tkinter as tk
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime, timedelta
from html import escape
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# ----------------------------------------------------------------------------
# Configuração / temas
# ----------------------------------------------------------------------------
APP_NAME = "Monitor Estatístico Pro"
VERSION = "4.0"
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
        "bg": "#f5f3ee", "panel": "#ffffff", "card": "#ffffff", "input": "#faf9f6",
        "border": "#e2ded4", "text": "#1c1917", "muted": "#78716c",
        "accent": "#0f766e", "accent_hv": "#115e59", "on_accent": "#ffffff",
        "sel": "#ccfbf1", "sel_fg": "#1c1917", "hero": "#134e4a", "violet": "#7c3aed",
        "ok": "#16a34a", "warn": "#d97706", "high": "#ea580c", "crit": "#dc2626",
        "band": "#e7f3f1", "dg": ("#fee2e2", "#991b1b", "#fecaca"),
        "okb": ("#dcfce7", "#166534", "#bbf7d0")},
    "escuro": {
        "bg": "#0f1412", "panel": "#151c19", "card": "#1a2320", "input": "#212c28",
        "border": "#2d3b36", "text": "#e8efec", "muted": "#8aa097",
        "accent": "#2dd4bf", "accent_hv": "#5eead4", "on_accent": "#042f2a",
        "sel": "#134e4a", "sel_fg": "#ffffff", "hero": "#0d3b36", "violet": "#a78bfa",
        "ok": "#4ade80", "warn": "#fbbf24", "high": "#fb923c", "crit": "#f87171",
        "band": "#1d3530", "dg": ("#4a1d24", "#fecaca", "#7f1d1d"),
        "okb": ("#14391f", "#bbf7d0", "#166534")},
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
    try:
        with open(PREFS_PATH, encoding="utf-8") as f:
            return json.load(f).get("tema", "claro")
    except (OSError, ValueError):
        return "claro"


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
        s = s.replace(".", "").replace(",", ".")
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
                "%d-%m-%Y", "%Y/%m/%d"]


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


def detect(vals, lmin, lmax):
    """Retorna lista de (indice, tipo, severidade, mensagem)."""
    out, n = [], len(vals)
    if n == 0:
        return out
    mu = statistics.fmean(vals)
    sd = statistics.stdev(vals) if n > 1 else 0.0
    for i, x in enumerate(vals):
        if lmax is not None and x > lmax:
            out.append((i, "Limite", "crítico", f"Valor {fmt(x)} acima do limite máximo ({fmt(lmax)})"))
        elif lmin is not None and x < lmin:
            out.append((i, "Limite", "crítico", f"Valor {fmt(x)} abaixo do limite mínimo ({fmt(lmin)})"))
        if n >= 8 and sd > 0:
            z = (x - mu) / sd
            if abs(z) >= 3:
                out.append((i, "Z-score", "alto", f"Valor {fmt(x)} muito fora do padrão (z = {fmt(z)})"))
            elif abs(z) >= 2:
                out.append((i, "Z-score", "atenção", f"Valor {fmt(x)} fora do padrão (z = {fmt(z)})"))
    if n >= 8 and sd > 0:
        k = min(12, n)
        change = slope(vals[-k:]) * (k - 1)
        if abs(change) >= 1.5 * sd:
            sentido = "subida" if change > 0 else "queda"
            out.append((n - 1, "Tendência", "atenção",
                        f"{sentido.capitalize()} consistente nos últimos {k} pontos ({fmt(change)})"))
        last = vals[-7:]
        if len(last) == 7 and (all(x > mu for x in last) or all(x < mu for x in last)):
            lado = "acima" if last[-1] > mu else "abaixo"
            out.append((n - 1, "Sequência", "atenção", f"7 medições seguidas {lado} da média"))
    return out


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
    with open(path, "rb") as f:
        raw = f.read()
    text = None
    for enc in ("utf-8-sig", "cp1252"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    if text is None:
        text = raw.decode("latin-1")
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
        if re.search(r"(?i)\b(data|date|dia)\b", h):  # datas seriais do Excel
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


def save_dataset(db, uid, nome, fonte, cols, rows):
    did = db.run("INSERT INTO datasets(user_id,nome,fonte,criado,cols,n) VALUES(?,?,?,?,?,?)",
                 (uid, nome, fonte, ts_str(datetime.now()), json.dumps(cols, ensure_ascii=False), len(rows)))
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
                           f" · outliers {d['outliers']}")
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
            out.append({"nivel": "info", "titulo": f"{nome}: {p['outliers']} valores atípicos em “{p['nome']}”",
                        "texto": "Pontos muito distantes da maioria (regra do IQR). Confira se são erros de digitação ou casos reais."})
    dup = n - len({tuple(r) for r in rows})
    if dup and dup / n >= 0.01:
        out.append({"nivel": "warn", "titulo": f"{nome}: {dup} linhas duplicadas",
                    "texto": "Linhas idênticas inflam totais e contagens. Remova duplicatas na fonte antes de analisar."})
    for a, b, r in [t for t in corr_pairs(cols, rows) if abs(t[2]) >= 0.7][:2]:
        out.append({"nivel": "info", "titulo": f"{nome}: “{a}” e “{b}” andam juntas (r = {fmt(r)})",
                    "texto": f"Correlação {forca(r)} {'positiva' if r > 0 else 'negativa'}. Correlação não prova causa, mas indica onde investigar."})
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
        v = [p["valor"] for p in app.points(s["id"])]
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
                    f"Atual {fmt(v[-1])} {un}; meta {fmt(s['meta'])} {un}.")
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
                    f"Coeficiente de variação de {fmt(d['cv'], 0)}%: os valores oscilam bastante em torno da média.")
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
  nome TEXT NOT NULL, fonte TEXT, criado TEXT, cols TEXT, n INTEGER DEFAULT 0);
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
:root{--bg:#f5f3ee;--card:#fff;--text:#1c1917;--muted:#78716c;--line:#e2ded4;--accent:#0f766e;--violet:#7c3aed;
--ok:#16a34a;--warn:#d97706;--crit:#dc2626;--band:#e7f3f1;--hero:#134e4a}
body.dark{--bg:#0f1412;--card:#1a2320;--text:#e8efec;--muted:#8aa097;--line:#2d3b36;--accent:#2dd4bf;--violet:#a78bfa;
--ok:#4ade80;--warn:#fbbf24;--crit:#f87171;--band:#1d3530;--hero:#0d3b36}
*{box-sizing:border-box}body{margin:0;font-family:'Segoe UI',Helvetica,Arial,sans-serif;background:var(--bg);color:var(--text)}
header{background:var(--hero);color:#fff;padding:22px 36px 0}header h1{margin:0;font-size:24px}
header p{margin:4px 0 16px;opacity:.8;font-size:13px}
nav{display:flex;gap:4px;align-items:flex-end}nav .sp{flex:1}
nav button{background:none;border:0;color:#cfe8e4;padding:10px 16px;font-size:13px;font-weight:600;cursor:pointer;
border-bottom:3px solid transparent}nav button.on{color:#fff;border-color:#5eead4}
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
            f"{goal}<div class=st><span>Média <b>{fmt(d['media'])}</b></span><span>Mediana <b>{fmt(d['mediana'])}</b></span>"
            f"<span>Desvio <b>{fmt(d['dp'])}</b></span><span>Mín <b>{fmt(d['min'])}</b></span>"
            f"<span>Máx <b>{fmt(d['max'])}</b></span><span>n <b>{d['n']}</b></span></div></div>")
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
                boxes.append(f"<div class=box><h3>Distribuição de {X(cols[ni]['nome'])}</h3>"
                             f"{svg_hist([r[ni] for r in rows if r[ni] is not None])}</div>")
            if len(nums) >= 2:
                nm = nums[:8]
                names = [cols[j]["nome"] for j in nm]
                M = [[1.0 if a == b else pearson_pairs([r[a] for r in rows], [r[b] for r in rows]) for b in nm] for a in nm]
                boxes.append(f"<div class=box><h3>Mapa de correlação</h3>{svg_heat(names, M)}</div>")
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
        f"<div class=two><div><h2>Análise geral</h2>{ins_html}</div>"
        f"<div><h2>Atingimento das metas</h2><div class=box>{svg_hbar(goals, suffix='%')}</div></div></div></section>"
        f"<section class=page id=p2>{chips}<div class=grid>{''.join(cards) or '<p class=muted>Sem medições no período.</p>'}</div></section>"
        + (f"<section class=page id=p3>{data_html}</section>" if with_data and nds else "")
        + f"<section class=page id=p4><h2>Alertas ativos</h2><table><tr><th>Data</th><th>Indicador</th><th>Nível</th><th>Tipo</th>"
        f"<th>Detalhe</th></tr>{arows or '<tr><td colspan=5>Nenhum alerta ativo.</td></tr>'}</table>"
        + (f"<h2>Metas e observações</h2><div class=box>{X(e['metas']).replace(chr(10), '<br>')}</div>" if e["metas"] else "")
        + f"</section></main><footer>Gerado pelo {APP_NAME} v{VERSION}</footer><script>{REPORT_JS}</script></body></html>")
    return html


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


def make_tree(parent, cols, widths, height=8, hscroll=False):
    frame = tk.Frame(parent, bg=C["card"])
    tree = ttk.Treeview(frame, columns=[c[0] for c in cols], show="headings", height=height)
    for (cid, title), w in zip(cols, widths):
        tree.heading(cid, text=title)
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
    """Linha com banda ±2σ, limites, pontos em alerta, projeção e tooltip."""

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
            self.create_line(*[c for p in self.pts for c in p], fill=C["accent"], width=2, smooth=n > 3)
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
    """Barras horizontais (agrupamentos de dados externos)."""

    def __init__(self, master, **kw):
        super().__init__(master, bg=C["card"], highlightthickness=0, **kw)
        self.items, self.msg = [], ""
        self.bind("<Configure>", lambda e: self.draw())

    def plot(self, items, msg=""):
        self.items, self.msg = items[:12], msg
        self.draw()

    def draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 120 or h < 60:
            return
        if not self.items:
            self.create_text(w / 2, h / 2, text=self.msg or "Sem dados", fill=C["muted"], font=(FF, 10))
            return
        mx = max(abs(v) for _, v in self.items) or 1
        rh, lw = min(34, (h - 20) / len(self.items)), 180
        for i, (k, v) in enumerate(self.items):
            y = 10 + i * rh
            bw = (w - lw - 110) * abs(v) / mx
            self.create_text(lw - 8, y + rh / 2, text=str(k)[:26], anchor="e", fill=C["text"], font=(FF, 9))
            self.create_rectangle(lw, y + 4, lw + bw, y + rh - 4, fill=C["accent"], outline="")
            self.create_text(lw + bw + 8, y + rh / 2, text=fmt(v, 0 if abs(v) >= 1000 else 1),
                             anchor="w", fill=C["muted"], font=(FF, 9, "bold"))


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


class HomePage(Page):
    """Início: índice de saúde, números-chave, análise geral e próximos passos."""

    def __init__(self, master, app):
        super().__init__(master, app)
        self.hero = tk.Frame(self, bg=C["hero"])
        self.hero.pack(fill="x")
        hl = tk.Frame(self.hero, bg=C["hero"])
        hl.pack(side="left", padx=36, pady=26)
        self.h1 = label(hl, "", 22, True, "#ffffff")
        self.h1.pack(anchor="w")
        self.h2 = label(hl, "", 10, color="#bfe3de")
        self.h2.pack(anchor="w")
        self.stats = tk.Frame(hl, bg=C["hero"])
        self.stats.pack(anchor="w", pady=(18, 0))
        self.ring = tk.Canvas(self.hero, width=150, height=150, bg=C["hero"], highlightthickness=0)
        self.ring.pack(side="right", padx=44, pady=14)
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=32, pady=18)
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        left = tk.Frame(body, bg=C["bg"])
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        label(left, "ANÁLISE GERAL", 9, True, C["muted"]).pack(anchor="w", pady=(0, 6))
        self.feed = Scroll(left)
        self.feed.pack(fill="both", expand=True)
        right = panel(body, padx=18, pady=16)
        right.grid(row=0, column=1, sticky="nsew")
        label(right, "PRÓXIMOS PASSOS", 9, True, C["muted"]).pack(anchor="w", pady=(0, 8))
        self.steps = tk.Frame(right, bg=C["card"])
        self.steps.pack(fill="x")
        tk.Frame(right, bg=C["border"], height=1).pack(fill="x", pady=14)
        Btn(right, "Importar dados externos", lambda: app.show("data")).pack(fill="x", pady=3)
        Btn(right, "Gerar relatório interativo", lambda: app.show("report"), "ghost").pack(fill="x", pady=3)

    def draw_ring(self, pct):
        c = self.ring
        c.delete("all")
        col = "#4ade80" if pct >= 80 else "#fbbf24" if pct >= 50 else "#f87171"
        c.create_oval(16, 16, 134, 134, outline="#2f6b64", width=12)
        if pct > 0:
            c.create_arc(16, 16, 134, 134, start=90, extent=-min(359.9, pct * 3.6), style="arc",
                         width=12, outline=col)
        c.create_text(75, 68, text=f"{pct}%", fill="#ffffff", font=(FF, 24, "bold"))
        c.create_text(75, 96, text="saúde", fill="#bfe3de", font=(FF, 9))

    def refresh(self):
        a = self.app
        e, st = a.company(), a.summary()
        hit, tot = a.goal_stats()
        uid = a.user["id"]
        nds = a.db.one("SELECT COUNT(*) c FROM datasets WHERE user_id=?", (uid,))["c"]
        self.h1.config(text=f"Olá, {a.user['nome'].split()[0]}")
        self.h2.config(text=" · ".join(x for x in (e["nome"], e["setor"], e["porte"], e["cidade"]) if x)
                       or "Complete os dados da empresa em Ajustes")
        for w in self.stats.winfo_children():
            w.destroy()
        for i, (cap, val) in enumerate((("indicadores", st["series"]), ("medições", st["pontos"]),
                                        ("alertas ativos", st["alertas"]), ("metas batidas", f"{hit}/{tot}"),
                                        ("dados externos", nds))):
            f = tk.Frame(self.stats, bg=C["hero"])
            f.grid(row=0, column=i, padx=(0, 28))
            label(f, str(val), 20, True, "#ffffff").pack(anchor="w")
            label(f, cap, 9, color="#bfe3de").pack(anchor="w")
        self.draw_ring(st["saude"])
        self.feed.clear()
        items = a.insights()
        if not items:
            label(self.feed.inner, "Ainda não há o que analisar. Importe um arquivo em “Dados externos” ou crie "
                                   "indicadores com medições — as conclusões aparecem aqui.", 10, color=C["muted"],
                  wraplength=620, justify="left").pack(anchor="w", pady=20)
        for it in items[:12]:
            insight_card(self.feed.inner, it).pack(fill="x", pady=4, padx=(0, 6))
        for w in self.steps.winfo_children():
            w.destroy()
        todo = [(bool(e["nome"]), "Cadastrar os dados da empresa", "set"),
                (st["series"] > 0, "Criar indicadores do seu setor", "ind"),
                (nds > 0, "Importar dados externos", "data"),
                (tot > 0, "Definir metas nos indicadores", "ind"),
                (False, "Gerar o relatório interativo", "report")]
        for ok, text, key in todo:
            l = label(self.steps, ("✔  " if ok else "○  ") + text, 10, color=C["ok"] if ok else C["text"],
                      cursor="hand2")
            l.pack(anchor="w", pady=4)
            l.bind("<Button-1>", lambda ev, k=key: a.show(k))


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
        field(box, 2, 1, "Interpretação", lambda p: combo(p, self.v["sentido"], list(SENTIDOS.values()), 16))
        field(box, 3, 0, "Meta (opcional)", lambda p: entry(p, self.v["meta"], width=24))
        field(box, 4, 0, "Limite mínimo (alerta)", lambda p: entry(p, self.v["lmin"], width=24))
        field(box, 4, 1, "Limite máximo (alerta)", lambda p: entry(p, self.v["lmax"], width=16))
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
        Btn(bar, "Importar CSV p/ selecionado", self.import_csv, "ghost").pack(side="left")
        Btn(bar, "Exportar CSV", self.export_csv, "ghost").pack(side="left", padx=6)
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
        with open(path, encoding="utf-8-sig") as f:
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
            label(top, f"⚠ {n_al}", 9, True, C["warn"]).pack(side="right")
        label(box, s["nome"], 11, True).pack(anchor="w", pady=(4, 0))
        label(box, f"{fmt(v[-1]) if v else '—'} {un}", 22, True).pack(anchor="w")
        if var is not None:
            label(box, f"{arrow(var)} {fmt(abs(var), 1)}% vs. medição anterior", 9, True,
                  trend_color(var, s["sentido"])).pack(anchor="w")
        else:
            label(box, "sem comparação ainda", 9, color=C["muted"]).pack(anchor="w")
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
        rows = a.db.q("SELECT * FROM series WHERE user_id=? ORDER BY categoria, nome", (a.user["id"],))
        if not rows:
            label(self.grid_area.inner, "Nenhum indicador ainda. Use “Sugeridos para o meu setor”, “Dados de "
                                        "demonstração” — ou importe um arquivo em Dados externos e converta colunas em indicadores.",
                  11, color=C["muted"], wraplength=700, justify="left").pack(pady=40, anchor="w")
            return
        if a.sel_series not in {r["id"] for r in rows}:
            a.sel_series = rows[0]["id"]
        for c in range(3):
            self.grid_area.inner.columnconfigure(c, weight=1, uniform="c")
        for i, s in enumerate(rows):
            self.card(s).grid(row=i // 3, column=i % 3, sticky="nsew", padx=6, pady=6)


class ExplorePage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Explorar", "Gráfico com banda ±2σ, anomalias, projeção e estatística completa.")
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=32, pady=(0, 10))
        self.var, self.per = tk.StringVar(), tk.StringVar(value="Tudo")
        self.fcv = tk.BooleanVar(value=True)
        self.cb = combo(bar, self.var, [], 30)
        self.cb.pack(side="left")
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.pick())
        pc = combo(bar, self.per, ["7 dias", "30 dias", "90 dias", "Tudo"], 9)
        pc.pack(side="left", padx=8)
        pc.bind("<<ComboboxSelected>>", lambda e: self.draw())
        tk.Checkbutton(bar, text="Mostrar projeção (7 pontos)", variable=self.fcv, command=self.draw,
                       bg=C["bg"], fg=C["muted"], selectcolor=C["input"], activebackground=C["bg"],
                       activeforeground=C["text"], font=(FF, 9)).pack(side="left", padx=6)
        label(bar, "● fora do padrão   ▬ banda ±2σ   - - média   - - projeção", 8, color=C["muted"]).pack(side="right")
        mid = tk.Frame(self, bg=C["bg"])
        mid.pack(fill="both", expand=True, padx=32, pady=(0, 18))
        mid.columnconfigure(0, weight=3)
        mid.columnconfigure(1, weight=1)
        mid.rowconfigure(0, weight=3)
        mid.rowconfigure(1, weight=2)
        left = panel(mid)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12), pady=(0, 12))
        self.chart = LineChart(left, height=240)
        self.chart.pack(fill="both", expand=True, padx=8, pady=8)
        right = panel(mid)
        right.grid(row=0, column=1, sticky="nsew", pady=(0, 12))
        label(right, "Distribuição", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(12, 0))
        self.hist = Histogram(right, height=200)
        self.hist.pack(fill="both", expand=True, padx=8, pady=8)
        sp = panel(mid)
        sp.grid(row=1, column=0, sticky="nsew", padx=(0, 12))
        label(sp, "Estatística descritiva", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.stats = tk.Text(sp, height=7, bg=C["card"], fg=C["text"], relief="flat", font=("Courier New", 10),
                             highlightthickness=0, state="disabled")
        self.stats.pack(fill="both", expand=True, padx=14, pady=8)
        cor = panel(mid)
        cor.grid(row=1, column=1, sticky="nsew")
        label(cor, "Correlação de Pearson", 10, True, C["muted"]).pack(anchor="w", padx=14, pady=(10, 6))
        self.a, self.b = tk.StringVar(), tk.StringVar()
        self.ca, self.cb2 = combo(cor, self.a, [], 24), combo(cor, self.b, [], 24)
        self.ca.pack(padx=14, anchor="w")
        label(cor, "×", 11, True, bg=C["card"]).pack(anchor="w", padx=14)
        self.cb2.pack(padx=14, anchor="w")
        Btn(cor, "Calcular", self.calc).pack(anchor="w", padx=14, pady=8)
        self.res = label(cor, "", 10, True, wraplength=230, justify="left")
        self.res.pack(anchor="w", padx=14)

    def calc(self):
        m = self.app.series_by_name()
        if self.a.get() not in m or self.b.get() not in m:
            return
        r = pearson([p["valor"] for p in self.app.points(m[self.a.get()])],
                    [p["valor"] for p in self.app.points(m[self.b.get()])])
        if r is None:
            return self.res.config(text="Dados insuficientes (mín. 3 pontos variando)", fg=C["warn"])
        self.res.config(text=f"r = {fmt(r, 3)}\nR² = {fmt(r * r, 3)}\nCorrelação {forca(r)} "
                             f"{'positiva' if r > 0 else 'negativa'}", fg=C["ok"] if abs(r) >= .6 else C["text"])

    def pick(self):
        self.app.sel_series = self.app.series_by_name().get(self.var.get())
        self.draw()

    def draw(self):
        a, sid = self.app, self.app.sel_series
        self.stats.config(state="normal")
        self.stats.delete("1.0", "end")
        if not sid:
            self.chart.plot([], [], None, None, None, None, set())
            self.hist.plot([])
            self.stats.config(state="disabled")
            return
        s = a.db.one("SELECT * FROM series WHERE id=?", (sid,))
        pts = a.points(sid)
        dias = {"7 dias": 7, "30 dias": 30, "90 dias": 90}.get(self.per.get())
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
        if d:
            self.stats.insert("end",
                              f"N {d['n']:<8} Média {fmt(d['media']):<12} Mediana {fmt(d['mediana'])}\n"
                              f"Desvio {fmt(d['dp']):<9} CV {fmt(d['cv'], 1)}%\n"
                              f"Mín {fmt(d['min']):<9} Máx {fmt(d['max']):<10} Q1 {fmt(d['q1'])}  Q3 {fmt(d['q3'])}\n"
                              f"Assimetria {fmt(d['assim'])}   Tendência {fmt(d['tend'], 3)}/medição\n"
                              f"Meta: {fmt(s['meta'])}   Limites: {fmt(s['lmin'])} a {fmt(s['lmax'])}\n"
                              + (f"Projeção: {fmt(fc[0])} → {fmt(fc[-1])} (próximos {len(fc)})" if fc else ""))
        self.stats.config(state="disabled")

    def refresh(self):
        a = self.app
        sm = a.series_by_name()
        self.cb.config(values=list(sm))
        self.ca.config(values=list(sm))
        self.cb2.config(values=list(sm))
        if a.sel_series not in sm.values():
            a.sel_series = next(iter(sm.values()), None)
        self.var.set(next((k for k, v in sm.items() if v == a.sel_series), ""))
        self.draw()


class ToSeriesDialog(tk.Toplevel):
    """Transforma colunas numéricas de um conjunto de dados em indicadores monitorados."""

    def __init__(self, app, meta, cols, rows):
        super().__init__(app, bg=C["panel"])
        self.app, self.meta, self.cols, self.rows = app, meta, cols, rows
        self.title("Criar indicadores")
        self.transient(app)
        self.grab_set()
        box = tk.Frame(self, bg=C["panel"], padx=22, pady=18)
        box.pack()
        label(box, "Criar indicadores a partir dos dados", 14, True).grid(row=0, column=0, columnspan=2, sticky="w", padx=6)
        label(box, "Cada coluna numérica vira um indicador diário (com alertas, metas e estatística).", 9,
              color=C["muted"]).grid(row=1, column=0, columnspan=2, sticky="w", padx=6, pady=(0, 8))
        dcols = [c["nome"] for c in cols if c["tipo"] == "data"]
        self.dv, self.av = tk.StringVar(value=dcols[0] if dcols else ""), tk.StringVar(value="Soma")
        field(box, 2, 0, "Coluna de data", lambda p: combo(p, self.dv, dcols, 26))
        field(box, 2, 1, "Agrupar por dia usando", lambda p: combo(p, self.av, ["Soma", "Média", "Máximo", "Mínimo"], 16))
        nf = tk.Frame(box, bg=C["panel"])
        nf.grid(row=3, column=0, columnspan=2, sticky="w", padx=6, pady=6)
        label(nf, "Colunas numéricas", 9, color=C["muted"]).pack(anchor="w")
        self.cv = {}
        for j, c in enumerate(cols):
            if c["tipo"] == "num":
                self.cv[j] = tk.BooleanVar(value=len(self.cv) < 6)
                check(nf, c["nome"], self.cv[j]).pack(anchor="w")
        bt = tk.Frame(box, bg=C["panel"])
        bt.grid(row=4, column=0, columnspan=2, sticky="e", pady=(12, 0))
        Btn(bt, "Cancelar", self.destroy, "ghost").pack(side="left", padx=6)
        Btn(bt, "Criar indicadores", self.run).pack(side="left")

    def run(self):
        a = self.app
        di = next((j for j, c in enumerate(self.cols) if c["nome"] == self.dv.get() and c["tipo"] == "data"), None)
        picked = [j for j, v in self.cv.items() if v.get()]
        if di is None or not picked:
            return messagebox.showerror("Indicadores", "Escolha a coluna de data e ao menos uma coluna numérica.",
                                        parent=self)
        fn = {"Soma": sum, "Média": statistics.fmean, "Máximo": max, "Mínimo": min}[self.av.get()]
        made = skipped = 0
        for j in picked:
            acc = {}
            for r in self.rows:
                if r[di] and r[j] is not None:
                    acc.setdefault(r[di][:10], []).append(r[j])
            if not acc:
                continue
            nome = self.cols[j]["nome"]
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
        messagebox.showinfo("Indicadores", f"{made} indicador(es) criado(s)" + (f"; {skipped} já existiam." if skipped else "."))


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
        did = save_dataset(self.app.db, self.app.user["id"], nome, os.path.basename(self.path), self.cols, self.data)
        self.destroy()
        self.done(did)


class DatasetsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Dados externos", "Importe CSV, Excel (.xlsx) ou JSON, explore as colunas e transforme em indicadores.")
        Btn(self.actions, "+ Importar arquivo", self.import_file).pack(side="left")
        Btn(self.actions, "Criar indicadores", self.to_series, "ghost").pack(side="left", padx=8)
        Btn(self.actions, "Excluir", self.delete, "danger").pack(side="left")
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
        self.hint = label(L, "Formatos: .csv .txt .tsv .json .xlsx\nO tipo de cada coluna é detectado\nautomaticamente.",
                          9, color=C["muted"], justify="left")
        self.hint.pack(anchor="w", padx=14, pady=(0, 12))
        R = panel(body)
        R.grid(row=0, column=1, sticky="nsew")
        self.nb = ttk.Notebook(R)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.t_prev, self.t_cols = tk.Frame(self.nb, bg=C["card"]), tk.Frame(self.nb, bg=C["card"])
        self.t_grp, self.t_cor = tk.Frame(self.nb, bg=C["card"]), tk.Frame(self.nb, bg=C["card"])
        for f, t in ((self.t_prev, "Prévia"), (self.t_cols, "Colunas e qualidade"),
                     (self.t_grp, "Agrupar"), (self.t_cor, "Correlações")):
            self.nb.add(f, text=t)
        self.prev_holder = tk.Frame(self.t_prev, bg=C["card"])
        self.prev_holder.pack(fill="both", expand=True, padx=4, pady=4)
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
        fr3, self.rtree = make_tree(self.t_cor, [("a", "Coluna A"), ("b", "Coluna B"), ("r", "r de Pearson"),
                                                 ("f", "Leitura")], [200, 200, 110, 220], 12)
        fr3.pack(fill="both", expand=True, padx=4, pady=4)
        self.cur = None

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

    def select(self):
        sel = self.list.selection()
        if sel:
            self.app.sel_dataset = int(sel[0])
            self.load()

    def load(self):
        did = self.app.sel_dataset
        meta, cols, rows = load_dataset(self.app.db, did) if did else (None, [], [])
        self.cur = (meta, cols, rows) if meta else None
        for w in self.prev_holder.winfo_children():
            w.destroy()
        self.ctree.delete(*self.ctree.get_children())
        self.rtree.delete(*self.rtree.get_children())
        if not meta:
            label(self.prev_holder, "Importe um arquivo para começar.", 11, color=C["muted"]).pack(pady=40)
            self.bars.plot([], "Selecione um conjunto de dados")
            return
        fr, tree = make_tree(self.prev_holder, [(f"c{j}", c["nome"]) for j, c in enumerate(cols)],
                             [max(90, min(220, len(c["nome"]) * 11)) for c in cols], 14, hscroll=True)
        fr.pack(fill="both", expand=True)
        for r in rows[:200]:
            tree.insert("", "end", values=[fmt(v) if isinstance(v, float) else ("" if v is None else v) for v in r])
        for p in profile_columns(cols, rows):
            self.ctree.insert("", "end", values=(p["nome"], TIPO_NOME[p["tipo"]],
                                                 f"{fmt(p['vazios'] / p['n'] * 100, 0)}%" if p["n"] else "—",
                                                 p["unicos"], p["resumo"]))
        for a, b, r in corr_pairs(cols, rows):
            self.rtree.insert("", "end", values=(a, b, fmt(r, 3), f"{forca(r)} {'positiva' if r > 0 else 'negativa'}"))
        cats = [c["nome"] for c in cols if c["tipo"] == "cat"]
        nums = [c["nome"] for c in cols if c["tipo"] == "num"]
        self.gcc.config(values=cats)
        self.gnc.config(values=nums)
        self.gc.set(cats[0] if cats else "")
        self.gn.set(nums[0] if nums else "")
        self.draw_group()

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
        self.bars.plot(group([r[cj] for r in rows], [r[nj] if nj is not None else None for r in rows], agg))

    def refresh(self):
        a = self.app
        self.list.delete(*self.list.get_children())
        for d in a.db.q("SELECT * FROM datasets WHERE user_id=? ORDER BY id DESC", (a.user["id"],)):
            self.list.insert("", "end", iid=str(d["id"]), values=(d["nome"], d["n"], len(json.loads(d["cols"]))))
        ids = {int(i) for i in self.list.get_children()}
        if a.sel_dataset not in ids:
            a.sel_dataset = next(iter(sorted(ids, reverse=True)), None)
        if a.sel_dataset:
            self.list.selection_set(str(a.sel_dataset))
        self.load()


class AlertsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Alertas", "Tudo que saiu do padrão. Marque como lido depois de tratar.")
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
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Relatório", "Analisa tudo (indicadores + dados externos) e monta um painel interativo estilo Power BI.")
        box = panel(self, padx=20, pady=16)
        box.pack(fill="x", padx=32)
        box.columnconfigure(0, weight=1)
        self.title_v, self.per = tk.StringVar(), tk.StringVar(value="Tudo")
        self.use_data, self.use_ins = tk.BooleanVar(value=True), tk.BooleanVar(value=True)
        field(box, 0, 0, "Título do relatório (opcional)", lambda p: entry(p, self.title_v, width=50))
        field(box, 0, 1, "Período dos indicadores", lambda p: combo(p, self.per, ["30 dias", "90 dias", "Tudo"], 14))
        opts = tk.Frame(box, bg=C["card"])
        opts.grid(row=1, column=0, columnspan=2, sticky="w", padx=6)
        check(opts, "Incluir dados externos", self.use_data).pack(side="left")
        check(opts, "Incluir análise geral (insights)", self.use_ins).pack(side="left", padx=12)
        bt = tk.Frame(box, bg=C["card"])
        bt.grid(row=2, column=0, columnspan=2, sticky="w", padx=6, pady=(12, 0))
        Btn(bt, "Gerar relatório interativo (HTML)", self.export_html).pack(side="left")
        Btn(bt, "Exportar alertas (CSV)", self.export_alerts, "ghost").pack(side="left", padx=8)
        Btn(bt, "Salvar análise (.txt)", self.save_txt, "ghost").pack(side="left")
        label(self, "PRÉVIA DA ANÁLISE QUE ENTRA NO RELATÓRIO", 9, True, C["muted"]).pack(anchor="w", padx=32, pady=(18, 6))
        self.feed = Scroll(self)
        self.feed.pack(fill="both", expand=True, padx=32, pady=(0, 18))

    def export_html(self):
        path = filedialog.asksaveasfilename(defaultextension=".html", initialfile="relatorio.html",
                                            filetypes=[("Página HTML", "*.html")])
        if not path:
            return
        dias = {"30 dias": 30, "90 dias": 90}.get(self.per.get())
        html = html_report(self.app, self.title_v.get(), dias, self.use_data.get(), self.use_ins.get())
        with open(path, "w", encoding="utf-8") as f:
            f.write(html)
        webbrowser.open(Path(path).resolve().as_uri())
        messagebox.showinfo("Relatório", "Aberto no navegador. Use as abas, o filtro por categoria e o botão "
                                         "“Imprimir / PDF” para salvar em PDF.")

    def save_txt(self):
        path = filedialog.asksaveasfilename(defaultextension=".txt", initialfile="analise.txt")
        if path:
            e = self.app.company()
            L = [f"ANÁLISE — {e['nome'] or 'Empresa'}  ({datetime.now():%d/%m/%Y %H:%M})", "=" * 60]
            for it in self.app.insights():
                L += [f"[{it['nivel'].upper()}] {it['titulo']}", f"    {it['texto']}", ""]
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(L))

    def export_alerts(self):
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="alertas.csv")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["data", "indicador", "tipo", "nivel", "detalhe", "lido"])
            for r in self.app.db.q("""SELECT a.*, s.nome sn FROM alerts a JOIN series s ON s.id=a.series_id
                                      WHERE a.user_id=? ORDER BY a.ts""", (self.app.user["id"],)):
                w.writerow([r["ts"], r["sn"], r["tipo"], r["sev"], r["msg"], r["lido"]])

    def refresh(self):
        self.feed.clear()
        items = self.app.insights()
        if not items:
            label(self.feed.inner, "Nada para analisar ainda.", 10, color=C["muted"]).pack(anchor="w", pady=10)
        for it in items:
            insight_card(self.feed.inner, it).pack(fill="x", pady=4, padx=(0, 6))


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


class SettingsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app)
        self.header("Ajustes", "Dados da empresa, conta, tema e backup.")
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=32, pady=(0, 22))
        self.company, self.account = CompanyPanel(nb, app), AccountPanel(nb, app)
        nb.add(self.company, text="Empresa")
        nb.add(self.account, text="Conta, tema e backup")

    def refresh(self):
        self.company.refresh()
        self.account.refresh()


# ----------------------------------------------------------------------------
# Aplicação
# ----------------------------------------------------------------------------
NAV = [("home", "Início", HomePage), ("ind", "Indicadores", IndicatorsPage), ("exp", "Explorar", ExplorePage),
       ("data", "Dados externos", DatasetsPage), ("alerts", "Alertas", AlertsPage),
       ("report", "Relatório", ReportPage), ("set", "Ajustes", SettingsPage)]


class App(tk.Tk):
    def __init__(self, db_path=DB_PATH):
        super().__init__()
        self.title(f"{APP_NAME} {VERSION}")
        self.geometry("1360x860")
        self.minsize(1180, 720)
        self.tema = load_theme()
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
        try:
            with open(PREFS_PATH, "w", encoding="utf-8") as f:
                json.dump({"tema": nome}, f)
        except OSError:
            pass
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
        self.pages, self.items, self.current = {}, {}, None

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
        label(left, "◢◤", 34, True, "#5eead4").pack(anchor="w", padx=34, pady=(44, 0))
        label(left, "Monitor\nEstatístico Pro", 22, True, "#ffffff", justify="left").pack(anchor="w", padx=34, pady=6)
        label(left, "Seus indicadores e seus dados\nexternos em um só lugar, com\nrelatórios no estilo Power BI.",
              10, color="#bfe3de", justify="left").pack(anchor="w", padx=34, pady=8)
        for t in ("✔ Importa CSV, Excel e JSON", "✔ Metas, alertas e projeções", "✔ Análise geral automática",
                  "✔ Relatório interativo em HTML/PDF"):
            label(left, t, 10, color="#d9f2ee").pack(anchor="w", padx=34, pady=3)
        label(left, "", 4).pack(expand=True)
        tg = tk.Label(left, text="◐  Tema claro / escuro", bg=C["hero"], fg="#9fd6cf", font=(FF, 9), cursor="hand2")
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

    # ---- shell principal: navegação por abas no topo ----
    def show_main(self):
        self.clear()
        self._ins = None
        top = tk.Frame(self.container, bg=C["panel"], highlightthickness=1, highlightbackground=C["border"])
        top.pack(fill="x")
        label(top, "◢◤ Monitor Pro", 14, True, C["accent"]).pack(side="left", padx=(26, 28), pady=12)
        for key, text, _ in NAV:
            self.items[key] = self.nav_item(top, key, text)
        emp = self.company()
        right = tk.Frame(top, bg=C["panel"])
        right.pack(side="right", padx=22)
        tg = tk.Label(right, text="◐", bg=C["panel"], fg=C["muted"], font=(FF, 14), cursor="hand2")
        tg.pack(side="right", padx=(12, 0))
        tg.bind("<Button-1>", lambda e: self.after(10, self.toggle_theme))
        label(right, f"{(emp['nome'] or 'Sua empresa')[:28]}  ·  @{self.user['username']}", 9,
              color=C["muted"]).pack(side="right")
        content = tk.Frame(self.container, bg=C["bg"])
        content.pack(fill="both", expand=True)
        for key, _, cls in NAV:
            self.pages[key] = cls(content, self)
        self.sync_all()
        self.show("home")

    def nav_item(self, parent, key, text):
        cell = tk.Frame(parent, bg=C["panel"], cursor="hand2")
        cell.pack(side="left")
        lab = tk.Label(cell, text=text, bg=C["panel"], fg=C["muted"], font=(FF, 11, "bold"), padx=14, pady=14)
        lab.pack()
        bar = tk.Frame(cell, bg=C["panel"], height=3)
        bar.pack(fill="x", side="bottom")
        item = {"lab": lab, "text": text}

        def paint(hover=False):
            act = self.current == key
            lab.config(fg=C["accent"] if act else C["text"] if hover else C["muted"])
            bar.config(bg=C["accent"] if act else C["panel"])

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
        n = self.summary()["alertas"]
        it = self.items.get("alerts")
        if it:
            it["lab"].config(text=it["text"] + (f"  ●{n}" if n else ""))

    def changed(self):
        self._ins = None
        if self.current:
            self.pages[self.current].refresh()
        self.update_badges()

    # ---- dados ----
    def company(self):
        return self.db.one("SELECT * FROM companies WHERE user_id=?", (self.user["id"],))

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
