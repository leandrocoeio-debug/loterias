#!/usr/bin/env python3
"""
Monitor de Loterias Caixa.

Comandos:
  python loterias.py atualizar [--loteria megasena] [--retro]
  python loterias.py conferir  [--loteria megasena]
  python loterias.py analise   [--loteria megasena]
  python loterias.py excel
  python loterias.py html
  python loterias.py probabilidades [--loteria megasena --aposta 8]
  python loterias.py simular   [--loteria megasena --aposta 8]

Dependências: pip install requests openpyxl
"""
import argparse
import json
import math
import os
import re
import sqlite3
import sys
import time
from collections import Counter
from datetime import datetime

import requests

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "loterias.db")
SAIDA = os.path.join(BASE_DIR, "saida")
# Certificado baixado do site da Caixa (ver SKILL.md). Se não existir, usa o padrão.
CERT = os.path.join(BASE_DIR, "servicebus2.caixa.gov.br.cer")
PAUSA = 0.4  # segundos entre requisições, para não sobrecarregar o site

CAIXA_API = "https://servicebus2.caixa.gov.br/portaldeloterias/api/{slug}/{concurso}"
# Fonte de conferência: URL de um site de resultados. Substitua pelo que você escolher.
# O formato da página varia, por isso o parser fica em conferir_fonte_secundaria().
FONTE_SECUNDARIA = "https://api.guidi.dev.br/loteria/{slug}/{concurso}"

# N = números no volante, n = dezenas sorteadas, faixas = acertos que pagam prêmio
LOTERIAS = {
    "megasena":   {"nome": "Mega-Sena",   "N": 60, "n": 6,  "faixas": [4, 5, 6]},
    "lotofacil":  {"nome": "Lotofácil",   "N": 25, "n": 15, "faixas": [11, 12, 13, 14, 15]},
    "quina":      {"nome": "Quina",       "N": 80, "n": 5,  "faixas": [2, 3, 4, 5]},
    "lotomania":  {"nome": "Lotomania",   "N": 100, "n": 20, "faixas": [15, 16, 17, 18, 19, 20]},
    "duplasena":  {"nome": "Dupla Sena",  "N": 50, "n": 6,  "faixas": [3, 4, 5, 6]},
    "timemania":  {"nome": "Timemania",   "N": 80, "n": 7,  "faixas": [3, 4, 5, 6, 7]},
    "diadesorte": {"nome": "Dia de Sorte", "N": 31, "n": 7, "faixas": [4, 5, 6, 7]},
    "supersete":  {"nome": "Super Sete",  "N": 9,  "n": 7,  "faixas": [4, 5, 6, 7]},
    # Federal e Loteca têm formato próprio (bilhetes e jogos), por isso não entram na análise numérica.
    "federal":    {"nome": "Federal",     "N": None, "n": None, "faixas": []},
    "loteca":     {"nome": "Loteca",      "N": None, "n": None, "faixas": []},
}
ANALISAVEIS = [k for k, v in LOTERIAS.items() if v["N"]]

# Preços de referência por jogo, em reais, conforme tabela da Caixa (conferir antes de apostar).
PRECOS = {
    "megasena": {6: 5.00, 7: 35.00, 8: 140.00, 9: 420.00, 10: 1260.00, 11: 3465.00, 12: 6930.00},
    "lotofacil": {15: 3.00, 16: 48.00, 17: 408.00, 18: 2448.00},
    "quina": {5: 2.50, 6: 15.00, 7: 52.50, 8: 180.00, 9: 540.00, 10: 1620.00},
}



# ---------------------------------------------------------------- banco de dados

def conectar():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("""
        CREATE TABLE IF NOT EXISTS sorteios (
            loteria TEXT, concurso INTEGER, data TEXT,
            dezenas TEXT, premios TEXT, fonte TEXT, status TEXT,
            atualizado_em TEXT,
            PRIMARY KEY (loteria, concurso)
        )""")
    con.execute("""
        CREATE TABLE IF NOT EXISTS divergencias (
            loteria TEXT, concurso INTEGER, dezenas_caixa TEXT,
            dezenas_secundaria TEXT, registrado_em TEXT,
            PRIMARY KEY (loteria, concurso)
        )""")
    return con


def salvar(con, loteria, concurso, data, dezenas, premios, fonte, status):
    con.execute(
        "INSERT OR REPLACE INTO sorteios VALUES (?,?,?,?,?,?,?,?)",
        (loteria, concurso, data, json.dumps(dezenas), json.dumps(premios),
         fonte, status, datetime.now().isoformat(timespec="seconds")),
    )
    con.commit()


# ---------------------------------------------------------------- coleta

def buscar_caixa(slug, concurso=None):
    """Consulta a API da Caixa. Retorna dict normalizado ou None."""
    url = CAIXA_API.format(slug=slug, concurso=concurso or "")
    verify = CERT if os.path.exists(CERT) else True
    try:
        r = requests.get(url, timeout=20, verify=verify)
        r.raise_for_status()
        j = r.json()
    except Exception as e:
        print(f"  [caixa] falha em {slug} {concurso or 'último'}: {e}")
        return None
    # Campos da API da Caixa (verificar na primeira execução se a estrutura mudou)
    dezenas = j.get("listaDezenas") or j.get("dezenasOrdemSorteio") or []
    try:
        dezenas = sorted(int(d) for d in dezenas)
    except ValueError:
        return None
    if not dezenas:  # site às vezes publica sem as bolas (já aconteceu antes)
        return None
    return {
        "concurso": int(j["numero"]) if "numero" in j else int(j["concurso"]),
        "data": j.get("dataApuracao") or j.get("data"),
        "dezenas": dezenas,
        "premios": j.get("listaRateioPremio", []),
    }


def buscar_secundaria(slug, concurso):
    """Fonte de conferência/reserva. Retorna lista de dezenas ou None."""
    try:
        r = requests.get(FONTE_SECUNDARIA.format(slug=slug, concurso=concurso), timeout=20)
        r.raise_for_status()
        j = r.json()
        dezenas = j.get("dezenas") or j.get("dezenasOrdemSorteio") or []
        return sorted(int(d) for d in dezenas) or None
    except Exception as e:
        print(f"  [secundária] falha em {slug} {concurso}: {e}")
        return None


def ultimo_concurso_caixa(slug):
    d = buscar_caixa(slug)
    return d["concurso"] if d else None


def atualizar(con, slugs, retro=False):
    for slug in slugs:
        if not LOTERIAS[slug]["N"] and slug not in ("federal", "loteca"):
            continue
        print(f"\n== {LOTERIAS[slug]['nome']} ==")
        ultimo = ultimo_concurso_caixa(slug)
        if not ultimo:
            print("  Caixa indisponível. Tentando fonte reserva para o último concurso...")
            # Sem o número do último concurso não há como buscar a reserva; aborta esta loteria.
            continue
        ja = {r["concurso"] for r in con.execute(
            "SELECT concurso FROM sorteios WHERE loteria=?", (slug,))}
        inicio = 1 if retro else ultimo
        faltam = [c for c in range(inicio, ultimo + 1) if c not in ja]
        print(f"  último concurso: {ultimo} | a baixar: {len(faltam)}")
        for c in faltam:
            d = buscar_caixa(slug, c)
            time.sleep(PAUSA)
            if d:
                salvar(con, slug, c, d["data"], d["dezenas"], d["premios"], "caixa", "ok")
            else:
                # Caixa falhou: tenta a fonte reserva e marca como tal
                s = buscar_secundaria(slug, c)
                time.sleep(PAUSA)
                if s:
                    salvar(con, slug, c, None, s, [], "reserva", "reserva")
                else:
                    print(f"  concurso {c} não obtido")
            if c % 100 == 0:
                print(f"  ... {c}")
        print("  concluído")


def conferir_fonte_secundaria(con, slugs):
    """Compara dezenas da Caixa com a fonte secundária. Divergências vão para a tabela própria."""
    for slug in slugs:
        rows = con.execute(
            "SELECT concurso, dezenas FROM sorteios WHERE loteria=? AND fonte='caixa' "
            "ORDER BY concurso DESC LIMIT 20", (slug,)).fetchall()
        print(f"\n== Conferência: {LOTERIAS[slug]['nome']} (últimos {len(rows)}) ==")
        for r in rows:
            caixa = json.loads(r["dezenas"])
            sec = buscar_secundaria(slug, r["concurso"])
            time.sleep(PAUSA)
            if sec is None:
                print(f"  {r['concurso']}: fonte secundária indisponível")
            elif sec == caixa:
                print(f"  {r['concurso']}: confere")
            else:
                print(f"  {r['concurso']}: DIVERGÊNCIA")
                con.execute("INSERT OR REPLACE INTO divergencias VALUES (?,?,?,?,?)",
                            (slug, r["concurso"], json.dumps(caixa), json.dumps(sec),
                             datetime.now().isoformat(timespec="seconds")))
                con.execute("UPDATE sorteios SET status='divergente' WHERE loteria=? AND concurso=?",
                            (slug, r["concurso"]))
    con.commit()


# ---------------------------------------------------------------- probabilidades

def prob_acertos(N, n, k, j):
    """P(exatamente j números do volante acertados), aposta de k números, sorteio de n de N."""
    return math.comb(n, j) * math.comb(N - n, k - j) / math.comb(N, k)


def tabela_probabilidades(slug, aposta=None):
    cfg = LOTERIAS[slug]
    N, n = cfg["N"], cfg["n"]
    k = aposta or n
    linhas = []
    for j in range(max(0, k - n), min(k, n) + 1):
        p = prob_acertos(N, n, k, j)
        if p == 0:
            continue
        premia = j in cfg["faixas"]
        linhas.append({"acertos": j, "probabilidade": p,
                       "uma_em": (1 / p) if p else None, "premia": premia})
    return linhas


def prob_premio_total(slug, aposta=None):
    cfg = LOTERIAS[slug]
    return sum(l["probabilidade"] for l in tabela_probabilidades(slug, aposta) if l["premia"])


# ---------------------------------------------------------------- análises

def carregar(con, slug):
    rows = con.execute(
        "SELECT concurso, data, dezenas FROM sorteios WHERE loteria=? ORDER BY concurso",
        (slug,)).fetchall()
    return [(r["concurso"], r["data"], json.loads(r["dezenas"])) for r in rows]


def analisar(con, slug):
    cfg = LOTERIAS[slug]
    sorteios = carregar(con, slug)
    if not sorteios:
        return None
    N, n = cfg["N"], cfg["n"]
    freq = Counter()
    ultimo_visto = {}
    for conc, _, dz in sorteios:
        freq.update(dz)
        for d in dz:
            ultimo_visto[d] = conc
    ultimo_conc = sorteios[-1][0]
    atraso = {d: ultimo_conc - ultimo_visto.get(d, 0) for d in range(1, N + 1)}
    esperado = len(sorteios) * n / N  # frequência esperada por número se o sorteio for aleatório
    somas = [sum(dz) for _, _, dz in sorteios]
    pares = [sum(1 for d in dz if d % 2 == 0) for _, _, dz in sorteios]
    media_soma = sum(somas) / len(somas)
    dp_soma = (sum((s - media_soma) ** 2 for s in somas) / len(somas)) ** 0.5
    return {
        "sorteios": len(sorteios),
        "primeiro": sorteios[0][0],
        "ultimo": ultimo_conc,
        "frequencia": sorted(((d, freq.get(d, 0)) for d in range(1, N + 1)),
                             key=lambda x: -x[1]),
        "esperado_por_numero": esperado,
        "atraso": sorted(atraso.items(), key=lambda x: -x[1])[:10],
        "pares_dist": Counter(pares),
        "soma_media": media_soma,
        "soma_dp": dp_soma,
        "soma_min": min(somas),
        "soma_max": max(somas),
        "faixa_soma": Counter((s // 20) * 20 for s in somas),
    }


def imprimir_analise(con, slug):
    cfg = LOTERIAS[slug]
    a = analisar(con, slug)
    if not a:
        print(f"{cfg['nome']}: sem dados. Rode 'atualizar' primeiro.")
        return
    print(f"\n### {cfg['nome']} | concursos {a['primeiro']} a {a['ultimo']} ({a['sorteios']} sorteios)")
    print("\nMais sorteados:", ", ".join(f"{d:02d}({c})" for d, c in a["frequencia"][:6]))
    print("Menos sorteados:", ", ".join(f"{d:02d}({c})" for d, c in a["frequencia"][-6:]))
    print(f"Frequência esperada por número (aleatório): {a['esperado_por_numero']:.1f}")
    print("Maior atraso (concursos sem sair):",
          ", ".join(f"{d:02d}({t})" for d, t in a["atraso"][:6]))
    print(f"Soma das dezenas: média {a['soma_media']:.1f}, desvio {a['soma_dp']:.1f}, "
          f"mín {a['soma_min']}, máx {a['soma_max']}")
    print("Pares por sorteio:", dict(sorted(a["pares_dist"].items())))
    print("\nProbabilidade de cada faixa (aposta simples = dezenas sorteadas):")
    for l in tabela_probabilidades(slug):
        marca = "PREMIA" if l["premia"] else ""
        print(f"  {l['acertos']} acertos: 1 em {l['uma_em']:,.0f}  {marca}")
    print(f"  Chance de ganhar algum prêmio com 1 jogo: 1 em {1/prob_premio_total(slug):,.0f}")
    print("\nObservação: os sorteios são independentes. Frequência e atraso descrevem o passado;"
          " não mudam a chance do próximo sorteio.")



def simular(slug, aposta):
    cfg = LOTERIAS[slug]
    k = aposta
    preco = PRECOS.get(slug, {}).get(k)
    print(f"\n### Simulação: {cfg['nome']}, aposta de {k} dezenas")
    if preco is None:
        print(f"  Preço não cadastrado para {k} dezenas. Confira na tabela da Caixa.")
    else:
        print(f"  Preço do jogo: R$ {preco:,.2f}")
    p_premio = prob_premio_total(slug, k)
    print(f"  Chance de ganhar algum prêmio: 1 em {1/p_premio:,.0f}")
    if preco is not None:
        print(f"  Custo médio por prêmio (preço / chance): R$ {preco/p_premio:,.2f}")
    print("  Chance por faixa:")
    for l in tabela_probabilidades(slug, k):
        marca = "  (premia)" if l["premia"] else ""
        print(f"    {l['acertos']} acertos: 1 em {l['uma_em']:,.0f}{marca}")
    print("\n  Observação: os prêmios pagos são uma parte da arrecadação. Em média, o valor")
    print("  recebido em prêmios é menor que o valor apostado. Cada jogo tem a mesma chance")
    print("  de sair, independentemente de números anteriores.")

# ---------------------------------------------------------------- saídas

def exportar_excel(con):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    os.makedirs(SAIDA, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for slug in ANALISAVEIS:
        sorteios = carregar(con, slug)
        if not sorteios:
            continue
        ws = wb.create_sheet(LOTERIAS[slug]["nome"][:31])
        n = LOTERIAS[slug]["n"]
        ws.append(["Concurso", "Data"] + [f"Dez{i+1}" for i in range(n)] + ["Soma", "Pares"])
        for c in ws[1]:
            c.font = Font(bold=True)
        for conc, data, dz in sorteios:
            ws.append([conc, data] + dz + [sum(dz), sum(1 for d in dz if d % 2 == 0)])
        ws.freeze_panes = "A2"
    caminho = os.path.join(SAIDA, "historico_loterias.xlsx")
    wb.save(caminho)
    print(f"Excel gerado: {caminho}")



def barras_svg(itens, media=None, largura=900, altura=300):
    """Gráfico de barras: mais sorteada em azul escuro, menos em cinza, média em linha tracejada."""
    if not itens:
        return ""
    mt, mb = 24, 40
    area = altura - mt - mb
    maximo = max(v for _, v in itens) or 1
    vmax = max(v for _, v in itens)
    vmin = min(v for _, v in itens)
    gap = largura / len(itens)
    partes = []
    if media is not None:
        y = altura - mb - (media / maximo) * area
        partes.append(f'<line x1="0" x2="{largura}" y1="{y:.1f}" y2="{y:.1f}" stroke="#f59e0b" '
                      f'stroke-dasharray="5 4" stroke-width="1.5"><title>Média esperada: {media:.1f}</title></line>')
    for i, (rot, v) in enumerate(itens):
        h = (v / maximo) * area
        x = i * gap + gap * 0.15
        w = gap * 0.7
        y = altura - mb - h
        cor = "#1e40af" if v == vmax else ("#9ca3af" if v == vmin else "#3b82f6")
        partes.append(
            f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{cor}">'
            f'<title>Dezena {rot}: saiu {v} vezes</title></rect>'
            f'<text x="{x + w / 2:.1f}" y="{y - 4:.1f}" font-size="10" text-anchor="middle">{v}</text>'
            f'<text x="{x + w / 2:.1f}" y="{altura - mb + 14}" font-size="10" text-anchor="middle" '
            f'transform="rotate(-90 {x + w / 2:.1f} {altura - mb + 14})">{rot}</text>')
    return f'<svg viewBox="0 0 {largura} {altura}" width="100%">' + "".join(partes) + "</svg>"


SIM_TEMPLATE = r"""
<div class="ctrls">
  <label>Loteria <select id="sim-loteria"></select></label>
  <label>Dezenas <select id="sim-k"></select></label>
  <button id="sim-auto" class="pri" type="button">Gerar jogo automático</button>
  <button id="sim-limpar" type="button">Limpar</button>
  <button id="sim-copiar" type="button" disabled>Copiar jogo</button>
</div>
<p class="legenda" id="sim-instrucao"></p>
<div class="grade" id="sim-grade"></div>
<p><strong>Selecionadas: <span id="sim-qtd">0</span></strong></p>
<div id="sim-resultado"></div>
<div id="sim-historico"></div>
<script>
(function () {
  var CONFIG = __CONFIG__;
  var DADOS = __DADOS__;
  var keys = Object.keys(CONFIG);
  var sel = document.getElementById("sim-loteria");
  var selK = document.getElementById("sim-k");
  var grade = document.getElementById("sim-grade");
  var qtd = document.getElementById("sim-qtd");
  var resultado = document.getElementById("sim-resultado");
  var historico = document.getElementById("sim-historico");
  var instrucao = document.getElementById("sim-instrucao");
  var copiarBtn = document.getElementById("sim-copiar");
  if (!keys.length) { grade.innerHTML = "<p>Nenhuma loteria carregada ainda.</p>"; return; }
  var escolhidas = new Set();
  var atual = keys[0];
  keys.forEach(function (k) {
    var o = document.createElement("option");
    o.value = k; o.textContent = CONFIG[k].nome; sel.appendChild(o);
  });
  function comb(a, b) { if (b < 0 || b > a) return 0; var r = 1; for (var i = 1; i <= b; i++) r = r * (a - b + i) / i; return r; }
  function prob(N, n, k, j) { return comb(n, j) * comb(N - n, k - j) / comb(N, k); }
  function fmt(x) { return Math.round(x).toLocaleString("pt-BR"); }
  function fmtReal(x) { return "R$ " + x.toLocaleString("pt-BR", {minimumFractionDigits: 2}); }
  function pct(x) { return (x * 100).toLocaleString("pt-BR", {maximumFractionDigits: 1}) + "%"; }
  function pad(n) { return String(n).padStart(2, "0"); }
  function preencherK() {
    var c = CONFIG[atual];
    selK.innerHTML = "";
    for (var k = c.min; k <= c.max; k++) {
      var o = document.createElement("option");
      o.value = k; o.textContent = k + " dezenas";
      if (k === c.n) o.selected = true;
      selK.appendChild(o);
    }
  }
  function montarGrade() {
    var c = CONFIG[atual];
    escolhidas = new Set();
    preencherK();
    instrucao.textContent = "Marque de " + c.min + " a " + c.max + " dezenas (de 1 a " + c.N + "). Em cada número: quantas vezes saiu até o último sorteio.";
    grade.innerHTML = "";
    var dados = DADOS[atual];
    for (var i = 1; i <= c.N; i++) {
      var b = document.createElement("button");
      b.type = "button"; b.className = "num"; b.dataset.n = i;
      var v = dados ? (dados.freq[i] || 0) : 0;
      b.innerHTML = "<b>" + pad(i) + "</b><small>" + v + "x</small>";
      b.title = "Dezena " + i + ": saiu " + v + " vezes";
      b.addEventListener("click", (function (n, bb) { return function () { alternar(n, bb); }; })(i, b));
      grade.appendChild(b);
    }
    atualizar();
  }
  function alternar(i, b) {
    var c = CONFIG[atual];
    if (escolhidas.has(i)) { escolhidas.delete(i); b.classList.remove("on"); }
    else { if (escolhidas.size >= c.max) return; escolhidas.add(i); b.classList.add("on"); }
    atualizar();
  }
  function marcar() {
    grade.querySelectorAll("button").forEach(function (b) {
      b.classList.toggle("on", escolhidas.has(parseInt(b.dataset.n, 10)));
    });
  }
  function gerarAutomatico() {
    var c = CONFIG[atual];
    var k = parseInt(selK.value, 10);
    var pool = [];
    for (var i = 1; i <= c.N; i++) pool.push(i);
    for (var j = pool.length - 1; j > 0; j--) {
      var r = Math.floor(Math.random() * (j + 1));
      var t = pool[j]; pool[j] = pool[r]; pool[r] = t;
    }
    escolhidas = new Set(pool.slice(0, k));
    marcar();
    atualizar();
  }
  function jogoTexto() {
    return Array.from(escolhidas).sort(function (a, b) { return a - b; }).map(pad).join(" - ");
  }
  function atualizar() {
    var c = CONFIG[atual];
    var k = escolhidas.size;
    qtd.textContent = k;
    copiarBtn.disabled = (k === 0);
    renderHistorico();
    if (k === 0) { resultado.innerHTML = ""; return; }
    if (k < c.min) { resultado.innerHTML = "<p>Faltam " + (c.min - k) + " dezena(s) para o jogo mínimo.</p>"; return; }
    var preco = c.precos[k];
    var linhas = "";
    for (var j = 0; j <= k; j++) {
      var p = prob(c.N, c.n, k, j);
      if (!p) continue;
      var premia = c.faixas.indexOf(j) >= 0;
      linhas += "<tr><td>" + j + "</td><td>1 em " + fmt(1 / p) + "</td><td class=\"" + (premia ? "sim" : "nao") + "\">" + (premia ? "sim" : "não") + "</td></tr>";
    }
    var pPremio = 0;
    c.faixas.forEach(function (j) { if (j <= k) pPremio += prob(c.N, c.n, k, j); });
    resultado.innerHTML =
      "<p class=\"jogo\">Jogo com " + k + " dezenas: " + jogoTexto() + "</p>" +
      "<p>Preço: " + (preco === undefined ? "não cadastrado" : fmtReal(preco)) + "</p>" +
      "<p>Chance de algum prêmio: 1 em " + fmt(1 / pPremio) + "</p>" +
      (preco === undefined ? "<p class=\"aviso\">Preço não cadastrado para " + k + " dezenas.</p>" : "") +
      "<table><thead><tr><th>Acertos</th><th>Chance</th><th>Premia</th></tr></thead><tbody>" + linhas + "</tbody></table>";
  }
  function renderHistorico() {
    var d = DADOS[atual];
    if (!escolhidas.size || !d) { historico.innerHTML = ""; return; }
    var nums = Array.from(escolhidas).sort(function (a, b) { return a - b; });
    var linhas = "";
    nums.forEach(function (x) {
      var v = d.freq[x] || 0;
      var at = d.atraso[x];
      linhas += "<tr><td>" + pad(x) + "</td><td>" + fmt(v) + "</td><td>" + pct(v / d.total) + "</td><td>" + (at === undefined ? "-" : at) + "</td></tr>";
    });
    historico.innerHTML =
      "<h3>Histórico dos números escolhidos</h3>" +
      "<p class=\"legenda\">Base: " + fmt(d.total) + " sorteios, do concurso " + d.primeiro + " ao " + d.ultimo + ".</p>" +
      "<table><thead><tr><th>Dezena</th><th>Quantas vezes saiu</th><th>% dos sorteios</th><th>Concursos sem sair</th></tr></thead><tbody>" + linhas + "</tbody></table>";
  }
  copiarBtn.addEventListener("click", function () {
    var t = jogoTexto();
    if (!t) return;
    var ok = function () { copiarBtn.textContent = "Copiado!"; setTimeout(function () { copiarBtn.textContent = "Copiar jogo"; }, 1500); };
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(t).then(ok, function () { window.prompt("Copie o jogo:", t); });
    } else {
      window.prompt("Copie o jogo:", t);
    }
  });
  sel.addEventListener("change", function () { atual = sel.value; montarGrade(); });
  document.getElementById("sim-limpar").addEventListener("click", montarGrade);
  document.getElementById("sim-auto").addEventListener("click", gerarAutomatico);
  selK.addEventListener("change", function () { if (escolhidas.size) gerarAutomatico(); });
  montarGrade();
})();
</script>
"""

PAGE_TEMPLATE = r"""<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Análise das Loterias Caixa</title>
<style>
:root{--bg:#f6f7f9;--card:#ffffff;--txt:#111827;--sub:#6b7280;--line:#e5e7eb;--azul:#2563eb;--zebra:#f9fafb;--th:#f3f4f6;--verde:#047857}
@media (prefers-color-scheme: dark){:root{--bg:#0f1115;--card:#181b22;--txt:#e5e7eb;--sub:#9ca3af;--line:#2a2f3a;--azul:#60a5fa;--zebra:#1d2129;--th:#222631;--verde:#34d399}}
*{box-sizing:border-box}
body{margin:0;font-family:system-ui,-apple-system,"Segoe UI",sans-serif;background:var(--bg);color:var(--txt);line-height:1.45}
.wrap{max-width:1040px;margin:0 auto;padding:24px 20px 40px}
h1{margin:0 0 4px;font-size:1.6rem} h2{margin:0 0 10px;font-size:1.25rem} h3{font-size:1.02rem;margin:18px 0 8px}
.sub{color:var(--sub);margin:0 0 14px;font-size:.92rem}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:18px}
.chip{background:var(--card);border:1px solid var(--line);border-radius:999px;padding:4px 12px;font-size:.85rem}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:12px;margin-bottom:22px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px}
.card h3{margin:0 0 8px;font-size:1rem;color:var(--azul)}
.card .k{font-size:.82rem;color:var(--sub);margin-top:6px}.card .v{font-weight:600}
.tabs{display:flex;gap:4px;border-bottom:1px solid var(--line);margin-bottom:18px}
.tab{background:none;border:0;padding:10px 14px;cursor:pointer;color:var(--sub);font:inherit;border-bottom:2px solid transparent}
.tab.on{color:var(--azul);border-bottom-color:var(--azul);font-weight:600}
.pane{display:none}.pane.on{display:block}
.box{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:18px;margin-bottom:18px}
select,button{font:inherit;padding:7px 10px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--txt);cursor:pointer}
button:disabled{opacity:.5;cursor:default}
button.pri{background:var(--azul);color:#fff;border-color:var(--azul)}
label{font-size:.92rem}
.ctrls{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:10px}
.grade{display:grid;grid-template-columns:repeat(10,1fr);gap:6px;max-width:560px;margin:10px 0}
.num{padding:6px 0;border:1px solid var(--line);border-radius:8px;background:transparent;color:var(--txt);text-align:center;line-height:1.2}
.num small{display:block;font-size:11px;color:var(--sub)}
.num.on{background:var(--azul);border-color:var(--azul);color:#fff}.num.on small{color:#e0e7ff}
table{width:100%;border-collapse:collapse;font-size:.92rem;margin:8px 0}
th,td{padding:7px 10px;border-bottom:1px solid var(--line);text-align:left}
th{background:var(--th)}
tbody tr:nth-child(even){background:var(--zebra)}
.sim{color:var(--verde);font-weight:600}.nao{color:var(--sub)}
.aviso{color:var(--sub);font-size:.85rem}
.legenda{font-size:.85rem;color:var(--sub);margin:4px 0}
.jogo{font-size:1.05rem;font-weight:600;margin:8px 0}
svg text{fill:var(--txt)}
footer{color:var(--sub);font-size:.85rem;text-align:center;border-top:1px solid var(--line);padding-top:14px;margin-top:10px}
</style></head>
<body><div class="wrap">
<header>
  <h1>Análise das Loterias Caixa</h1>
  <p class="sub">Atualizado em __GERADO__</p>
  <div class="chips">__CHIPS__</div>
</header>
<div class="cards">__CARDS__</div>
<nav class="tabs">
  <button class="tab on" data-tab="sim" type="button">Simulador</button>
  <button class="tab" data-tab="ana" type="button">Análise</button>
</nav>
<div id="sim" class="pane on">__SIM__</div>
<div id="ana" class="pane">__ANALISE__</div>
<footer>Os sorteios são independentes: frequência e atraso descrevem o passado e não mudam a chance do próximo sorteio.</footer>
</div>
<script>
(function () {
  var tabs = document.querySelectorAll(".tab");
  tabs.forEach(function (t) {
    t.addEventListener("click", function () {
      tabs.forEach(function (x) { x.classList.toggle("on", x === t); });
      document.querySelectorAll(".pane").forEach(function (p) { p.classList.toggle("on", p.id === t.dataset.tab); });
    });
  });
})();
</script>
</body></html>
"""


def dados_para_simulador(con):
    """Frequência e atraso de cada dezena, por loteria, para o simulador da página."""
    out = {}
    for slug in ANALISAVEIS:
        sorteios = carregar(con, slug)
        if not sorteios:
            continue
        N = LOTERIAS[slug]["N"]
        freq = Counter()
        ultimo_visto = {}
        for conc, _, dz in sorteios:
            freq.update(dz)
            for d in dz:
                ultimo_visto[d] = conc
        ultimo = sorteios[-1][0]
        out[slug] = {
            "total": len(sorteios),
            "primeiro": sorteios[0][0],
            "ultimo": ultimo,
            "freq": {str(d): freq.get(d, 0) for d in range(1, N + 1)},
            "atraso": {str(d): ultimo - ultimo_visto.get(d, 0) for d in range(1, N + 1)},
        }
    return json.dumps(out, ensure_ascii=False)


def _num(x):
    return f"{x:,}".replace(",", ".")


def gerar_html(con):
    os.makedirs(SAIDA, exist_ok=True)
    dados_js = dados_para_simulador(con)
    dados = json.loads(dados_js)

    # configuração do simulador: só loterias com preços cadastrados
    config = {}
    for slug in dados:
        if slug in PRECOS:
            precos = PRECOS[slug]
            config[slug] = {
                "nome": LOTERIAS[slug]["nome"],
                "N": LOTERIAS[slug]["N"],
                "n": LOTERIAS[slug]["n"],
                "min": min(precos),
                "max": max(precos),
                "precos": {str(k): v for k, v in precos.items()},
                "faixas": LOTERIAS[slug]["faixas"],
            }

    chips, cards, analise = [], [], []
    for slug in ANALISAVEIS:
        sorteios = carregar(con, slug)
        a = analisar(con, slug)
        if not a:
            continue
        cfg = LOTERIAS[slug]
        data_ult = sorteios[-1][1] or ""
        chips.append(f'<span class="chip">{cfg["nome"]}: concurso {a["ultimo"]}'
                     f'{" (" + data_ult + ")" if data_ult else ""}</span>')

        mais_d, mais_c = a["frequencia"][0]
        menos_d, atraso_t = a["atraso"][0]
        cards.append(
            f'<div class="card"><h3>{cfg["nome"]}</h3>'
            f'<div class="k">Sorteios</div><div class="v">{_num(a["sorteios"])} (concursos {a["primeiro"]} a {a["ultimo"]})</div>'
            f'<div class="k">Mais sorteada</div><div class="v">{mais_d:02d}, saiu {_num(mais_c)} vezes</div>'
            f'<div class="k">Há mais tempo sem sair</div><div class="v">{menos_d:02d}, há {atraso_t} concursos</div>'
            f'</div>')

        freq_svg = barras_svg([(f"{d:02d}", c) for d, c in sorted(a["frequencia"])],
                              media=a["esperado_por_numero"])
        linhas = "".join(
            f'<tr><td>{l["acertos"]}</td><td>1 em {_num(round(l["uma_em"]))}</td>'
            f'<td class="{"sim" if l["premia"] else "nao"}">{"sim" if l["premia"] else "não"}</td></tr>'
            for l in tabela_probabilidades(slug))
        analise.append(f"""
        <section class="box">
          <h2>{cfg["nome"]}</h2>
          <p class="legenda">Concursos {a["primeiro"]} a {a["ultimo"]} ({_num(a["sorteios"])} sorteios).
             Soma média {a["soma_media"]:.1f} (desvio {a["soma_dp"]:.1f}).</p>
          <p class="legenda">Linha tracejada: média esperada ({a["esperado_por_numero"]:.1f}).
             Azul escuro: mais sorteada. Cinza: menos sorteada.</p>
          {freq_svg}
          <h3>Probabilidade por faixa (aposta simples)</h3>
          <table><thead><tr><th>Acertos</th><th>Chance</th><th>Premia</th></tr></thead>
          <tbody>{linhas}</tbody></table>
        </section>""")

    config_js = json.dumps(config, ensure_ascii=False)
    sim_html = SIM_TEMPLATE.replace("__CONFIG__", config_js).replace("__DADOS__", dados_js)

    html = (PAGE_TEMPLATE
            .replace("__GERADO__", datetime.now().strftime("%d/%m/%Y %H:%M"))
            .replace("__CHIPS__", "".join(chips))
            .replace("__CARDS__", "".join(cards))
            .replace("__SIM__", sim_html)
            .replace("__ANALISE__", "".join(analise)))

    caminho = os.path.join(SAIDA, "analise_loterias.html")
    with open(caminho, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Página gerada: {caminho} (abra com duplo clique)")


# ---------------------------------------------------------------- CLI

def main():
    p = argparse.ArgumentParser(description="Monitor de Loterias Caixa")
    p.add_argument("comando", choices=["atualizar", "conferir", "analise", "excel",
                                       "html", "probabilidades", "simular"])
    p.add_argument("--loteria", default="todas",
                   help="slug (megasena, lotofacil...) ou 'todas'")
    p.add_argument("--retro", action="store_true", help="baixa todo o histórico desde o concurso 1")
    p.add_argument("--aposta", type=int, default=None, help="dezenas apostadas (probabilidades)")
    a = p.parse_args()

    slugs = list(LOTERIAS) if a.loteria == "todas" else [a.loteria]
    for s in slugs:
        if s not in LOTERIAS:
            sys.exit(f"Loteria desconhecida: {s}")

    con = conectar()
    if a.comando == "atualizar":
        atualizar(con, slugs, retro=a.retro)
    elif a.comando == "conferir":
        conferir_fonte_secundaria(con, [s for s in slugs if s in ANALISAVEIS])
    elif a.comando == "analise":
        for s in slugs:
            if s in ANALISAVEIS:
                imprimir_analise(con, s)
    elif a.comando == "excel":
        exportar_excel(con)
    elif a.comando == "html":
        gerar_html(con)
    elif a.comando == "simular":
        for s in slugs:
            if s in ANALISAVEIS:
                simular(s, a.aposta or LOTERIAS[s]["n"])
    elif a.comando == "probabilidades":
        for s in slugs:
            if s not in ANALISAVEIS:
                continue
            k = a.aposta or LOTERIAS[s]["n"]
            print(f"\n{LOTERIAS[s]['nome']}, aposta de {k} dezenas:")
            for l in tabela_probabilidades(s, k):
                print(f"  {l['acertos']} acertos: 1 em {l['uma_em']:,.0f}"
                      f"{'  (premia)' if l['premia'] else ''}")
    con.close()


if __name__ == "__main__":
    main()
