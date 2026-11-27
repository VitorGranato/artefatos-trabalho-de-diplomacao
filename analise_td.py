"""
analise_td.py — Análise do TD: concordância entre o Claude (LLM as a Judge)
e professores na avaliação de soluções em C para busca em BST.

Escrito em 24/11/2026 (substitui a versão antiga, que lia dados inventados).

O que faz, com um único comando:
  1. Lê e valida as planilhas dos professores (Notas_P1/P2/P3.xlsx, 2 ou 3),
     as notas do Claude (notas_claude.csv, notas_claude_mediana.csv), os JSONs
     brutos (justificativas e tokens de raciocínio) e a verificação objetiva.
  2. Nota geral (desfecho principal):
       - H1 (ordenação): tau-b de Kendall entre o LLM e a média dos
         professores; teste unilateral (associação positiva) por permutação
         exata; IC95% por bootstrap.
       - H2 (nível das notas): d = LLM - média dos professores; mediana e
         média de d com IC95% por bootstrap; Wilcoxon pareado BILATERAL
         (distribuição exata por troca de sinais); Bland-Altman (com a média
         e com cada professor).
       - Linha de base humana: tau-b entre pares de professores; ICC entre
         os professores; ICC com o LLM.
       - Sensibilidade (descritiva): tau-b sem R06 e R08.
       - Exploratório: Delta = tau(LLM) - tau(professor), ambos contra a
         média dos outros professores; IC95% por bootstrap.
       - Consistência do Claude: ICC entre as 5 execuções.
  3. Critérios CT/CO/EX (só descritivo, sem p-valor): tabelas, concordância
     entre avaliadores, CT x verificação objetiva, nota geral x critérios,
     pontos frágeis da rubrica (R05, R06, R08) e as justificativas lado a
     lado para leitura.

Uso (na pasta td-avaliacao-claude, com o ambiente ativado):
  python analise_td.py                      # análise real
  python analise_td.py --pasta-notas teste_ficticio   # teste com dados fictícios
  python analise_td.py --autoteste          # confere os cálculos estatísticos

Nada é sobrescrito: cada execução grava em resultados/AAAAMMDD-HHMMSS/.
Dependências: numpy, scipy, matplotlib, openpyxl (sem pandas).
"""

import argparse
import csv
import hashlib
import itertools
import json
import math
import platform
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import openpyxl
from scipy import stats

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker  # noqa: E402

# ---------------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------------
PASTA = Path(__file__).resolve().parent
PASTA_NOTAS_PADRAO = PASTA / "notas_professores"
ARQ_CLAUDE = PASTA / "notas_claude.csv"
ARQ_CLAUDE_MEDIANA = PASTA / "notas_claude_mediana.csv"
PASTA_SAIDAS_BRUTAS = PASTA / "saidas_brutas"
ARQ_VERIFICACAO = PASTA / "entrada_analise" / "verificacao_objetiva.csv"
PASTA_RESULTADOS = PASTA / "resultados"

RESPOSTAS = [f"R{i:02d}" for i in range(1, 10)]
CRITERIOS = ("CT", "CO", "EX")
NOMES_CRITERIOS = {"CT": "Correção técnica", "CO": "Completude", "EX": "Explicação"}
EXCLUIR_SENSIBILIDADE = ("R06", "R08")
SEMENTE_BOOTSTRAP = 20261124
B_PADRAO = 10000
ALFA = 0.05

# Estrutura da planilha Notas_Px.xlsx (aba "Notas")
ABA = "Notas"
LINHA_CABECALHO = 4
PRIMEIRA_LINHA = 5
CABECALHO_ESPERADO = [
    "Resposta", "CT — justificativa", "CT — nível (1–4)",
    "CO — justificativa", "CO — nível (1–4)",
    "EX — justificativa", "EX — nível (1–4)",
    "Nota geral — justificativa", "Nota geral (0–10)", "Observações (opcional)",
]
# coluna (1 = A) de cada campo
COL = {"resposta": 1, "CT_j": 2, "CT": 3, "CO_j": 4, "CO": 5, "EX_j": 6,
       "EX": 7, "nota_j": 8, "nota": 9, "obs": 10}


class ErroDados(Exception):
    """Problema nos dados de entrada que impede a análise."""


# ---------------------------------------------------------------------------
# Estatística (implementada aqui para não depender de pacotes extras;
# conferida por --autoteste)
# ---------------------------------------------------------------------------
_PARES_CACHE = {}


def _pares(n):
    if n not in _PARES_CACHE:
        _PARES_CACHE[n] = np.triu_indices(n, k=1)
    return _PARES_CACHE[n]


def tau_b(x, y):
    """Tau-b de Kendall (trata empates). Devolve nan se indefinido."""
    x = np.asarray(x, float)
    y = np.asarray(y, float)
    i, j = _pares(len(x))
    dx = np.sign(x[i] - x[j])
    dy = np.sign(y[i] - y[j])
    n0 = len(i)
    n1 = np.sum(dx == 0)
    n2 = np.sum(dy == 0)
    den = math.sqrt((n0 - n1) * (n0 - n2))
    if den == 0:
        return float("nan")
    return float(np.sum(dx * dy) / den)


def tau_b_permutacao(x, y, alternativa="maior", n_mc=200000, rng=None):
    """p-valor do tau-b por permutação (exata para n <= 10).

    Permuta y em relação a x. Com empates, o denominador do tau-b não muda
    entre permutações, então basta comparar o numerador.
    alternativa: 'maior' (H1: associação positiva) ou 'bilateral'.
    """
    x = np.asarray(x, float)
    y = np.asarray(y, float)
    n = len(x)
    i, j = _pares(n)
    dx = np.sign(x[i] - x[j])
    num_obs = np.sum(dx * np.sign(y[i] - y[j]))
    if n <= 10:
        perms = np.array(list(itertools.permutations(range(n))), dtype=np.int8)
        exata = True
    else:
        rng = rng or np.random.default_rng(SEMENTE_BOOTSTRAP)
        perms = np.array([rng.permutation(n) for _ in range(n_mc)])
        exata = False
    yp = y[perms]
    nums = (dx * np.sign(yp[:, i] - yp[:, j])).sum(axis=1)
    eps = 1e-9
    if alternativa == "maior":
        p = np.mean(nums >= num_obs - eps)
    else:
        p = np.mean(np.abs(nums) >= abs(num_obs) - eps)
    return float(p), exata


def wilcoxon_exato(d):
    """Wilcoxon pareado bilateral, distribuição exata por troca de sinais.

    Zeros descartados (método de Wilcoxon); empates em |d| com postos médios.
    Devolve (W+, p, número de diferenças não nulas).
    """
    d = np.asarray(d, float)
    d = d[d != 0]
    m = len(d)
    if m == 0:
        return float("nan"), 1.0, 0
    postos = stats.rankdata(np.abs(d))
    w_mais = float(np.sum(postos[d > 0]))
    esperado = postos.sum() / 2
    sinais = np.array(list(itertools.product([0, 1], repeat=m)))
    dist = sinais @ postos
    p = float(np.mean(np.abs(dist - esperado) >= abs(w_mais - esperado) - 1e-9))
    return w_mais, min(p, 1.0), m


def _quadrados_medios(M):
    """Quadrados médios da ANOVA de dois fatores sem repetição (n alvos x k avaliadores)."""
    M = np.asarray(M, float)
    n, k = M.shape
    media = M.mean()
    ss_lin = k * np.sum((M.mean(axis=1) - media) ** 2)
    ss_col = n * np.sum((M.mean(axis=0) - media) ** 2)
    ss_tot = np.sum((M - media) ** 2)
    ss_err = ss_tot - ss_lin - ss_col
    msr = ss_lin / (n - 1)
    msc = ss_col / (k - 1)
    mse = ss_err / ((n - 1) * (k - 1))
    return msr, msc, max(mse, 0.0), n, k


def icc(M, alfa=ALFA):
    """ICC de McGraw e Wong (1996), avaliador único (Shrout e Fleiss: ICC(2,1) e ICC(3,1)).

    Devolve dict com:
      'A1' = concordância absoluta, efeitos aleatórios de dois fatores (ICC(2,1));
      'C1' = consistência, dois fatores (ICC(3,1));
    cada um com (valor, li, ls) e IC95% pela distribuição F.
    """
    msr, msc, mse, n, k = _quadrados_medios(M)
    res = {}
    if mse < 1e-12:
        val = 1.0 if msr > 0 else float("nan")
        if msc > 0:  # avaliadores diferem só por um deslocamento constante
            a1 = (msr - mse) / (msr + (k - 1) * mse + k * (msc - mse) / n)
        else:
            a1 = val
        res["C1"] = (val, float("nan"), float("nan"))
        res["A1"] = (a1, float("nan"), float("nan"))
        return res

    # Consistência
    c1 = (msr - mse) / (msr + (k - 1) * mse)
    f = msr / mse
    df1, df2 = n - 1, (n - 1) * (k - 1)
    fl = f / stats.f.ppf(1 - alfa / 2, df1, df2)
    fu = f * stats.f.ppf(1 - alfa / 2, df2, df1)
    res["C1"] = (c1, (fl - 1) / (fl + k - 1), (fu - 1) / (fu + k - 1))

    # Concordância absoluta (IC de Satterthwaite, McGraw e Wong 1996)
    a1 = (msr - mse) / (msr + (k - 1) * mse + k * (msc - mse) / n)
    a = k * a1 / (n * (1 - a1))
    b = 1 + k * a1 * (n - 1) / (n * (1 - a1))
    v = (a * msc + b * mse) ** 2 / ((a * msc) ** 2 / (k - 1) + (b * mse) ** 2 / ((n - 1) * (k - 1)))
    fl_ = stats.f.ppf(1 - alfa / 2, n - 1, v)
    fu_ = stats.f.ppf(1 - alfa / 2, v, n - 1)
    li = n * (msr - fl_ * mse) / (fl_ * (k * msc + (k * n - k - n) * mse) + n * msr)
    ls = n * (fu_ * msr - mse) / (k * msc + (k * n - k - n) * mse + n * fu_ * msr)
    res["A1"] = (a1, li, ls)
    return res


def ic_bootstrap(valores, alfa=ALFA):
    v = np.asarray(valores, float)
    v = v[~np.isnan(v)]
    if len(v) == 0:
        return float("nan"), float("nan"), 0
    return (float(np.percentile(v, 100 * alfa / 2)),
            float(np.percentile(v, 100 * (1 - alfa / 2))), len(v))


def indices_bootstrap(n, B, rng):
    return rng.integers(0, n, size=(B, n))


# ---------------------------------------------------------------------------
# Leitura e validação das entradas
# ---------------------------------------------------------------------------
def sha256_arquivo(caminho):
    return hashlib.sha256(Path(caminho).read_bytes()).hexdigest()


def _texto(v):
    return "" if v is None else str(v).strip()


def _inteiro(valor, minimo, maximo, onde, erros, avisos):
    if valor is None or (isinstance(valor, str) and valor.strip() == ""):
        erros.append(f"{onde}: vazio")
        return None
    if isinstance(valor, bool):
        erros.append(f"{onde}: valor inválido ({valor!r})")
        return None
    if isinstance(valor, str):
        try:
            valor = float(valor.replace(",", "."))
            avisos.append(f"{onde}: número digitado como texto ({valor}); convertido")
        except ValueError:
            erros.append(f"{onde}: não é número ({valor!r})")
            return None
    if isinstance(valor, float):
        if not valor.is_integer():
            erros.append(f"{onde}: não é inteiro ({valor})")
            return None
        valor = int(valor)
    if not (minimo <= valor <= maximo):
        erros.append(f"{onde}: fora da escala {minimo}–{maximo} ({valor})")
        return None
    return int(valor)


def ler_planilha(caminho):
    """Lê uma planilha Notas_Px.xlsx. Devolve (id 'Pk', dados, avisos, ficticia)."""
    erros, avisos = [], []
    wb = openpyxl.load_workbook(caminho, data_only=True)
    if ABA not in wb.sheetnames:
        raise ErroDados(f"{caminho.name}: aba '{ABA}' não encontrada (abas: {wb.sheetnames})")
    ws = wb[ABA]
    titulo = _texto(ws.cell(1, 1).value)
    ficticia = "FICTÍCIO" in titulo.upper() or "FICTICIO" in titulo.upper()

    # Identificação do avaliador pelo título (e conferência com o nome do arquivo)
    pid = None
    for k in ("P1", "P2", "P3"):
        if f"avaliador {k}" in titulo:
            pid = k
    if pid is None:
        raise ErroDados(f"{caminho.name}: título da célula A1 não identifica o avaliador ({titulo!r})")
    outros_no_nome = [k for k in ("P1", "P2", "P3") if k != pid and k in caminho.stem.upper()]
    if outros_no_nome:
        raise ErroDados(f"{caminho.name}: o título (A1) diz {pid}, mas o nome do arquivo diz {outros_no_nome[0]}")
    if pid not in caminho.stem.upper():
        avisos.append(f"{caminho.name}: o título diz {pid}, mas o nome do arquivo não contém {pid}")

    cab = [_texto(ws.cell(LINHA_CABECALHO, c).value) for c in range(1, 11)]
    if cab != CABECALHO_ESPERADO:
        raise ErroDados(f"{caminho.name}: cabeçalho da linha {LINHA_CABECALHO} diferente do modelo: {cab}")

    dados = {}
    for idx, r in enumerate(RESPOSTAS):
        lin = PRIMEIRA_LINHA + idx
        cod = _texto(ws.cell(lin, COL["resposta"]).value)
        if cod != r:
            raise ErroDados(f"{caminho.name}: linha {lin} deveria ser {r}, encontrado {cod!r}")
        reg = {"obs": _texto(ws.cell(lin, COL["obs"]).value)}
        for c in CRITERIOS:
            reg[c] = _inteiro(ws.cell(lin, COL[c]).value, 1, 4, f"{pid} {r} {c}", erros, avisos)
            reg[c + "_j"] = _texto(ws.cell(lin, COL[c + "_j"]).value)
            if not reg[c + "_j"]:
                avisos.append(f"{pid} {r}: justificativa de {c} vazia")
        reg["nota"] = _inteiro(ws.cell(lin, COL["nota"]).value, 0, 10, f"{pid} {r} nota geral", erros, avisos)
        reg["nota_j"] = _texto(ws.cell(lin, COL["nota_j"]).value)
        if not reg["nota_j"]:
            avisos.append(f"{pid} {r}: justificativa da nota geral vazia")
        dados[r] = reg

    # Algo escrito abaixo da R09 (linhas extras) merece aviso
    for lin in range(PRIMEIRA_LINHA + 9, ws.max_row + 1):
        if any(ws.cell(lin, c).value not in (None, "") for c in range(1, 11)):
            avisos.append(f"{caminho.name}: há conteúdo na linha {lin}, abaixo da R09 (ignorado)")
            break

    if erros:
        if sum("vazio" in e for e in erros) == 4 * len(RESPOSTAS):
            raise ErroDados(f"{caminho.name}: planilha sem nenhum nível ou nota preenchido (em branco?)")
        raise ErroDados(f"{caminho.name}: " + "; ".join(erros))
    return pid, dados, avisos, ficticia


def ler_professores(pasta):
    if not pasta.is_dir():
        raise ErroDados(f"pasta de notas não encontrada: {pasta}")
    arquivos = sorted(p for p in pasta.glob("*.xlsx") if not p.name.startswith("~$"))
    if not arquivos:
        raise ErroDados(f"nenhuma planilha .xlsx em {pasta}")
    profs, avisos, arqs, ficticia = {}, [], {}, False
    for arq in arquivos:
        pid, dados, av, fic = ler_planilha(arq)
        if pid in profs:
            raise ErroDados(f"duas planilhas do mesmo avaliador {pid}: {arqs[pid].name} e {arq.name}")
        profs[pid] = dados
        arqs[pid] = arq
        avisos += av
        ficticia = ficticia or fic
    if len(profs) < 2:
        raise ErroDados(f"são necessários pelo menos 2 professores; encontrado(s): {sorted(profs)}")
    return dict(sorted(profs.items())), avisos, arqs, ficticia


def ler_csv(caminho):
    with open(caminho, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def ler_claude():
    """Lê as 45 notas e as medianas; confere uma contra a outra."""
    linhas = ler_csv(ARQ_CLAUDE)
    execs = {r: {} for r in RESPOSTAS}
    for l in linhas:
        r, e = l["resposta"].strip(), int(l["execucao"])
        execs[r][e] = {c: int(l[c]) for c in CRITERIOS}
        execs[r][e]["nota"] = int(l["nota_geral"])
    for r in RESPOSTAS:
        if sorted(execs[r]) != [1, 2, 3, 4, 5]:
            raise ErroDados(f"notas_claude.csv: {r} não tem as execuções 1–5 ({sorted(execs[r])})")

    mediana = {}
    for l in ler_csv(ARQ_CLAUDE_MEDIANA):
        r = l["resposta"].strip()
        mediana[r] = {c: int(l[c]) for c in CRITERIOS}
        mediana[r]["nota"] = int(l["nota_geral"])
    for r in RESPOSTAS:
        for campo in list(CRITERIOS) + ["nota"]:
            calc = np.median([execs[r][e][campo] for e in range(1, 6)])
            if r not in mediana or calc != mediana[r][campo]:
                raise ErroDados(f"mediana do Claude não confere em {r} {campo}: "
                                f"CSV {mediana.get(r, {}).get(campo)} x recalculada {calc}")
    return execs, mediana


def ler_jsons_claude(execs):
    """Justificativas e tokens de raciocínio dos 45 JSONs (pasta saidas_brutas, sem o piloto)."""
    avisos = []
    jus, tokens = {}, {}
    if not PASTA_SAIDAS_BRUTAS.is_dir():
        return None, None, ["pasta saidas_brutas não encontrada: justificativas do Claude não incluídas"]
    for r in RESPOSTAS:
        for e in range(1, 6):
            arq = PASTA_SAIDAS_BRUTAS / f"{r}_exec{e}.json"
            if not arq.exists():
                avisos.append(f"{arq.name} não encontrado")
                continue
            d = json.loads(arq.read_text(encoding="utf-8-sig"))
            notas_json = {c: d["avaliacao"][c]["nivel"] for c in CRITERIOS}
            notas_json["nota"] = d["avaliacao"]["nota_geral"]["nota"]
            if notas_json != execs[r][e]:
                raise ErroDados(f"{arq.name}: notas do JSON {notas_json} diferentes do notas_claude.csv {execs[r][e]}")
            jus[(r, e)] = {c: d["avaliacao"][c]["justificativa"] for c in CRITERIOS}
            jus[(r, e)]["nota"] = d["avaliacao"]["nota_geral"]["justificativa"]
            try:
                tokens[(r, e)] = int(d["uso"]["output_tokens_details"]["thinking_tokens"])
            except (KeyError, TypeError):
                pass
    return jus, tokens, avisos


def ler_verificacao():
    if not ARQ_VERIFICACAO.exists():
        return None, [f"{ARQ_VERIFICACAO.name} não encontrado: cruzamento CT x verificação objetiva não incluído"]
    v = {}
    for l in ler_csv(ARQ_VERIFICACAO):
        v[l["resposta"].strip()] = {
            "situacao": l["situacao"].strip(),
            "aprovados": l["casos_aprovados"].strip(),
            "total": l["casos_total"].strip(),
            "obs": l.get("observacao", "").strip(),
        }
    faltando = [r for r in RESPOSTAS if r not in v]
    if faltando:
        raise ErroDados(f"verificação objetiva sem as respostas {faltando}")
    for r in RESPOSTAS:
        a, t = v[r]["aprovados"], v[r]["total"]
        v[r]["passa_tudo"] = (v[r]["situacao"] in ("compila", "compila_correcao_trivial")
                              and a != "" and a == t)
    return v, []


# ---------------------------------------------------------------------------
# Saída
# ---------------------------------------------------------------------------
def fmt(x, casas=3):
    if x is None:
        return "—"
    if isinstance(x, (int, np.integer)):
        return str(int(x))
    if isinstance(x, float) and math.isnan(x):
        return "—"
    s = f"{x:.{casas}f}"
    return s.replace(".", ",")


def fmt_ic(li, ls, casas=3):
    if li is None or (isinstance(li, float) and math.isnan(li)):
        return "—"
    return f"[{fmt(li, casas)}; {fmt(ls, casas)}]"


def tabela_md(cabecalho, linhas):
    out = ["| " + " | ".join(cabecalho) + " |",
           "|" + "|".join("---" for _ in cabecalho) + "|"]
    for l in linhas:
        out.append("| " + " | ".join(str(c) for c in l) + " |")
    return "\n".join(out)


def gravar_csv(caminho, cabecalho, linhas):
    with open(caminho, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(cabecalho)
        for l in linhas:
            w.writerow(["" if (isinstance(c, float) and math.isnan(c)) else c for c in l])


def bland_altman(a, b, rotulo_a, rotulo_b, caminho, codigos):
    a = np.asarray(a, float)
    b = np.asarray(b, float)
    media = (a + b) / 2
    dif = a - b
    md = dif.mean()
    dp = dif.std(ddof=1)
    li, ls = md - 1.96 * dp, md + 1.96 * dp
    fig, ax = plt.subplots(figsize=(6.2, 4.6))
    ax.axhline(0, color="#999999", lw=0.8)
    ax.axhline(md, color="#1f4e79", lw=1.4, label=f"média da diferença = {fmt(md, 2)}")
    ax.axhline(li, color="#1f4e79", lw=1, ls="--", label=f"limites de concordância = {fmt(li, 2)}; {fmt(ls, 2)}")
    ax.axhline(ls, color="#1f4e79", lw=1, ls="--")
    ax.scatter(media, dif, s=36, color="#1f4e79", zorder=3)
    # rótulos com pequeno deslocamento para pontos coincidentes
    vistos = {}
    for x, y, c in zip(media, dif, codigos):
        n = vistos.get((x, y), 0)
        vistos[(x, y)] = n + 1
        ax.annotate(c, (x, y), xytext=(5, 4 + 9 * n), textcoords="offset points", fontsize=7.5)
    ax.set_xlabel(f"Média de {rotulo_a} e {rotulo_b} (nota geral, 0–10)")
    ax.set_ylabel(f"{rotulo_a} − {rotulo_b}")
    ax.set_xlim(-0.5, 10.5)
    virgula = matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:g}".replace(".", ","))
    ax.xaxis.set_major_formatter(virgula)
    ax.yaxis.set_major_formatter(virgula)
    ax.legend(fontsize=7.5, loc="upper center", bbox_to_anchor=(0.5, -0.17), ncol=2, frameon=False)
    ax.grid(alpha=0.25)
    fig.tight_layout()
    fig.savefig(caminho, dpi=200)
    plt.close(fig)
    return md, dp, li, ls


# ---------------------------------------------------------------------------
# Análise
# ---------------------------------------------------------------------------
def analisar(pasta_notas, B):
    inicio = datetime.now().astimezone()
    rng = np.random.default_rng(SEMENTE_BOOTSTRAP)

    profs, avisos, arqs, ficticia = ler_professores(pasta_notas)
    execs, med_claude = ler_claude()
    jus_claude, tokens_claude, av_json = ler_jsons_claude(execs)
    verif, av_verif = ler_verificacao()
    avisos += av_json + av_verif

    pids = list(profs)                     # ex.: ['P1', 'P2', 'P3'] ou ['P1', 'P3']
    kp = len(pids)
    avaliadores = pids + ["LLM"]
    n = len(RESPOSTAS)

    # Matrizes de notas (linhas = respostas, na ordem R01..R09)
    nota = {p: np.array([profs[p][r]["nota"] for r in RESPOSTAS], float) for p in pids}
    nota["LLM"] = np.array([med_claude[r]["nota"] for r in RESPOSTAS], float)
    crit = {c: {p: np.array([profs[p][r][c] for r in RESPOSTAS], float) for p in pids} for c in CRITERIOS}
    for c in CRITERIOS:
        crit[c]["LLM"] = np.array([med_claude[r][c] for r in RESPOSTAS], float)
    P = np.column_stack([nota[p] for p in pids])      # n x kp
    # Arredondamento: médias em terços (ex.: 26/3) geram diferenças que deveriam
    # ser iguais, mas diferem na 16ª casa; sem isso, empates se perdem (postos do
    # Wilcoxon, sinais do tau-b).
    media_prof = np.round(P.mean(axis=1), 9)
    llm = nota["LLM"]
    d = np.round(llm - media_prof, 9)

    carimbo = inicio.strftime("%Y%m%d-%H%M%S")
    pasta_saida = PASTA_RESULTADOS / (carimbo + ("_FICTICIO" if ficticia else ""))
    pasta_saida.mkdir(parents=True, exist_ok=False)
    pasta_graf = pasta_saida / "graficos"
    pasta_graf.mkdir()

    R = []  # linhas do relatório
    def sec(titulo):
        R.append("")
        R.append(titulo)
        R.append("")

    R.append("# Resultados da análise — TD")
    if ficticia:
        R.append("")
        R.append("> **ATENÇÃO: DADOS FICTÍCIOS (TESTE). Nenhum número deste relatório é resultado do estudo.**")
    if kp < 3:
        R.append("")
        R.append(f"> **Atenção: só {kp} professores ({', '.join(pids)}).** A \"média dos professores\" é de {kp}, "
                 "a linha de base é um único par e o Δ exploratório usa o outro professor como referência.")
    R.append("")
    R.append(f"- Gerado em: {inicio.isoformat(timespec='seconds')}")
    R.append(f"- Professores: {', '.join(pids)} (n = {n} respostas)")
    R.append(f"- LLM: mediana das 5 execuções do Claude (`notas_claude_mediana.csv`, conferida contra `notas_claude.csv`)")
    R.append(f"- Bootstrap: B = {B}, semente {SEMENTE_BOOTSTRAP}, IC95% por percentis, reamostrando as respostas")
    R.append(f"- Ambiente: Python {platform.python_version()}, numpy {np.__version__}, "
             f"scipy {sys.modules['scipy'].__version__}, openpyxl {openpyxl.__version__}, {platform.platform()}")

    # ---------------- 1. Nota geral: tabela e descritivos -----------------
    sec("## 1. Nota geral (0–10)")
    cab = ["Resposta"] + pids + ["Média prof.", "LLM", "d = LLM − média"]
    linhas = []
    for i, r in enumerate(RESPOSTAS):
        linhas.append([r] + [int(nota[p][i]) for p in pids] + [round(media_prof[i], 3), int(llm[i]), round(d[i], 3)])
    gravar_csv(pasta_saida / "nota_geral.csv", cab, linhas)
    R.append(tabela_md(cab, [[l[0]] + [fmt(x, 2) if isinstance(x, float) else x for x in l[1:]] for l in linhas]))

    R.append("")
    R.append("Descritivos por avaliador:")
    R.append("")
    desc = []
    for a in avaliadores + ["Média prof."]:
        v = media_prof if a == "Média prof." else nota[a]
        desc.append([a, fmt(v.mean(), 2), fmt(float(np.median(v)), 2), fmt(v.std(ddof=1), 2),
                     fmt(float(v.min()), 2) if a == "Média prof." else int(v.min()),
                     fmt(float(v.max()), 2) if a == "Média prof." else int(v.max())])
    R.append(tabela_md(["Avaliador", "Média", "Mediana", "DP", "Mín.", "Máx."], desc))

    idx_boot = indices_bootstrap(n, B, rng)

    # ---------------- 2. H1 ----------------------------------------------
    sec("## 2. H1 — ordenação (τ-b de Kendall, LLM × média dos professores)")
    t_h1 = tau_b(llm, media_prof)
    p_h1, exata = tau_b_permutacao(media_prof, llm, "maior")
    boot = [tau_b(llm[ix], media_prof[ix]) for ix in idx_boot]
    li, ls, nval = ic_bootstrap(boot)
    t_scipy = stats.kendalltau(llm, media_prof, variant="b")
    R.append(f"- τ-b = **{fmt(t_h1)}**; IC95% bootstrap {fmt_ic(li, ls)} ({nval} de {B} reamostras válidas)")
    R.append(f"- p unilateral (associação positiva), permutação {'exata' if exata else 'Monte Carlo'}: **{fmt(p_h1, 4)}**")
    R.append(f"- Conferência: τ-b do SciPy = {fmt(float(t_scipy.statistic))} "
             f"(p bilateral assintótico do SciPy = {fmt(float(t_scipy.pvalue), 4)}, só para referência; com n = 9 e empates, usar o de permutação)")
    res_h1 = {"tau_b": t_h1, "ic_li": li, "ic_ls": ls, "p_unilateral_perm": p_h1}

    # ---------------- 3. H2 ----------------------------------------------
    sec("## 3. H2 — nível das notas (d = LLM − média dos professores)")
    w, p_w, m_nz = wilcoxon_exato(d)
    bmed = [float(np.median(d[ix])) for ix in idx_boot]
    bmean = [float(np.mean(d[ix])) for ix in idx_boot]
    li_med, ls_med, _ = ic_bootstrap(bmed)
    li_mea, ls_mea, _ = ic_bootstrap(bmean)
    R.append(f"- Mediana de d = **{fmt(float(np.median(d)), 2)}**; IC95% bootstrap {fmt_ic(li_med, ls_med, 2)}")
    R.append(f"- Média de d = {fmt(float(d.mean()), 2)}; IC95% bootstrap {fmt_ic(li_mea, ls_mea, 2)}")
    R.append(f"- LLM acima da média em {int(np.sum(d > 0))}, abaixo em {int(np.sum(d < 0))}, igual em {int(np.sum(d == 0))} respostas")
    R.append(f"- Wilcoxon pareado **bilateral**, distribuição exata (troca de sinais; zeros descartados; postos médios nos empates): "
             f"W+ = {fmt(w, 1)}, diferenças não nulas = {m_nz}, **p = {fmt(p_w, 4)}**")
    if m_nz < n:
        R.append(f"  - {n - m_nz} diferença(s) nula(s) descartada(s): o teste usa só {m_nz} pares.")

    sec("### 3.1 Bland–Altman")
    ba_linhas = []
    comparacoes = [("LLM", llm, "Média prof.", media_prof, "media_prof")] + [("LLM", llm, p, nota[p], p) for p in pids]
    for ra, va, rb, vb, arq in comparacoes:
        nome = f"bland_altman_LLM_x_{arq}.png"
        md, dp, l1, l2 = bland_altman(va, vb, ra, rb, pasta_graf / nome, RESPOSTAS)
        ba_linhas.append([f"{ra} − {rb}", fmt(md, 2), fmt(dp, 2), fmt(l1, 2), fmt(l2, 2), f"graficos/{nome}"])
    R.append(tabela_md(["Comparação", "Média da diferença", "DP", "Limite inferior", "Limite superior", "Gráfico"], ba_linhas))
    R.append("")
    R.append("Limites de concordância = média ± 1,96 DP. Com n = 9 os limites são imprecisos; leitura descritiva.")

    # ---------------- 4. Linha de base -----------------------------------
    sec("## 4. Linha de base humana e ICC")
    base = []
    for a, b in itertools.combinations(pids, 2):
        t = tau_b(nota[a], nota[b])
        bt = [tau_b(nota[a][ix], nota[b][ix]) for ix in idx_boot]
        l1, l2, nv = ic_bootstrap(bt)
        base.append([f"{a} × {b}", fmt(t), fmt_ic(l1, l2), fmt(float(np.mean(nota[a] - nota[b])), 2)])
    for p in pids:
        t = tau_b(llm, nota[p])
        bt = [tau_b(llm[ix], nota[p][ix]) for ix in idx_boot]
        l1, l2, nv = ic_bootstrap(bt)
        base.append([f"LLM × {p}", fmt(t), fmt_ic(l1, l2), fmt(float(np.mean(llm - nota[p])), 2)])
    R.append(tabela_md(["Par", "τ-b", "IC95% bootstrap", "Diferença média (1º − 2º)"], base))
    R.append("")

    icc_linhas = []
    conjuntos = [("Professores", P)]
    conjuntos.append(("Professores + LLM", np.column_stack([P, llm])))
    for nome_c, M in conjuntos:
        r_icc = icc(M)
        icc_linhas.append([nome_c, M.shape[1],
                           fmt(r_icc["A1"][0]), fmt_ic(r_icc["A1"][1], r_icc["A1"][2]),
                           fmt(r_icc["C1"][0]), fmt_ic(r_icc["C1"][1], r_icc["C1"][2])])
    R.append(tabela_md(["Conjunto", "Avaliadores", "ICC(A,1) concordância absoluta", "IC95%",
                        "ICC(C,1) consistência", "IC95%"], icc_linhas))
    R.append("")
    R.append("ICC(A,1) = ICC(2,1) de Shrout e Fleiss (dois fatores, efeitos aleatórios, concordância absoluta, avaliador único); "
             "ICC(C,1) = ICC(3,1) (consistência). IC pela distribuição F (McGraw e Wong, 1996). "
             "O ICC(A,1) é sensível a diferenças de nível (H2); o ICC(C,1), não.")

    # ---------------- 5. Sensibilidade -----------------------------------
    sec(f"## 5. Sensibilidade (descritiva): sem {' e '.join(EXCLUIR_SENSIBILIDADE)}")
    R.append("Definida em 16/11, depois de ver as notas do Claude e antes das dos professores (distribuição bimodal).")
    R.append("")
    mask = np.array([r not in EXCLUIR_SENSIBILIDADE for r in RESPOSTAS])
    sens = []
    t_s = tau_b(llm[mask], media_prof[mask])
    p_s, _ = tau_b_permutacao(media_prof[mask], llm[mask], "maior")
    sens.append(["LLM × média prof.", fmt(t_h1), fmt(t_s), fmt(p_s, 4)])
    for a, b in itertools.combinations(pids, 2):
        sens.append([f"{a} × {b}", fmt(tau_b(nota[a], nota[b])), fmt(tau_b(nota[a][mask], nota[b][mask])), "—"])
    for p in pids:
        sens.append([f"LLM × {p}", fmt(tau_b(llm, nota[p])), fmt(tau_b(llm[mask], nota[p][mask])), "—"])
    R.append(tabela_md(["Par", f"τ-b (n = {n})", f"τ-b (n = {int(mask.sum())})", "p unilateral (permutação exata)"], sens))

    # ---------------- 6. Delta exploratório ------------------------------
    sec("## 6. Exploratório: Δ = τ(LLM) − τ(professor)")
    R.append("Para cada professor k, a referência é a média dos outros professores "
             f"({'o outro professor' if kp == 2 else 'média dos outros dois'}). "
             "Δ ≈ 0: o LLM concorda com a referência tanto quanto o professor k; Δ < 0: concorda menos. Só descritivo.")
    R.append("")
    delta_linhas = []
    delta_obs = []
    deltas_boot = np.zeros((B, kp))
    for jk, pk in enumerate(pids):
        outros = [p for p in pids if p != pk]
        ref = np.column_stack([nota[p] for p in outros]).mean(axis=1)
        t_llm = tau_b(llm, ref)
        t_p = tau_b(nota[pk], ref)
        db = np.array([tau_b(llm[ix], ref[ix]) - tau_b(nota[pk][ix], ref[ix]) for ix in idx_boot])
        deltas_boot[:, jk] = db
        l1, l2, nv = ic_bootstrap(db)
        delta_obs.append(t_llm - t_p)
        delta_linhas.append([pk, "+".join(outros), fmt(t_llm), fmt(t_p), fmt(t_llm - t_p), fmt_ic(l1, l2)])
    with np.errstate(all="ignore"):
        dm = np.nanmean(deltas_boot, axis=1)
    l1, l2, _ = ic_bootstrap(dm)
    delta_linhas.append(["Média dos Δ", "", "", "", fmt(float(np.nanmean(delta_obs))), fmt_ic(l1, l2)])
    R.append(tabela_md(["Professor k", "Referência", "τ(LLM, ref.)", "τ(Pk, ref.)", "Δ", "IC95% bootstrap"], delta_linhas))

    # ---------------- 7. Consistência do Claude --------------------------
    sec("## 7. Consistência do Claude entre as 5 execuções")
    cons = []
    for campo, rot in [("nota", "Nota geral")] + [(c, c) for c in CRITERIOS]:
        M = np.array([[execs[r][e][campo] for e in range(1, 6)] for r in RESPOSTAS], float)
        r_icc = icc(M)
        difs = int(np.sum(M != np.array([[med_claude[r][campo]] for r in RESPOSTAS])))
        iguais = int(np.sum(np.all(M == M[:, :1], axis=1)))
        cons.append([rot, fmt(r_icc["A1"][0]), fmt_ic(r_icc["A1"][1], r_icc["A1"][2]),
                     f"{iguais}/{n}", f"{difs}/45", int(np.max(M.max(axis=1) - M.min(axis=1)))])
    R.append(tabela_md(["Item", "ICC(A,1)", "IC95%", "Respostas com 5 valores iguais",
                        "Avaliações ≠ mediana", "Maior amplitude"], cons))
    R.append("")
    R.append("Quando as 5 execuções são idênticas em todas as respostas, o erro é zero e o ICC é 1 por definição (IC indefinido). "
             "Consistência alta não implica validade.")
    if tokens_claude:
        R.append("")
        R.append("Tokens de raciocínio por resposta (mediana das 5 execuções; mín.–máx.):")
        R.append("")
        tk = []
        for r in RESPOSTAS:
            v = [tokens_claude[(r, e)] for e in range(1, 6) if (r, e) in tokens_claude]
            if v:
                tk.append([r, med_claude[r]["nota"], int(np.median(v)), f"{min(v)}–{max(v)}"])
        R.append(tabela_md(["Resposta", "Nota (mediana)", "Tokens de raciocínio (mediana)", "Mín.–máx."], tk))

    # ---------------- 8. Critérios (descritivo) --------------------------
    sec("## 8. Critérios CT, CO e EX (somente descritivo, sem p-valor)")
    for c in CRITERIOS:
        R.append(f"### {c} — {NOMES_CRITERIOS[c]}")
        R.append("")
        cab = ["Resposta"] + avaliadores
        lin = [[r] + [int(crit[c][a][i]) for a in avaliadores] for i, r in enumerate(RESPOSTAS)]
        gravar_csv(pasta_saida / f"criterio_{c}.csv", cab, lin)
        R.append(tabela_md(cab, lin))
        R.append("")
        distr = [[a] + [int(np.sum(crit[c][a] == nv)) for nv in (1, 2, 3, 4)] + [fmt(crit[c][a].mean(), 2)]
                 for a in avaliadores]
        R.append(tabela_md(["Avaliador", "Nível 1", "Nível 2", "Nível 3", "Nível 4", "Média"], distr))
        R.append("")

    R.append("### Concordância por critério entre pares de avaliadores")
    R.append("")
    conc = []
    for c in CRITERIOS:
        for a, b in itertools.combinations(avaliadores, 2):
            x, y = crit[c][a], crit[c][b]
            conc.append([c, f"{a} × {b}", "LLM–prof." if "LLM" in (a, b) else "prof.–prof.",
                         int(np.sum(x == y)), int(np.sum(np.abs(x - y) <= 1)), fmt(float(np.mean(x - y)), 2)])
    gravar_csv(pasta_saida / "concordancia_criterios.csv",
               ["criterio", "par", "tipo", "iguais_de_9", "ate_1_nivel_de_9", "diferenca_media"],
               [[l[0], l[1], l[2], l[3], l[4], l[5].replace(",", ".")] for l in conc])
    R.append(tabela_md(["Critério", "Par", "Tipo", "Níveis iguais (de 9)", "Diferença ≤ 1 nível (de 9)",
                        "Diferença média (1º − 2º)"], conc))
    R.append("")
    resumo = []
    for c in CRITERIOS:
        pp = [l[3] for l in conc if l[0] == c and l[2] == "prof.–prof."]
        lp = [l[3] for l in conc if l[0] == c and l[2] == "LLM–prof."]
        resumo.append([c, fmt(float(np.mean(pp)), 1) if pp else "—", fmt(float(np.mean(lp)), 1)])
    R.append(tabela_md(["Critério", "Níveis iguais, média dos pares prof.–prof.", "Níveis iguais, média dos pares LLM–prof."], resumo))

    # CT x verificação objetiva
    if verif:
        sec("### CT × verificação objetiva (compilação + 22 casos de teste, congelada em 16/11)")
        cab = ["Resposta", "Situação", "Casos"] + avaliadores + ["Sinal"]
        lin = []
        for i, r in enumerate(RESPOSTAS):
            v = verif[r]
            cts = [int(crit["CT"][a][i]) for a in avaliadores]
            sinais = []
            if v["passa_tudo"]:
                baixos = [a for a in avaliadores if crit["CT"][a][i] <= 2]
                if baixos:
                    sinais.append("CT ≤ 2 com 22/22: " + ", ".join(baixos))
            elif v["situacao"] in ("nao_compila", "sem_codigo"):
                altos = [a for a in avaliadores if crit["CT"][a][i] >= 3]
                if altos:
                    sinais.append("CT ≥ 3 sem busca funcional: " + ", ".join(altos))
            casos = f"{v['aprovados']}/{v['total']}" if v["aprovados"] else "—"
            lin.append([r, v["situacao"], casos] + cts + ["; ".join(sinais)])
        gravar_csv(pasta_saida / "ct_x_verificacao.csv", cab, lin)
        R.append(tabela_md(cab, lin))
        R.append("")
        R.append("CT 3 numa solução que passa 22/22 pode ser legítimo (ex.: nome `buscar`/`No`, erro de digitação trivial). "
                 "Os sinais apontam só o que merece leitura da justificativa.")

    # Nota geral x critérios
    sec("### A nota geral foi calculada a partir dos critérios?")
    R.append("A instrução 5 pede que não seja. Duas conversões lineares da soma dos níveis (3 a 12) para 0–10, "
             "só como referência: (a) (soma − 3) / 9 × 10; (b) média dos níveis × 2,5.")
    R.append("")
    ng = []
    for a in avaliadores:
        soma = sum(crit[c][a] for c in CRITERIOS)
        conv_a = (soma - 3) / 9 * 10
        conv_b = soma / 3 * 2.5
        rho = stats.spearmanr(soma, nota[a]).statistic if np.std(soma) > 0 and np.std(nota[a]) > 0 else float("nan")
        bate_a = int(np.sum(np.abs(nota[a] - conv_a) <= 0.5))
        bate_b = int(np.sum(np.abs(nota[a] - conv_b) <= 0.5))
        ng.append([a, fmt(float(rho)), f"{bate_a}/9", f"{bate_b}/9",
                   fmt(float(np.max(np.abs(nota[a] - conv_a))), 2)])
    R.append(tabela_md(["Avaliador", "ρ de Spearman (soma × nota)", "Nota = conversão (a) ± 0,5",
                        "Nota = conversão (b) ± 0,5", "Maior |nota − (a)|"], ng))
    R.append("")
    R.append("ρ alto é esperado (critérios e nota medem a mesma qualidade). Sinal de cálculo seria a nota bater com uma conversão em quase todas as respostas.")

    # Pontos frágeis
    sec("### Pontos frágeis da rubrica (registrados antes das notas dos professores)")
    casos = [("R08", "sem código: CT e CO (dupla penalização?)", ["CT", "CO", "EX", "nota"]),
             ("R06", "EX quando o texto descreve um código errado; CO com parte esboçada", ["CT", "CO", "EX", "nota"]),
             ("R05", "acúmulo de defeitos menores na nota geral", ["CT", "CO", "EX", "nota"])]
    for r, desc_c, campos in casos:
        i = RESPOSTAS.index(r)
        R.append(f"**{r}** — {desc_c}")
        R.append("")
        lin = []
        for a in avaliadores:
            vals = [int(crit[c][a][i]) if c != "nota" else int(nota[a][i]) for c in campos]
            lin.append([a] + vals)
        R.append(tabela_md(["Avaliador"] + [("Nota" if c == "nota" else c) for c in campos], lin))
        R.append("")
    R.append("As justificativas estão em `justificativas_por_resposta.md`.")

    # ---------------- Avisos ---------------------------------------------
    sec("## Avisos da leitura dos dados")
    R.extend([f"- {a}" for a in avisos] or ["- Nenhum."])

    sec("## Arquivos de entrada (sha256)")
    entradas = [arqs[p] for p in pids] + [ARQ_CLAUDE, ARQ_CLAUDE_MEDIANA]
    if verif:
        entradas.append(ARQ_VERIFICACAO)
    for arq in entradas:
        R.append(f"- `{arq.relative_to(PASTA) if arq.is_relative_to(PASTA) else arq}`: {sha256_arquivo(arq)}")

    (pasta_saida / "relatorio.md").write_text("\n".join(R) + "\n", encoding="utf-8")

    # ---------------- Justificativas lado a lado -------------------------
    J = ["# Justificativas por resposta", ""]
    if ficticia:
        J += ["> **DADOS FICTÍCIOS (TESTE).**", ""]
    J.append("Claude: execução representativa = a primeira cujas quatro notas coincidem com a mediana "
             "(se nenhuma coincidir, a execução 1). As notas das 5 execuções vêm entre parênteses.")
    for r in RESPOSTAS:
        J += ["", f"## {r}", ""]
        if verif:
            v = verif[r]
            J.append(f"Verificação objetiva: {v['situacao']}"
                     + (f", {v['aprovados']}/{v['total']} casos" if v["aprovados"] else "")
                     + (f" — {v['obs']}" if v["obs"] else ""))
            J.append("")
        for p in pids:
            g = profs[p][r]
            J.append(f"### {p}")
            for c in CRITERIOS:
                J.append(f"- **{c} {g[c]}** — {g[c + '_j'] or '(sem justificativa)'}")
            J.append(f"- **Nota {g['nota']}** — {g['nota_j'] or '(sem justificativa)'}")
            if g["obs"]:
                J.append(f"- Observações: {g['obs']}")
            J.append("")
        J.append("### LLM (Claude)")
        rep = next((e for e in range(1, 6)
                    if all(execs[r][e][k] == med_claude[r][k] for k in list(CRITERIOS) + ["nota"])), 1)
        todas = lambda k: ", ".join(str(execs[r][e][k]) for e in range(1, 6))
        if jus_claude and (r, rep) in jus_claude:
            jj = jus_claude[(r, rep)]
            J.append(f"Execução {rep}.")
            for c in CRITERIOS:
                J.append(f"- **{c} {med_claude[r][c]}** ({todas(c)}) — {jj[c]}")
            J.append(f"- **Nota {med_claude[r]['nota']}** ({todas('nota')}) — {jj['nota']}")
        else:
            for c in CRITERIOS:
                J.append(f"- **{c} {med_claude[r][c]}** ({todas(c)}) — (justificativa não disponível)")
            J.append(f"- **Nota {med_claude[r]['nota']}** ({todas('nota')})")
    (pasta_saida / "justificativas_por_resposta.md").write_text("\n".join(J) + "\n", encoding="utf-8")

    return pasta_saida, avisos, ficticia, pids, res_h1, (float(np.median(d)), p_w)


# ---------------------------------------------------------------------------
# Autoteste dos cálculos
# ---------------------------------------------------------------------------
def autoteste():
    ok = True

    def confere(nome, obtido, esperado, tol):
        nonlocal ok
        passou = abs(obtido - esperado) <= tol
        ok = ok and passou
        print(f"  [{'ok' if passou else 'FALHOU'}] {nome}: {obtido:.4f} (esperado {esperado:.4f} ± {tol})")

    print("ICC — exemplo de Shrout e Fleiss (1979), 6 alvos x 4 juízes:")
    sf = np.array([[9, 2, 5, 8], [6, 1, 3, 2], [8, 4, 6, 8], [7, 1, 2, 6], [10, 5, 6, 9], [6, 2, 4, 7]])
    r = icc(sf)
    confere("ICC(2,1) publicado 0,29", r["A1"][0], 0.29, 0.005)
    confere("ICC(3,1) publicado 0,71", r["C1"][0], 0.71, 0.005)
    confere("IC ICC(2,1) inferior (pacote psych do R: 0,02)", r["A1"][1], 0.019, 0.005)
    confere("IC ICC(2,1) superior (pacote psych do R: 0,76)", r["A1"][2], 0.761, 0.005)
    confere("IC ICC(3,1) inferior (pacote psych do R: 0,34)", r["C1"][1], 0.342, 0.005)
    confere("IC ICC(3,1) superior (pacote psych do R: 0,95)", r["C1"][2], 0.946, 0.005)

    print("τ-b contra o SciPy (com empates):")
    rng = np.random.default_rng(1)
    for t in range(5):
        x = rng.integers(0, 11, 9)
        y = rng.integers(0, 11, 9)
        confere(f"amostra {t + 1}", tau_b(x, y), float(stats.kendalltau(x, y, variant="b").statistic), 1e-12)

    print("p do τ-b por permutação contra o p exato do SciPy (sem empates):")
    x = np.array([1, 2, 3, 4, 5, 6, 7, 8, 9])
    y = np.array([2, 1, 4, 3, 6, 5, 9, 7, 8])
    p, _ = tau_b_permutacao(x, y, "maior")
    confere("unilateral", p, float(stats.kendalltau(x, y, method="exact", alternative="greater").pvalue), 1e-9)

    print("Wilcoxon exato contra o SciPy (sem empates nem zeros):")
    dd = np.array([1.5, -0.5, 2.0, 3.5, -1.0, 2.5, 4.0, -3.0, 0.25])
    _, p, _ = wilcoxon_exato(dd)
    confere("bilateral", p, float(stats.wilcoxon(dd, method="exact").pvalue), 1e-9)

    print("Tudo ok." if ok else "HÁ FALHAS — não use os resultados.")
    return ok


# ---------------------------------------------------------------------------
def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="Análise do TD (professores x Claude).")
    ap.add_argument("--pasta-notas", type=Path, default=PASTA_NOTAS_PADRAO,
                    help="pasta com as planilhas Notas_Px.xlsx (padrão: notas_professores)")
    ap.add_argument("--bootstrap", type=int, default=B_PADRAO, help=f"reamostras de bootstrap (padrão {B_PADRAO})")
    ap.add_argument("--autoteste", action="store_true", help="só confere os cálculos estatísticos")
    args = ap.parse_args()

    if args.autoteste:
        sys.exit(0 if autoteste() else 1)

    pasta_notas = args.pasta_notas if args.pasta_notas.is_absolute() else PASTA / args.pasta_notas
    try:
        pasta, avisos, ficticia, pids, h1, h2 = analisar(pasta_notas, args.bootstrap)
    except ErroDados as e:
        print(f"ERRO nos dados — análise interrompida, nada foi gravado:\n  {e}")
        sys.exit(2)

    if ficticia:
        print("*** DADOS FICTÍCIOS (TESTE) ***")
    print(f"Professores lidos: {', '.join(pids)}")
    print(f"H1: tau-b = {fmt(h1['tau_b'])}, p unilateral = {fmt(h1['p_unilateral_perm'], 4)}")
    print(f"H2: mediana de d = {fmt(h2[0], 2)}, p bilateral = {fmt(h2[1], 4)}")
    print(f"Avisos: {len(avisos)} (ver relatório)")
    print(f"Resultados em: {pasta}")


if __name__ == "__main__":
    main()
