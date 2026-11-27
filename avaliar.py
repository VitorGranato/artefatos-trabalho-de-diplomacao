"""
avaliar.py: avaliação das respostas R01 a R09 pelo Claude (LLM as a Judge).
Trabalho de Diplomação, Ciência da Computação, PUC Minas (Poços de Caldas).

Uso (na pasta td-avaliacao-claude, com o ambiente virtual ativo):

  python avaliar.py --so-prompt    monta o prompt da R01 e o salva para conferência (não chama a API)
  python avaliar.py --piloto       1 resposta (R01) x 1 execução, em saidas_brutas/piloto/
                                   (o piloto NÃO entra na análise)
  python avaliar.py                avaliação real: 9 respostas x 5 execuções = 45 chamadas
                                   (se for interrompida, rodar de novo continua de onde parou)
  python avaliar.py --consolidar   só refaz os CSVs a partir das saídas já gravadas

Protocolo (fixado antes da execução; ver contexto_TD.md):
  - modelo claude-opus-5-5, effort "medium" (padrão do modelo, declarado explicitamente);
  - temperatura não é enviada (o modelo só aceita o padrão, 1,0); raciocínio adaptativo sempre ligado;
  - sem prompt de sistema e sem persona; uma resposta por chamada;
  - prompt = material do avaliador v1.0 (sem alterações) + a resposta + o formato de saída em JSON;
  - 5 execuções por resposta, consolidadas pela mediana;
  - execução com falha (erro da API, saída cortada, JSON inválido ou fora da escala) é gravada
    em saidas_brutas/falhas/, registrada no log e repetida.
"""

import argparse
import csv
import hashlib
import json
import platform
import re
import statistics
import sys
import time
from datetime import datetime
from pathlib import Path

import anthropic

# ---------------------------------------------------------------------------
# Parâmetros do protocolo
# ---------------------------------------------------------------------------
MODELO = "claude-opus-5-5"
EFFORT = "medium"            # padrão do Opus 5.5, enviado explicitamente
MAX_TOKENS = 16000           # limite rígido da saída (raciocínio + texto)
N_EXECUCOES = 5              # ímpar: a mediana é sempre um dos valores (inteiro)
RESPOSTAS = [f"R{i:02d}" for i in range(1, 10)]
RESPOSTA_PILOTO = "R01"
MAX_TENTATIVAS = 3           # tentativas por (resposta, execução) antes de interromper
ESPERA_ERRO_API = 30         # segundos de espera depois de um erro da API

# Preço por milhão de tokens (US$), só para estimar o custo. O valor cobrado está no Console.
PRECO_ENTRADA = 4.0
PRECO_SAIDA = 20.0           # os tokens de raciocínio são cobrados como saída

CRITERIOS = ("CT", "CO", "EX")

# ---------------------------------------------------------------------------
# Pastas e arquivos (relativos à pasta deste script)
# ---------------------------------------------------------------------------
PASTA = Path(__file__).resolve().parent
ARQ_MATERIAL = PASTA / "entrada" / "material_v1.0.txt"
PASTA_RESPOSTAS = PASTA / "entrada" / "respostas"
PASTA_SAIDAS = PASTA / "saidas_brutas"
PASTA_PILOTO = PASTA_SAIDAS / "piloto"
ARQ_LOG = PASTA / "log_execucao.txt"
ARQ_LOG_PILOTO = PASTA_PILOTO / "log_piloto.txt"
ARQ_CSV = PASTA / "notas_claude.csv"
ARQ_CSV_MEDIANA = PASTA / "notas_claude_mediana.csv"

# ---------------------------------------------------------------------------
# Instrução de formato (a única parte do prompt que não vem do material v1.0)
# ---------------------------------------------------------------------------
INSTRUCAO_SAIDA = """Avalie a resposta {codigo} conforme o material do avaliador acima. Devolva a avaliação somente como um objeto JSON, sem nenhum texto antes ou depois, com exatamente esta estrutura e nesta ordem (em cada critério, a justificativa vem antes do nível):

{
  "CT": {"justificativa": "<texto>", "nivel": <inteiro de 1 a 4>},
  "CO": {"justificativa": "<texto>", "nivel": <inteiro de 1 a 4>},
  "EX": {"justificativa": "<texto>", "nivel": <inteiro de 1 a 4>},
  "nota_geral": {"justificativa": "<texto>", "nota": <inteiro de 0 a 10>}
}"""


# ---------------------------------------------------------------------------
# Utilitários
# ---------------------------------------------------------------------------
def agora():
    """Data e hora local com fuso, ex.: 2026-11-12T17:15:03-03:00."""
    return datetime.now().astimezone().isoformat(timespec="seconds")


def carimbo():
    """Carimbo para nomes de arquivo, ex.: 20261112-171503."""
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def sha256(texto):
    return hashlib.sha256(texto.encode("utf-8")).hexdigest()


def ler_texto(caminho):
    # utf-8-sig descarta um BOM invisível, se houver; a leitura em modo texto
    # converte quebras \r\n (Windows) em \n.
    return caminho.read_text(encoding="utf-8-sig")


class Log:
    def __init__(self, caminho):
        self.caminho = caminho
        self.caminho.parent.mkdir(parents=True, exist_ok=True)

    def __call__(self, msg):
        linha = f"[{agora()}] {msg}"
        print(linha, flush=True)
        with open(self.caminho, "a", encoding="utf-8") as f:
            f.write(linha + "\n")


def gravar_json(caminho, dados):
    """Grava sem nunca sobrescrever (modo 'x' falha se o arquivo já existir)."""
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "x", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def caminho_livre(pasta, base):
    """Nome com data e hora; se já existir (duas gravações no mesmo segundo), acrescenta _2, _3..."""
    caminho = pasta / f"{base}_{carimbo()}.json"
    n = 2
    while caminho.exists():
        caminho = pasta / f"{base}_{carimbo()}_{n}.json"
        n += 1
    return caminho


# ---------------------------------------------------------------------------
# Entradas e prompt
# ---------------------------------------------------------------------------
def carregar_entradas():
    if not ARQ_MATERIAL.is_file():
        sys.exit(f"ERRO: material não encontrado: {ARQ_MATERIAL}")
    material = ler_texto(ARQ_MATERIAL)
    if not material.startswith("Material do avaliador") or "6. Nota geral (0 a 10)" not in material:
        sys.exit("ERRO: o material não parece ser o material_v1.0.txt completo.")

    respostas = {}
    for codigo in RESPOSTAS:
        caminho = PASTA_RESPOSTAS / f"{codigo}.txt"
        if not caminho.is_file():
            sys.exit(f"ERRO: resposta não encontrada: {caminho}")
        texto = ler_texto(caminho)
        if not texto.strip():
            sys.exit(f"ERRO: resposta vazia: {caminho}")
        respostas[codigo] = texto
    return material, respostas


def montar_prompt(material, codigo, resposta):
    # Só se removem quebras de linha nas pontas dos arquivos; espaços e indentação ficam intactos.
    return (
        "<material_do_avaliador>\n"
        + material.strip("\n")
        + "\n</material_do_avaliador>\n\n"
        + f'<resposta codigo="{codigo}">\n'
        + resposta.strip("\n")
        + "\n</resposta>\n\n"
        + INSTRUCAO_SAIDA.replace("{codigo}", codigo)
    )


# ---------------------------------------------------------------------------
# Leitura e validação da saída
# ---------------------------------------------------------------------------
def interpretar_saida(texto):
    """Devolve (avaliacao, notas, avisos). Lança ValueError se a saída for inválida."""
    avisos = []
    t = texto.strip()
    if not t:
        raise ValueError("saída sem texto")

    # Tolerância declarada: aceita o JSON dentro de cercas de código ```json ... ```.
    # Qualquer outro texto fora do objeto JSON torna a saída inválida.
    m = re.fullmatch(r"```(?:json)?\s*(.*?)\s*```", t, flags=re.S)
    if m:
        t = m.group(1)
        avisos.append("JSON veio dentro de cercas de código (aceito)")

    try:
        obj = json.loads(t)
    except json.JSONDecodeError as e:
        raise ValueError(f"JSON inválido: {e}") from None
    if not isinstance(obj, dict):
        raise ValueError("a saída não é um objeto JSON")

    notas = {}
    for chave, campo, minimo, maximo in [
        ("CT", "nivel", 1, 4), ("CO", "nivel", 1, 4), ("EX", "nivel", 1, 4),
        ("nota_geral", "nota", 0, 10),
    ]:
        item = obj.get(chave)
        if not isinstance(item, dict):
            raise ValueError(f"falta o objeto '{chave}'")
        just = item.get("justificativa")
        if not isinstance(just, str) or not just.strip():
            raise ValueError(f"'{chave}' sem justificativa")
        valor = item.get(campo)
        # bool é subclasse de int em Python; True/False não valem como nota.
        if type(valor) is not int:
            raise ValueError(f"'{chave}.{campo}' não é um número inteiro: {valor!r}")
        if not minimo <= valor <= maximo:
            raise ValueError(f"'{chave}.{campo}' fora da escala {minimo} a {maximo}: {valor}")
        ordem = list(item.keys())
        if ordem.index("justificativa") > ordem.index(campo):
            avisos.append(f"em '{chave}', o nível veio antes da justificativa")
        extras = set(item) - {"justificativa", campo}
        if extras:
            avisos.append(f"campos extras em '{chave}': {sorted(extras)}")
        notas["nota_geral" if chave == "nota_geral" else chave] = valor

    extras = set(obj) - {"CT", "CO", "EX", "nota_geral"}
    if extras:
        avisos.append(f"campos extras no objeto: {sorted(extras)}")
    return obj, notas, avisos


# ---------------------------------------------------------------------------
# Chamada à API
# ---------------------------------------------------------------------------
ERROS_DE_CONFIGURACAO = (
    anthropic.AuthenticationError,
    anthropic.PermissionDeniedError,
    anthropic.BadRequestError,
    anthropic.NotFoundError,
    anthropic.UnprocessableEntityError,
)


class Contador:
    def __init__(self):
        self.chamadas = 0
        self.entrada = 0
        self.saida = 0

    def somar(self, uso):
        self.chamadas += 1
        self.entrada += uso.get("input_tokens") or 0
        self.saida += uso.get("output_tokens") or 0

    def custo(self):
        return self.entrada * PRECO_ENTRADA / 1e6 + self.saida * PRECO_SAIDA / 1e6


def custo_estimado(uso):
    return round((uso.get("input_tokens") or 0) * PRECO_ENTRADA / 1e6
                 + (uso.get("output_tokens") or 0) * PRECO_SAIDA / 1e6, 4)


def executar(cliente, codigo, execucao, prompt, hashes, pasta_ok, pasta_falhas, log, contador, piloto):
    """Faz uma execução válida de (resposta, execução), repetindo falhas. Devolve o registro gravado."""
    for tentativa in range(1, MAX_TENTATIVAS + 1):
        registro = {
            "resposta": codigo,
            "execucao": execucao,
            "tentativa": tentativa,
            "piloto": piloto,
            "inicio": agora(),
            "fim": None,
            "parametros": {
                "model": MODELO,
                "max_tokens": MAX_TOKENS,
                "effort": EFFORT,
                "temperatura": "não enviada (padrão do modelo, 1,0)",
                "prompt_de_sistema": None,
            },
            "ambiente": {
                "sdk_anthropic": anthropic.__version__,
                "python": platform.python_version(),
                "sistema": platform.platform(),
            },
            "sha256": hashes | {"prompt": sha256(prompt)},
            "status": None,
            "motivo_falha": None,
            "avisos": [],
            "modelo_retornado": None,
            "stop_reason": None,
            "uso": None,
            "custo_estimado_usd": None,
            "notas": None,
            "avaliacao": None,
            "texto_saida": None,
            "request_id": None,
            "resposta_api": None,
            "prompt": prompt,
        }
        rotulo = f"{codigo} exec{execucao} tentativa {tentativa}"

        try:
            resp = cliente.messages.create(
                model=MODELO,
                max_tokens=MAX_TOKENS,
                messages=[{"role": "user", "content": prompt}],
                output_config={"effort": EFFORT},
            )
        except ERROS_DE_CONFIGURACAO as e:
            registro.update(fim=agora(), status="falha", motivo_falha=f"{type(e).__name__}: {e}")
            gravar_json(caminho_livre(pasta_falhas, f"{codigo}_exec{execucao}_falha"), registro)
            log(f"{rotulo}: ERRO DE CONFIGURAÇÃO ({type(e).__name__}). Execução interrompida: {e}")
            sys.exit(1)
        except anthropic.APIError as e:
            # Conexão, tempo esgotado, 429, 5xx, 529: o SDK já tentou de novo sozinho (max_retries).
            registro.update(fim=agora(), status="falha", motivo_falha=f"{type(e).__name__}: {e}")
            gravar_json(caminho_livre(pasta_falhas, f"{codigo}_exec{execucao}_falha"), registro)
            log(f"{rotulo}: FALHA (erro da API: {type(e).__name__}). Nova tentativa em {ESPERA_ERRO_API} s.")
            time.sleep(ESPERA_ERRO_API)
            continue

        dump = resp.model_dump(mode="json")
        uso = dump.get("usage") or {}
        contador.somar(uso)
        texto = "".join(b.text for b in resp.content if getattr(b, "type", None) == "text")
        registro.update(
            fim=agora(),
            modelo_retornado=resp.model,
            stop_reason=resp.stop_reason,
            uso=uso,
            custo_estimado_usd=custo_estimado(uso),
            texto_saida=texto,
            request_id=getattr(resp, "_request_id", None),
            resposta_api=dump,
        )
        if resp.model != MODELO:
            registro["avisos"].append(f"modelo retornado ({resp.model}) diferente do pedido ({MODELO})")

        try:
            if resp.stop_reason != "end_turn":
                raise ValueError(f"stop_reason = {resp.stop_reason} (esperado: end_turn)")
            avaliacao, notas, avisos = interpretar_saida(texto)
        except ValueError as e:
            registro.update(status="falha", motivo_falha=str(e))
            gravar_json(caminho_livre(pasta_falhas, f"{codigo}_exec{execucao}_falha"), registro)
            log(f"{rotulo}: FALHA ({e}). Repetindo.")
            continue

        registro["avisos"] += avisos
        registro.update(status="ok", avaliacao=avaliacao, notas=notas)
        if piloto:
            gravar_json(caminho_livre(pasta_ok, f"{codigo}_exec{execucao}"), registro)
        else:
            gravar_json(pasta_ok / f"{codigo}_exec{execucao}.json", registro)
        log(f"{rotulo}: ok | CT={notas['CT']} CO={notas['CO']} EX={notas['EX']} "
            f"nota={notas['nota_geral']} | tokens entrada={uso.get('input_tokens')} "
            f"saída={uso.get('output_tokens')} | ~US$ {registro['custo_estimado_usd']:.4f}"
            + (f" | avisos: {'; '.join(registro['avisos'])}" if registro["avisos"] else ""))
        return registro

    log(f"{codigo} exec{execucao}: {MAX_TENTATIVAS} tentativas falharam. Execução interrompida; "
        f"veja saidas_brutas/falhas/. Rodar de novo retoma deste ponto.")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Consolidação
# ---------------------------------------------------------------------------
def carregar_registro_ok(caminho):
    with open(caminho, encoding="utf-8") as f:
        reg = json.load(f)
    if reg.get("status") != "ok" or not reg.get("notas"):
        sys.exit(f"ERRO: {caminho.name} existe, mas não é uma execução válida.")
    return reg


def consolidar(log=print):
    linhas, faltando = [], []
    for codigo in RESPOSTAS:
        for execucao in range(1, N_EXECUCOES + 1):
            caminho = PASTA_SAIDAS / f"{codigo}_exec{execucao}.json"
            if not caminho.is_file():
                faltando.append(caminho.name)
                continue
            n = carregar_registro_ok(caminho)["notas"]
            linhas.append([codigo, execucao, n["CT"], n["CO"], n["EX"], n["nota_geral"]])
    if faltando:
        log(f"Consolidação não feita: faltam {len(faltando)} execuções ({', '.join(faltando)}).")
        return False

    with open(ARQ_CSV, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["resposta", "execucao", "CT", "CO", "EX", "nota_geral"])
        w.writerows(linhas)

    with open(ARQ_CSV_MEDIANA, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["resposta", "CT", "CO", "EX", "nota_geral"])
        for codigo in RESPOSTAS:
            da_resposta = [l for l in linhas if l[0] == codigo]
            # Com 5 valores, a mediana é o 3º valor ordenado: sempre um inteiro.
            w.writerow([codigo] + [int(statistics.median(l[i] for l in da_resposta)) for i in range(2, 6)])

    log(f"Consolidação: {ARQ_CSV.name} ({len(linhas)} linhas) e {ARQ_CSV_MEDIANA.name} ({len(RESPOSTAS)} linhas).")
    return True


# ---------------------------------------------------------------------------
# Modos
# ---------------------------------------------------------------------------
def cabecalho(log, modo, material, respostas, hashes_respostas):
    log("=" * 70)
    log(f"Início: modo {modo}")
    log(f"Modelo {MODELO} | effort {EFFORT} | max_tokens {MAX_TOKENS} | sem temperatura | sem prompt de sistema")
    log(f"SDK anthropic {anthropic.__version__} | Python {platform.python_version()} | {platform.platform()}")
    log(f"sha256 material_v1.0.txt: {sha256(material)}")
    for codigo in respostas:
        log(f"sha256 {codigo}.txt: {hashes_respostas[codigo]}")


def criar_cliente():
    # A chave vem da variável de ambiente ANTHROPIC_API_KEY (nunca de arquivo da pasta).
    return anthropic.Anthropic(max_retries=4, timeout=600.0)


def modo_so_prompt(material, respostas):
    prompt = montar_prompt(material, RESPOSTA_PILOTO, respostas[RESPOSTA_PILOTO])
    destino = PASTA_PILOTO / f"prompt_{RESPOSTA_PILOTO}.txt"
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(prompt, encoding="utf-8", newline="\n")
    print(f"Prompt de {RESPOSTA_PILOTO} salvo em: {destino}")
    print(f"{len(prompt)} caracteres | sha256 {sha256(prompt)}")
    print("Nenhuma chamada à API foi feita.")


def modo_piloto(material, respostas, hashes_respostas):
    log = Log(ARQ_LOG_PILOTO)
    cabecalho(log, "PILOTO (não entra na análise)", material, {RESPOSTA_PILOTO: None}, hashes_respostas)
    contador = Contador()
    prompt = montar_prompt(material, RESPOSTA_PILOTO, respostas[RESPOSTA_PILOTO])
    hashes = {"material": sha256(material), "resposta": hashes_respostas[RESPOSTA_PILOTO]}
    reg = executar(criar_cliente(), RESPOSTA_PILOTO, 1, prompt, hashes,
                   PASTA_PILOTO, PASTA_PILOTO / "falhas", log, contador, piloto=True)
    log(f"Piloto concluído. Custo estimado desta chamada: US$ {contador.custo():.4f}; "
        f"estimativa para 45 chamadas: US$ {contador.custo() * 45:.2f} (sem contar repetições).")
    print("\nAvaliação devolvida:")
    print(json.dumps(reg["avaliacao"], ensure_ascii=False, indent=2))


def modo_avaliacao(material, respostas, hashes_respostas):
    log = Log(ARQ_LOG)
    print("Regra de cegamento: o Claude roda antes de qualquer nota dos professores ser vista.")
    resp = input("Confirma que nenhuma planilha de professor foi aberta até agora? (s/n): ").strip().lower()
    if resp != "s":
        print("Execução cancelada.")
        return
    cabecalho(log, "AVALIAÇÃO REAL (9 respostas x 5 execuções)", material, respostas, hashes_respostas)
    log("Confirmação do pesquisador: nenhuma planilha de professor aberta até o início desta execução.")

    cliente = criar_cliente()
    contador = Contador()
    hash_material = sha256(material)

    # Ordem: rodada 1 (R01..R09), rodada 2 (R01..R09), ... para espalhar as execuções no tempo.
    for execucao in range(1, N_EXECUCOES + 1):
        for codigo in RESPOSTAS:
            prompt = montar_prompt(material, codigo, respostas[codigo])
            destino = PASTA_SAIDAS / f"{codigo}_exec{execucao}.json"
            if destino.exists():
                reg = carregar_registro_ok(destino)
                if reg["sha256"]["prompt"] != sha256(prompt):
                    sys.exit(f"ERRO: {destino.name} foi gerado com um prompt diferente do atual "
                             f"(material ou resposta mudou). Nada foi alterado; verifique antes de seguir.")
                continue  # já feita: retoma sem repetir
            executar(cliente, codigo, execucao, prompt,
                     {"material": hash_material, "resposta": hashes_respostas[codigo]},
                     PASTA_SAIDAS, PASTA_SAIDAS / "falhas", log, contador, piloto=False)

    log(f"Chamadas nesta sessão: {contador.chamadas} | tokens entrada={contador.entrada} "
        f"saída={contador.saida} | custo estimado ~US$ {contador.custo():.2f}")
    consolidar(log)
    log("Fim.")


def main():
    p = argparse.ArgumentParser(description="Avaliação das respostas R01 a R09 pelo Claude (TD).")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--so-prompt", action="store_true", help="só monta e salva o prompt da R01 (sem API)")
    g.add_argument("--piloto", action="store_true", help="1 resposta x 1 execução, fora da análise")
    g.add_argument("--consolidar", action="store_true", help="só refaz os CSVs")
    args = p.parse_args()

    if args.consolidar:
        consolidar()
        return

    material, respostas = carregar_entradas()
    hashes_respostas = {c: sha256(t) for c, t in respostas.items()}

    if args.so_prompt:
        modo_so_prompt(material, respostas)
    elif args.piloto:
        modo_piloto(material, respostas, hashes_respostas)
    else:
        modo_avaliacao(material, respostas, hashes_respostas)


if __name__ == "__main__":
    main()
