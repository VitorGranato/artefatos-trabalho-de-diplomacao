# Artefatos do Trabalho de Diplomação

Material, prompt e scripts do Trabalho de Diplomação (TD) em Ciência da Computação da PUC Minas, campus Poços de Caldas:

**Concordância entre um LLM e professores na avaliação de soluções em C para busca em árvore binária de busca: um estudo exploratório**

Autor: Vitor Hugo Granato Moreira do Prado · Orientadora: Profa. Luciana De Nardin

## Sobre o estudo

Voluntários enviaram, por formulário on-line, soluções em C para a busca recursiva em uma árvore binária de busca (BST). As 9 respostas recebidas foram avaliadas de forma independente, com a mesma rubrica, por três professores de Ciência da Computação e por um LLM, o Claude Opus 5.5 (`claude-opus-5-5`) acessado pela API. O estudo compara, separadamente, a **ordenação** das soluções e o **nível das notas**, usando a concordância entre os professores como linha de base humana.

## Conteúdo do repositório

| Arquivo | Descrição |
|---|---|
| `material/Material_do_avaliador_v1.0.pdf` | Material entregue aos avaliadores: instruções, enunciado apresentado aos participantes, referência para os descritores, rubrica (critérios CT, CO e EX) e faixas da nota geral. Versão 1.0, congelada em 06/11/2026. |
| `entrada/material_v1.0.txt` | Texto do mesmo material, extraído do PDF, exatamente como foi enviado ao LLM. |
| `modelo_prompt.txt` | Estrutura do prompt de cada chamada à API, com marcadores no lugar do material e da resposta. |
| `avaliar.py` | Script da avaliação pelo LLM: monta o prompt, chama a API (9 respostas × 5 execuções), valida o JSON devolvido, grava as saídas brutas e consolida as notas pela mediana. |
| `teste_api.py` | Teste inicial de conexão com a API, que verificou que o modelo não aceita o parâmetro `temperature`. |
| `analise_td.py` | Script da análise estatística: τ-b de Kendall com teste por permutação exata (H1), Wilcoxon pareado exato e Bland–Altman (H2), ICC, bootstrap e análise descritiva por critério. A opção `--autoteste` confere os cálculos contra valores publicados. |
| `requirements.txt` | Ambiente usado para executar o `avaliar.py`. |
| `log_execucao.txt` | Log da avaliação pelo LLM em 16/11/2026: parâmetros, ambiente, hashes SHA-256 das entradas, confirmação de que nenhuma planilha de professor havia sido aberta, e notas, tokens e custo estimado de cada uma das 45 chamadas. |
| `notas_claude.csv` | Notas do LLM nas 45 execuções (critérios CT, CO, EX e nota geral). |
| `notas_claude_mediana.csv` | Notas do LLM consolidadas pela mediana das 5 execuções de cada resposta. |

## O que não está publicado

Por compromisso de privacidade assumido com os participantes, **não são publicados**: as respostas dos participantes, as saídas brutas do LLM (que contêm o prompt completo, com a resposta, e justificativas que citam o código) e as planilhas de avaliação dos professores. Por isso, os scripts documentam o procedimento, mas não podem ser executados sobre os dados originais a partir deste repositório. As notas do LLM e o log da execução são publicados porque identificam as respostas apenas por código (R01 a R09).

## Como executar

Requer Python 3 (as avaliações foram feitas com Python 3.13 e o SDK `anthropic` 2.8.0).

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate    Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
```

**Avaliação pelo LLM.** A chave da API é lida da variável de ambiente `ANTHROPIC_API_KEY`, nunca de um arquivo. As respostas devem estar em `entrada/respostas/R01.txt` a `R09.txt`.

```bash
python avaliar.py --so-prompt     # monta e salva o prompt da R01, sem chamar a API
python avaliar.py --piloto        # 1 chamada de teste, fora da análise
python avaliar.py                 # avaliação completa: 45 chamadas
```

**Análise.** Requer também `numpy`, `scipy`, `matplotlib` e `openpyxl`.

```bash
pip install numpy scipy matplotlib openpyxl
python analise_td.py --autoteste  # confere os cálculos estatísticos
python analise_td.py              # análise (requer as planilhas dos professores e as notas do LLM)
```

## Licença

Distribuído sob a licença MIT (ver `LICENSE`).
