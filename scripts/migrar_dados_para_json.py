#!/usr/bin/env python3
"""Migração única dos dados do dashboard Soja 25/26 para JSON.

Extrai os conjuntos de dados que hoje estão embutidos em ``index.html``
(``const LOTS = [...]`` etc.) e grava ``data/dashboard-soja-2526.json``.

Uso (rodar UMA vez, contra o index.html que ainda tem os dados):
    python scripts/migrar_dados_para_json.py
    python scripts/migrar_dados_para_json.py --html index.html --saida data/dashboard-soja-2526.json

Este script NÃO é mais o caminho de upload (unificação do login,
dez/2026): a opção --upload foi desativada porque ela subia os dados
para uma coleção própria e separada, DUPLICANDO a fonte da verdade.
O caminho certo já existe: ``seedmax-qualidade/scripts/migrar_do_html.py``
+ workflow ``migracao-inicial.yml``, que escreve na coleção ``qualidade/``
(docs {nome}__{i} + _meta). O JSON gerado aqui serve SÓ como artefato de
conferência (comparar com o que está no banco) — não é commitado e não
é enviado a lugar nenhum.

O JSON gerado NÃO deve ser commitado: ``data/`` está no .gitignore.
Ele é só o artefato de migração/upload — os dados passam a viver no
Firestore, atrás do login do Firebase. Os conjuntos estáticos que o
``atualizar.py`` não gera (TZ_DATA, CAMPOS_SIGEF) são extraídos aqui
uma vez e preservados nas execuções seguintes do ``atualizar.py``.
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime, timezone, timedelta

# Conjuntos operacionais que saem do HTML público e vão para o Firestore.
# (As constantes de configuração/apresentação — CV_META, BIOTECH_COLORS,
# RANK_COLOR etc. — continuam no index.html: não são dados da safra.)
CONJUNTOS_ARRAYS = [
    "LOTES_COMPRADOS", "NOSSO_PLANTIO", "LOTS_INVERNO",
    "NOSSO_PLANTIO_INVERNO", "LOTES_COMPRADOS_INVERNO", "BENEF_INVERNO",
    "HISTORICO_APROVACAO", "PMS_CV", "SUMMARY_PREV", "SUMMARY", "LOTS",
    "BENEF", "CAMPOS_SIGEF",
]
CONJUNTOS_OBJETOS = [
    "CV_META_INVERNO", "MUDANCAS_RECENTES", "TZ_DATA", "DIAG_DATA",
]
CONJUNTOS = CONJUNTOS_ARRAYS + CONJUNTOS_OBJETOS

HTML_PADRAO = "index.html"
SAIDA_PADRAO = os.path.join("data", "dashboard-soja-2526.json")


def log(msg):
    print(msg, flush=True)


def extrair(html, nome):
    """Extrai `const NOME = [...]` ou `{...}` do HTML e devolve o valor."""
    abre, fecha = (r"\[", r"\]") if nome in CONJUNTOS_ARRAYS else (r"\{", r"\}")
    m = re.search(rf"const {nome} = ({abre}.*?{fecha});", html, re.DOTALL)
    if not m:
        raise SystemExit(f"ERRO: não encontrei 'const {nome}' no HTML.")
    try:
        return json.loads(m.group(1))
    except json.JSONDecodeError as e:
        raise SystemExit(f"ERRO: 'const {nome}' não é JSON válido: {e}")


def montar(html):
    agora = datetime.now(timezone(timedelta(hours=-3))).isoformat(timespec="seconds")
    conjuntos = {}
    for nome in CONJUNTOS:
        valor = extrair(html, nome)
        tamanho = len(valor) if isinstance(valor, (list, dict)) else 0
        log(f"  {nome}: {tamanho} itens/chaves")
        conjuntos[nome] = valor
    return {
        "meta": {
            "geradoEm": agora,
            "fonte": "scripts/migrar_dados_para_json.py (extraído do index.html)",
            "colecaoFirestore": "qualidade (via seedmax-qualidade/scripts/migrar_do_html.py)",
            "aviso": "NÃO commitar este arquivo: data/ está no .gitignore. "
                     "Os dados vivem no Firestore, atrás do login.",
        },
        "conjuntos": conjuntos,
    }


def enviar_firestore(dados):
    """DESATIVADO na unificação do login (dez/2026).

    Subir para uma coleção própria duplicaria os dados — a fonte da
    verdade é a coleção qualidade/, escrita por seedmax-qualidade/
    scripts/migrar_do_html.py. Esta função agora sempre recusa.
    """
    log("\nRECUSADO: --upload foi desativado na unificação do login.")
    log("Subir para uma coleção própria duplicaria os dados.")
    log("O caminho certo é seedmax-qualidade/scripts/migrar_do_html.py")
    log("(+ workflow migracao-inicial.yml), que escreve em qualidade/.")
    return False


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--html", default=HTML_PADRAO)
    ap.add_argument("--saida", default=SAIDA_PADRAO)
    ap.add_argument("--upload", action="store_true",
                    help="também subir os conjuntos ao Firestore (precisa de credencial)")
    args = ap.parse_args()

    with open(args.html, encoding="utf-8") as f:
        html = f.read()
    log("Extraindo conjuntos de dados do HTML...")
    dados = montar(html)

    os.makedirs(os.path.dirname(args.saida) or ".", exist_ok=True)
    with open(args.saida, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False)
    total = sum(len(json.dumps(v, ensure_ascii=False))
                for v in dados["conjuntos"].values())
    log(f"\nJSON gerado: {args.saida} ({len(dados['conjuntos'])} conjuntos, "
        f"~{total // 1024} KB de dados)")
    log("Lembrete: este arquivo NÃO é commitado (data/ está no .gitignore).")

    if args.upload:
        log("\nSubindo ao Firestore...")
        if not enviar_firestore(dados):
            sys.exit(2)
    log("\nOK.")


if __name__ == "__main__":
    main()
