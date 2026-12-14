# -*- coding: utf-8 -*-
"""Valor homologado do pregão inteiro, pela API de dados abertos do Compras.gov.br.

O consolidado do robô só traz os itens em que a OM tem cota ou adesão. Para o
"homologado do pregão" (todos os itens) consulta-se `1_consultarARP`, que lista
as atas de uma UASG gerenciadora com `valorTotal`, `quantidadeItens`,
`numeroCompra` e `anoCompra`. Soma-se `valorTotal` das atas não excluídas da
compra (pregão) — é o total registrado em ata, que num pregão SRP é o
homologado.

Regras do serviço (vistas no repo central-contratacoes e no OpenAPI público):
- `dataVigenciaInicialMin`/`Max` são obrigatórios; `tamanhoPagina` vai de 10 a 500;
- resposta: {"resultado": [...], "totalPaginas": n, ...}.

O resultado fica em data/arp_homologado.json. Se a API falhar num dia, vale o
último valor obtido (com a data da consulta), e o painel nunca quebra por isso.
"""

from __future__ import annotations

import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta

BASE = "https://dadosabertos.compras.gov.br"
EP_ATAS = "/modulo-arp/1_consultarARP"
USER_AGENT = "DashboardPregoesBCMS/1.0 (+uso interno BCMS)"
JANELA_DIAS = 60          # folga em torno do início de vigência conhecido
TIMEOUT_S = 60
TENTATIVAS = 2
ORCAMENTO_S = 480         # tempo máximo gasto na coleta (8 min)
WORKERS = 4


def _numero(txt) -> int | None:
    dig = re.sub(r"\D", "", str(txt or ""))
    return int(dig) if dig else None


def _get(params: dict) -> dict:
    url = f"{BASE}{EP_ATAS}?" + urllib.parse.urlencode(params)
    ultimo = None
    for tentativa in range(TENTATIVAS):
        try:
            req = urllib.request.Request(url, headers={"accept": "*/*", "User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=TIMEOUT_S) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            ultimo = e
            if e.code == 400:
                break
        except Exception as e:  # timeout, conexão recusada, JSON inválido
            ultimo = e
        time.sleep(3 * (tentativa + 1))
    raise RuntimeError(f"1_consultarARP falhou: {ultimo}")


def consultar_pregao(ger: str, pregao: str, inicio: date) -> dict:
    """Soma as atas da compra `pregao` ("90001/2025") da UASG `ger`."""
    num_txt, _, ano = str(pregao).partition("/")
    num = _numero(num_txt)
    params = {
        "codigoUnidadeGerenciadora": str(ger).strip(),
        "dataVigenciaInicialMin": (inicio - timedelta(days=JANELA_DIAS)).isoformat(),
        "dataVigenciaInicialMax": (inicio + timedelta(days=JANELA_DIAS)).isoformat(),
        "tamanhoPagina": 500,
    }
    atas = []
    pagina, total_paginas = 1, 1
    while pagina <= total_paginas:
        dados = _get(dict(params, pagina=pagina))
        total_paginas = int(dados.get("totalPaginas") or 1)
        for a in dados.get("resultado") or []:
            if a.get("ataExcluido"):
                continue
            if _numero(a.get("numeroCompra")) != num or str(a.get("anoCompra") or "").strip() != ano.strip():
                continue
            atas.append(a)
        pagina += 1
    # Se a mesma numeração existir em mais de uma modalidade, fica com o pregão.
    modalidades = {str(a.get("nomeModalidadeCompra") or "") for a in atas}
    if len(modalidades) > 1:
        atas = [a for a in atas if "PREG" in str(a.get("nomeModalidadeCompra") or "").upper()] or atas
    vistos, valor, n_itens, numeros = set(), 0.0, 0, []
    for a in atas:
        chave = a.get("numeroControlePncpAta") or a.get("numeroAtaRegistroPreco")
        if chave in vistos:
            continue
        vistos.add(chave)
        valor += float(a.get("valorTotal") or 0)
        n_itens += int(a.get("quantidadeItens") or 0)
        numeros.append(str(a.get("numeroAtaRegistroPreco") or ""))
    return {
        "valor": round(valor, 2),
        "n_atas": len(vistos),
        "n_itens": n_itens,
        "atas": sorted(numeros),
        "consultado_em": datetime.now().strftime("%Y-%m-%d"),
        "fonte": "Compras.gov.br (atas do pregão)",
    }


def carregar_cache(caminho: str) -> dict:
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            dados = json.load(f)
        return dados if isinstance(dados, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def atualizar(pregoes: dict[str, tuple[str, str, date]], caminho: str, log=print) -> dict:
    """`pregoes`: chave "ger · nº/ano" -> (ger, "nº/ano", início de vigência).

    Consulta a API para cada um (em paralelo, com orçamento de tempo) e grava o
    cache. Pregão que falha ou fica sem atas mantém o valor anterior do cache.
    Desligável com ARP_HOMOLOGADO=0 (ex.: teste local sem rede).
    """
    cache = carregar_cache(caminho)
    if os.environ.get("ARP_HOMOLOGADO", "1").strip() == "0" or not pregoes:
        return cache
    inicio_coleta = time.time()
    ok = falhas = vazios = 0
    with ThreadPoolExecutor(max_workers=WORKERS) as pool:
        futuros = {}
        for chave, (ger, pregao, ini) in sorted(pregoes.items()):
            futuros[pool.submit(_com_orcamento, inicio_coleta, ger, pregao, ini)] = chave
        for fut in as_completed(futuros):
            chave = futuros[fut]
            try:
                res = fut.result()
            except Exception as e:
                falhas += 1
                log(f"[AVISO] homologado do pregão {chave}: {e}")
                continue
            if res is None:
                falhas += 1
                continue
            if res["n_atas"] == 0:
                vazios += 1
                log(f"[AVISO] homologado do pregão {chave}: nenhuma ata achada na API")
                continue
            cache[chave] = res
            ok += 1
    log(f"[INFO] Homologado dos pregões (API): {ok} ok, {vazios} sem ata, {falhas} falhas "
        f"em {time.time() - inicio_coleta:.0f}s")
    try:
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=1, sort_keys=True)
    except OSError as e:
        log(f"[AVISO] não gravou {caminho}: {e}")
    return cache


def _com_orcamento(inicio_coleta: float, ger: str, pregao: str, ini: date):
    if time.time() - inicio_coleta > ORCAMENTO_S:
        return None
    return consultar_pregao(ger, pregao, ini)
