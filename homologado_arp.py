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

Com o `numeroControlePncpCompra` das atas, consulta-se também a compra no
PNCP (`/api/consulta/v1/orgaos/{cnpj}/compras/{ano}/{seq}`), cujo
`valorTotalHomologado` é o homologado oficial do pregão. Esse é o valor
exibido; a soma das atas fica como conferência e fallback.

Janela de vigência: as atas de um pregão de ano Y começam em Y ou depois
(assinadas após a homologação), então a consulta cobre de 1º/jan de Y até
31/dez de Y+2. A janela antiga (±60 dias do início visto no consolidado)
perdia atas assinadas antes: no 160321 · 90001/2025 achou 1 ata de 4 itens
(R$ 1,33 mi) num pregão homologado em R$ 5,16 mi.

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
PNCP_COMPRA = "https://pncp.gov.br/api/consulta/v1/orgaos/{cnpj}/compras/{ano}/{seq}"
DIVERGENCIA_TOLERADA = 0.01   # 1%: acima disso o painel marca atas x PNCP
# A API recusa (HTTP 400) janela de vigência acima de 365 dias; consulta em
# fatias de 180 dias para ficar longe do limite.
FATIA_DIAS = 180
USER_AGENT = "DashboardPregoesBCMS/1.0 (+uso interno BCMS)"
TIMEOUT_S = 60
TENTATIVAS = 2
ORCAMENTO_S = 480         # tempo máximo gasto na coleta (8 min)
WORKERS = 4


def _numero(txt) -> int | None:
    dig = re.sub(r"\D", "", str(txt or ""))
    return int(dig) if dig else None


def _get(params: dict) -> dict:
    return _get_url(f"{BASE}{EP_ATAS}?" + urllib.parse.urlencode(params))


def _get_url(url: str) -> dict:
    ultimo = None
    for tentativa in range(TENTATIVAS):
        try:
            req = urllib.request.Request(url, headers={"accept": "*/*", "User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=TIMEOUT_S) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            ultimo = e
            if e.code == 400:
                try:
                    ultimo = f"HTTP 400: {e.read().decode('utf-8', 'replace')[:200]}"
                except Exception:
                    pass
                break
        except Exception as e:  # timeout, conexão recusada, JSON inválido
            ultimo = e
        time.sleep(3 * (tentativa + 1))
    raise RuntimeError(f"consulta falhou ({url.split('?')[0]}): {ultimo}")


def _homologado_pncp(controle: str) -> dict | None:
    """Compra no PNCP pelo id "cnpj-1-seq/ano": valor homologado oficial."""
    m = re.match(r"^(\d{14})-\d+-(\d+)/(\d{4})$", str(controle or "").strip())
    if not m:
        return None
    cnpj, seq, ano = m.group(1), int(m.group(2)), m.group(3)
    d = _get_url(PNCP_COMPRA.format(cnpj=cnpj, ano=ano, seq=seq))
    if not isinstance(d, dict) or d.get("valorTotalHomologado") is None:
        return None
    return {
        "valor": round(float(d.get("valorTotalHomologado") or 0), 2),
        "estimado": round(float(d.get("valorTotalEstimado") or 0), 2),
        "situacao": str(d.get("situacaoCompraNome") or ""),
        "controle": controle,
    }


def janela(ano: int, inicio: date | None = None) -> tuple[date, date]:
    """De 1º/jan do ano do pregão até 31/dez de dois anos depois.

    Inclui também o início visto no consolidado, se cair fora (pregão antigo
    com ata nova)."""
    ini, fim = date(ano, 1, 1), date(ano + 2, 12, 31)
    if inicio:
        ini, fim = min(ini, inicio), max(fim, inicio)
    return ini, fim


def fatias(ini: date, fim: date, dias: int = FATIA_DIAS) -> list[tuple[date, date]]:
    """Divide [ini, fim] (datas inclusivas) em pedaços de até `dias` dias."""
    out, a = [], ini
    while a <= fim:
        b = min(fim, a + timedelta(days=dias - 1))
        out.append((a, b))
        a = b + timedelta(days=1)
    return out


def consultar_pregao(ger: str, pregao: str, inicio: date) -> dict:
    """Atas da compra `pregao` ("90001/2025") da UASG `ger`, somadas, e o PNCP."""
    num_txt, _, ano = str(pregao).partition("/")
    num = _numero(num_txt)
    j_ini, j_fim = janela(int(ano), inicio)
    atas = []
    for f_ini, f_fim in fatias(j_ini, j_fim):
        params = {
            "codigoUnidadeGerenciadora": str(ger).strip(),
            "dataVigenciaInicialMin": f_ini.isoformat(),
            "dataVigenciaInicialMax": f_fim.isoformat(),
            "tamanhoPagina": 500,
        }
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
    vistos, valor, n_itens, numeros, controles = set(), 0.0, 0, [], set()
    for a in atas:
        if a.get("numeroControlePncpCompra"):
            controles.add(str(a["numeroControlePncpCompra"]).strip())
        chave = a.get("numeroControlePncpAta") or a.get("numeroAtaRegistroPreco")
        if chave in vistos:
            continue
        vistos.add(chave)
        valor += float(a.get("valorTotal") or 0)
        n_itens += int(a.get("quantidadeItens") or 0)
        numeros.append(str(a.get("numeroAtaRegistroPreco") or ""))
    valor_atas = round(valor, 2)
    pncp = None
    if len(controles) == 1:
        try:
            pncp = _homologado_pncp(next(iter(controles)))
        except Exception:
            pncp = None
    if pncp and pncp["valor"] > 0:
        final, fonte = pncp["valor"], "PNCP (valor homologado da compra)"
    else:
        final, fonte = valor_atas, "Compras.gov.br (soma das atas do pregão)"
    return {
        "valor": final,
        "valor_atas": valor_atas,
        "valor_pncp": pncp["valor"] if pncp else None,
        "situacao_pncp": pncp["situacao"] if pncp else "",
        "controle_pncp": next(iter(controles)) if len(controles) == 1 else "",
        "n_atas": len(vistos),
        "n_itens": n_itens,
        "atas": sorted(numeros),
        "janela": [j_ini.isoformat(), j_fim.isoformat()],
        "consultado_em": datetime.now().strftime("%Y-%m-%d"),
        "fonte": fonte,
    }


def diverge(reg: dict) -> bool:
    """True quando atas e PNCP discordam acima da tolerância."""
    a, p = reg.get("valor_atas"), reg.get("valor_pncp")
    if not a or not p:
        return False
    return abs(a - p) / max(a, p) > DIVERGENCIA_TOLERADA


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
    # Registros da versão com janela de ±60 dias (sem "janela") não valem mais.
    cache = {k: v for k, v in carregar_cache(caminho).items() if isinstance(v, dict) and v.get("janela")}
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
            if res["n_atas"] == 0 and not res.get("valor_pncp"):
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
