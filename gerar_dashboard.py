# -*- coding: utf-8 -*-
"""Dashboard "Capacidade de Empenho" — Atas de Registro de Preços (BCMS).

Lê o consolidado do Robô Extrator de Pregões (Consolidado_Pregoes.xlsx, nome
fixo no Google Drive → link estável), calcula a capacidade de empenho
(Qtd. Saldo × Valor Unitário das atas vigentes, nas linhas da UASG alvo) e gera
um site estático autocontido em site/index.html para o GitHub Pages.

Uso:
  py -3 gerar_dashboard.py                       # baixa do Drive (DRIVE_FILE_ID)
  SOURCE_XLSX=caminho.xlsx py -3 gerar_dashboard.py   # usa arquivo local (teste)

Ambiente:
  DRIVE_FILE_ID  ID do arquivo no Drive (ou usa o padrão embutido)
  SOURCE_XLSX    caminho local (tem precedência; para teste)
  UASG_ALVO      prefixo da UASG participante (padrão: 160329 = BCMS)
"""

from __future__ import annotations

import html
import io
import json
import math
import os
import re
import unicodedata
import urllib.request
from datetime import datetime, timedelta

from openpyxl import load_workbook

import homologado_arp

# ---------------------------------------------------------------- configuração
BASE = os.path.dirname(os.path.abspath(__file__))
SITE = os.path.join(BASE, "site")
DATA = os.path.join(BASE, "data")

# ID do Consolidado_Pregoes.xlsx no Google Drive (Compartilhar → qualquer
# pessoa com o link). Pode ser sobrescrito pelo secret/variável DRIVE_FILE_ID.
DRIVE_FILE_ID_PADRAO = "1Jp2lSSR1m_FofvlwJbcOUT9wCXxG6785"

UASG_ALVO = os.environ.get("UASG_ALVO", "160329").strip()
NOME_UNIDADE = os.environ.get("NOME_UNIDADE", "Batalhão Central de Manutenção e Suprimento")
NOME_CURTO = os.environ.get("NOME_CURTO", "BCMS")

# Unidade "primária" — a que vira index.html no site multi-unidade. As demais
# viram <slug>.html. `main()` gera uma página por OMDS com dados (looping por
# UNIDADES e reatribuindo UASG_ALVO/NOME_* a cada volta).
UASG_PRIMARIO = UASG_ALVO

AUSENTE = "Informação ausente"

# ---------------------------------------------------------------- OMDS (unidades)
# Manifesto das OM Diretamente Subordinadas. O brasão (logo) é a identidade que
# troca ao clicar; o `accent` (cor derivada do logo, já validada p/ contraste)
# tinge apenas o "cromo" (barra de topo, chip ativo, moldura) — gráficos e
# status permanecem na paleta medida, para não colidir com o vermelho de
# "Vencida". Uma unidade só é considerada COLETADA se for a UASG_ALVO desta
# geração (é a única com dados reais); as demais mostram "Aguardando coleta".
#
# ⚠️ Confirme os nomes oficiais de BMSA e ECT.
UNIDADES = [
    {"sigla": "BCMS",    "nome": "Batalhão Central de Manutenção e Suprimento",
     "uasg": "160329", "logo": "BCMS.png",  "accent": "#ef4444", "rgb": "239, 68, 68", "id": "BCMS"},
    {"sigla": "Ba Ap Log", "nome": "Base de Apoio Logístico",
     "uasg": "160238", "logo": "BaApLog.png", "accent": "#3b82f6", "rgb": "59, 130, 246", "id": "BAAPLOG"},
    {"sigla": "1º D Sup", "nome": "1º Depósito de Suprimento",
     "uasg": "160307", "logo": "1DSUP.png", "accent": "#10b981", "rgb": "16, 185, 129", "id": "DSUP1"},
    {"sigla": "BMSA",    "nome": "Batalhão de Manutenção e Suprimento de Armamento",
     "uasg": "160304", "logo": "BMSA.png",  "accent": "#8b5cf6", "rgb": "139, 92, 246", "id": "BMSA"},
    {"sigla": "D C Mun", "nome": "Depósito Central de Munição",
     "uasg": "160246", "logo": "DCMUN.png", "accent": "#0ea5e9", "rgb": "14, 165, 233", "id": "DCMUN"},
    {"sigla": "ECT",     "nome": "Estabelecimento Central de Transportes",
     "uasg": "160321", "logo": "Ect.png",   "accent": "#f59e0b", "rgb": "245, 158, 11", "id": "ECT"},
]

# UASG → sigla das OMDS que conhecemos (o consolidado só traz o número da UASG
# gerenciadora, sem nome). Só nomeamos as unidades do manifesto; as demais
# gerenciadoras (dezenas de UASGs externas) aparecem só com o número.
NOME_POR_UASG = {u["uasg"]: u["sigla"] for u in UNIDADES}
OM_POR_UASG = {u["uasg"]: u for u in UNIDADES}


def unidade_ativa() -> dict:
    """A unidade cujos dados esta geração contém (a UASG_ALVO)."""
    for u in UNIDADES:
        if u["uasg"] == UASG_ALVO:
            return u
    return {"sigla": NOME_CURTO, "nome": NOME_UNIDADE, "uasg": UASG_ALVO,
            "logo": "BCMS.png", "accent": "#ef4444", "rgb": "239, 68, 68", "id": "BCMS"}


def unidades_json() -> str:
    """Manifesto para o JS, marcando qual está coletada (a UASG_ALVO)."""
    saida = [dict(u, coletado=(u["uasg"] == UASG_ALVO)) for u in UNIDADES]
    return json.dumps(saida, ensure_ascii=False)


def _slug(u: dict) -> str:
    """Nome de arquivo da página da unidade (sem acento/espaço)."""
    s = unicodedata.normalize("NFKD", u["sigla"]).encode("ascii", "ignore").decode()
    s = re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")
    return s or u["uasg"]


def pagina_da_unidade(u: dict, modo: str = "baaplog") -> str:
    """Arquivo HTML da unidade.
    No modo Ba Ap Log consolidado (site/), index.html é o consolidado das 6 OMDS
    e cada unidade tem sua página própria (<slug>.html, incluindo bcms.html).
    No modo BCMS exclusivo (site/bcms/), a única página é index.html.
    """
    if modo == "bcms":
        return "index.html"
    return f"{_slug(u)}.html"


def omds_nav_html(com_dados, atual_uasg: str, assets_base: str = "assets/") -> str:
    """Vitrine Heráldica de OMDS: card Consolidado (Ba Ap Log · 6 OM) + 1 card
    interativo por unidade com dados; unidades sem dados ficam apagadas."""
    cards = []
    is_dict = isinstance(com_dados, dict)

    # Card 0: Visão consolidada das 6 OMDS (index.html)
    eh_consolidado = (atual_uasg == "ALL")
    tot_cap = sum(mu.get("cap_total", 0.0) for mu in com_dados.values()) if is_dict else 0.0
    tot_itens = sum(mu.get("n_itens", 0) for mu in com_dados.values()) if is_dict else 0
    n_oms = len(com_dados) if is_dict else len(UNIDADES)
    cons_badge = f"{fmt_short(tot_cap)} • {n_oms} OM"
    cons_cls = "badge-emerald" if eh_consolidado else "badge-cyan"
    cards.append(
        f'<a class="logo-card omds{" is-active" if eh_consolidado else ""}" data-unit-id="CONSOLIDADO" '
        f'style="--om-accent:#0f3d3e;--om-rgb:15, 61, 62" '
        f'href="index.html" '
        f'aria-current="{"true" if eh_consolidado else "false"}" '
        f'title="Consolidado da Base de Apoio Logístico ({n_oms} OMDS · {fmt_int(tot_itens)} itens com saldo)">'
        f'<div class="logo-img-wrap">'
        f'<img src="{assets_base}logos/BaApLog.png" alt="Brasão da Ba Ap Log" '
        f'class="omds-crest-img" width="48" height="52" loading="lazy" onerror="this.style.display=\'none\'">'
        f'</div>'
        f'<div class="logo-card-sigla"><span>Consolidado</span></div>'
        f'<div class="logo-card-nome" title="Base de Apoio Logístico — Consolidado das 6 OMDS">Base de Apoio Logístico (6 OM)</div>'
        f'<div class="logo-card-badge {cons_cls}">{esc(cons_badge)}</div>'
        f'</a>'
    )

    for u in UNIDADES:
        tem = u["uasg"] in com_dados
        eh_atual = u["uasg"] == atual_uasg
        active_cls = " is-active" if eh_atual else ""
        uid = u.get("id", u["sigla"])
        mu_u = com_dados.get(u["uasg"]) if is_dict else None
        if mu_u:
            badge_txt = f"{fmt_short(mu_u['cap_total'])} • {mu_u['n_pregoes']} pregões"
            badge_cls = "badge-emerald" if eh_atual else "badge-cyan"
        elif tem:
            badge_txt = f"UASG {u['uasg']}"
            badge_cls = "badge-cyan"
        else:
            badge_txt = "⏳ Aguardando coleta"
            badge_cls = "badge-amber"

        inner = (
            f'<div class="logo-img-wrap">'
            f'<img src="{assets_base}logos/{esc(u["logo"])}" alt="Brasão de {esc(u["sigla"])}" '
            f'class="omds-crest-img" width="48" height="52" loading="lazy" onerror="this.style.display=\'none\'">'
            f'</div>'
            f'<div class="logo-card-sigla"><span>{esc(u["sigla"])}</span></div>'
            f'<div class="logo-card-nome" title="{esc(u["nome"])}">{esc(u["nome"])}</div>'
            f'<div class="logo-card-badge {badge_cls}">{esc(badge_txt)}</div>'
        )
        if tem:
            cards.append(
                f'<a class="logo-card omds{active_cls}" data-unit-id="{esc(uid)}" '
                f'style="--om-accent:{u["accent"]};--om-rgb:{u.get("rgb","56, 189, 248")}" '
                f'href="{pagina_da_unidade(u)}" '
                f'aria-current="{"true" if eh_atual else "false"}" '
                f'title="{esc(u["nome"])} (UASG {esc(u["uasg"])})">{inner}</a>')
        else:
            cards.append(
                f'<span class="logo-card omds omds-off" data-unit-id="{esc(uid)}" '
                f'style="--om-accent:{u["accent"]};--om-rgb:{u.get("rgb","56, 189, 248")}" '
                f'aria-current="false" '
                f'title="{esc(u["nome"])} — aguardando coleta">{inner}</span>')
    return "".join(cards)


# ---------------------------------------------------------------- utilidades
def num(v):
    """Converte célula em float de forma resiliente (aceita '1.234,56' e '10.52'); None se não numérico."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("R$", "").replace(" ", "").strip()
    if not s or s == AUSENTE:
        return None
    # Se contiver ambos ponto e vírgula: '1.234,56' (BR) ou '1,234.56' (US)
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif "." in s:
        # Se contiver múltiplos pontos, é separador de milhar: '1.234.567' -> '1234567'
        if s.count(".") > 1:
            s = s.replace(".", "")
        # Caso contrário, float() padrão interpreta '10.52' corretamente
    try:
        return float(s)
    except ValueError:
        return None


def data_br(v):
    """'dd/mm/aaaa' (ou datetime) → datetime; None se inválida."""
    if isinstance(v, datetime):
        return v
    try:
        return datetime.strptime(str(v).strip(), "%d/%m/%Y")
    except (ValueError, TypeError):
        return None


def fmt_brl(v) -> str:
    if v is None:
        return "—"
    s = f"{v:,.2f}".replace(",", "§").replace(".", ",").replace("§", ".")
    return f"R$ {s}"


def fmt_short(v) -> str:
    """R$ compacto para rótulos de barra (mi/mil)."""
    if v is None:
        return "—"
    if abs(v) >= 1_000_000:
        return f"R$ {v/1_000_000:.2f} mi".replace(".", ",")
    if abs(v) >= 1_000:
        return f"R$ {v/1_000:.0f} mil"
    return fmt_brl(v)


def fmt_int(v) -> str:
    return f"{int(v):,}".replace(",", ".")


def esc(s, limite=None) -> str:
    t = str(s or "").strip()
    if limite and len(t) > limite:
        t = t[: limite - 1] + "…"
    return html.escape(t, quote=True)


# ---------------------------------------------------------------- fonte de dados
def baixar_do_drive(file_id: str) -> io.BytesIO:
    url = f"https://drive.google.com/uc?export=download&id={file_id}"
    print(f"[INFO] Baixando consolidado do Drive ({file_id[:8]}…)")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    dados = urllib.request.urlopen(req, timeout=120).read()
    if not dados.startswith(b"PK"):
        # Arquivos grandes ganham página interstitial; tenta o confirm direto.
        req2 = urllib.request.Request(url + "&confirm=t", headers={"User-Agent": "Mozilla/5.0"})
        dados = urllib.request.urlopen(req2, timeout=120).read()
    if not dados.startswith(b"PK"):
        raise RuntimeError(
            "O download não devolveu um .xlsx — confira se o arquivo está "
            "compartilhado como 'Qualquer pessoa com o link' e se o ID está certo.")
    print(f"[INFO] {len(dados)/1024:.0f} KB baixados.")
    return io.BytesIO(dados)


def carregar_linhas(fobj) -> list[dict]:
    wb = load_workbook(fobj, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    linhas, cab = [], None
    for row in ws.iter_rows(values_only=True):
        if cab is None:
            cab = [str(c or "").strip() for c in row]
            continue
        linhas.append(dict(zip(cab, row)))
    wb.close()
    print(f"[INFO] {len(linhas)} linhas lidas do consolidado.")
    return linhas


# ---------------------------------------------------------------- ETL
def classificar_status(r: dict, hoje: datetime) -> str:
    """Bucket do status: vig | v30 | venc | semata | semdados."""
    s = str(r.get("Status_Ata") or "").strip()
    if s.startswith("Sem ata"):
        return "semata"
    if s == "Sem dados":
        return "semdados"
    if s == "Vencida":
        return "venc"
    if s.startswith("Vence em"):
        return "v30"
    if s.startswith("Vigente"):
        return "vig"
    # Sem coluna Status_Ata (planilha antiga): deriva das datas.
    if str(r.get("Nr Ata") or "").strip() in ("", AUSENTE):
        forn = str(r.get("Fornecedor") or "").strip()
        return "semdados" if forn in ("", AUSENTE) else "semata"
    fim = data_br(r.get("Fim Vig Ata"))
    if fim is None:
        return "vig"
    if fim < hoje:
        return "venc"
    if fim < hoje + timedelta(days=30):
        return "v30"
    return "vig"


def _normalizar_nome_om(texto: str) -> str:
    """Normaliza nomenclatura institucional proibida nas OMDS (REGRAS_BCMS)."""
    t = str(texto or "").strip()
    if not t:
        return ""
    t = re.sub(r"Base\s+de\s+Apoio\s+Log[íi]stico\s+do\s+Ex[ée]rcito", "Base de Apoio Logístico", t, flags=re.IGNORECASE)
    t = re.sub(r"BA\s+AP\s+LOG\s+EX", "Ba Ap Log", t, flags=re.IGNORECASE)
    return t


# Limites de adesão a ata de registro de preços (Lei 14.133/2021, art. 86,
# §§ 4º e 5º; Decreto 11.462/2023, art. 32, I e II).
LIMITE_ADESAO_ORGAO = 0.5   # cada órgão não participante: até 50% do registrado por item
TETO_ADESOES_GLOBAL = 2.0   # soma de todas as adesões: até o dobro do registrado por item


def limite_adesao_unidades(qhom: float) -> float:
    """Quanto do item o órgão não participante pode aderir, em unidades.

    Não se pede meia unidade: com quantidade homologada inteira o limite é o
    PISO de 50% (23 → 11; 38 → 19). Decisão do usuário em 15/12/2026, a partir
    do 160040 · 31/2026 (BCMS com 11/23, 19/38, 11/23). Quantidade fracionária
    (m², hora...) fica com os 50% exatos.
    """
    lim = LIMITE_ADESAO_ORGAO * (qhom or 0)
    if qhom and abs(qhom - round(qhom)) < 1e-9:
        return float(math.floor(lim + 1e-9))
    return lim


def _classificar_papel(tipo_uasg: str, ger: str, uasg_alvo: str) -> str:
    """Classifica o papel da OM no pregão: ger | part | carona."""
    t = str(tipo_uasg or "").strip().lower()
    if "carona" in t or "ades" in t or "nao_participante" in t or "não participante" in t or "nao participante" in t:
        return "carona"
    if "gerenciad" in t:
        return "ger"
    if "particip" in t:
        return "part"
    return "ger" if str(ger or "").strip().startswith(uasg_alvo) else "part"


# ------------------------------------------------ clones do extrator
# O robô às vezes gravou a compra de uma gerenciadora sob outra (a Fase 2 pegava
# a 1ª linha da busca sem conferir a UASG). Para reconhecer a compra usa-se o
# id interno do Contratos no link (/compras/<id>/itens/...), que é um por
# compra. O número do pregão (90001/2025) se repete legitimamente entre UASGs
# (13 números no consolidado de dez/2026) e NÃO serve para isso.
_RE_COMPRA = re.compile(r"/compras/(\d+)/")


def _compra_id(link) -> str:
    m = _RE_COMPRA.search(str(link or ""))
    return m.group(1) if m else ""


def _cod_uasg(txt) -> str:
    m = re.match(r"\s*(\d{6})", str(txt or ""))
    return m.group(1) if m else ""


def _ger_tela_por_compra(linhas: list[dict]) -> dict[str, set[str]]:
    """id da compra -> UASG(s) que a linha "Gerenciadora" dos itens mostra."""
    out: dict[str, set[str]] = {}
    for r in linhas:
        if str(r.get("Tipo UASG") or "").strip().lower().startswith("gerenciad"):
            cid, cod = _compra_id(r.get("Link_Item")), _cod_uasg(r.get("UASG"))
            if cid and cod:
                out.setdefault(cid, set()).add(cod)
    return out


def _clones(linhas: list[dict]) -> dict[tuple[str, str], str]:
    """(chave "ger · nº/ano", id da compra) gravados sob a gerenciadora errada -> chave dona.

    É clone só quando valem juntas:
      1. a mesma compra (id do link) aparece também sob outra chave;
      2. a linha "Gerenciadora" dos itens mostra a UASG dessa outra chave e não
         a gravada (e só uma das chaves bate com a tela).
    Pregões de mesmo número em UASGs diferentes têm id próprio e passam livres.
    """
    tela = _ger_tela_por_compra(linhas)
    chaves_por_compra: dict[str, dict[str, str]] = {}
    for r in linhas:
        ger = str(r.get("UASG_Gerenciadora") or "").strip()
        pregao = str(r.get("Pregão") or "").replace("_", "/").strip()
        cid = _compra_id(r.get("Link_Item"))
        if ger and pregao and cid:
            chaves_por_compra.setdefault(cid, {})[f"{ger} · {pregao}"] = ger
    out: dict[tuple[str, str], str] = {}
    for cid, chaves in chaves_por_compra.items():
        if len(chaves) < 2:
            continue
        donos = [k for k, g in chaves.items() if g in tela.get(cid, set())]
        if len(donos) != 1:
            continue   # sem dono claro: não mexe (o aviso "repetido" do SAG cobre)
        for k, g in chaves.items():
            if k != donos[0]:
                out[(k, cid)] = donos[0]
    return out


def remover_clones(linhas: list[dict], log=print) -> list[dict]:
    """Tira as linhas de compra gravada sob a gerenciadora errada (ver _clones)."""
    clones = _clones(linhas)
    if not clones:
        return linhas
    fica, removidas = [], {}
    for r in linhas:
        k = (f"{str(r.get('UASG_Gerenciadora') or '').strip()} · "
             f"{str(r.get('Pregão') or '').replace('_', '/').strip()}")
        par = (k, _compra_id(r.get("Link_Item")))
        if par in clones:
            removidas[par] = removidas.get(par, 0) + 1
        else:
            fica.append(r)
    for (k, cid), n in sorted(removidas.items()):
        log(f"[AVISO] {k}: {n} linhas ignoradas — a compra {cid} é de {clones[(k, cid)]} "
            f"(linha 'Gerenciadora' do Gestão de Atas); cópia gravada pelo robô.")
    return fica


def _chave_catalogo(ger: str, pregao: str) -> str:
    """Gera chave canônica 'uasg:num_sem_zero:ano' para lookup em catálogos."""
    ger_s = str(ger or "").strip()
    pr = str(pregao or "").strip()
    if "/" in pr:
        num_p, ano = pr.split("/", 1)
    else:
        num_p, ano = pr, "2026"
    num_clean = num_p.lstrip("0") or num_p
    return f"{ger_s}:{num_clean}:{ano}"


def _carregar_pncp_cache() -> dict[str, dict]:
    """Carrega cache do PNCP com processo, situação, datas, valores e links."""
    caminhos = [
        os.path.join(DATA, "pncp_cache.json"),
        os.path.join(BASE, "..", "Requisicoes-Empenho-BCMS", "dados", "pncp_cache.json"),
    ]
    for p in caminhos:
        if os.path.isfile(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                idx = {}
                for item in raw.get("pregoes", []):
                    ugg = str(item.get("ugg") or "").strip()
                    num_p = str(item.get("numero") or "").strip().lstrip("0") or str(item.get("numero") or "").strip()
                    ano = str(item.get("ano") or "").strip()
                    if not (ugg and num_p and ano):
                        continue
                    k = f"{ugg}:{num_p}:{ano}"
                    idx[k] = item
                return idx
            except Exception:
                pass
    return {}


_CATALOGO_PNCP = _carregar_pncp_cache()

# Homologado do pregão inteiro (todas as atas), por chave "ger · nº/ano".
# Preenchido em main() pela API do Compras.gov.br (ver homologado_arp.py).
_HOMOLOGADO_ARP: dict[str, dict] = {}


def _pregoes_carona(linhas: list[dict]) -> dict:
    """Pregões em que alguma OMDS é carona: chave -> (ger, nº/ano, 1º início de vigência)."""
    uasgs = {u["uasg"] for u in UNIDADES}
    saida: dict = {}
    for r in linhas:
        u_raw = str(r.get("UASG") or "").strip()
        u_cod = u_raw.split(" - ", 1)[0].strip() if " - " in u_raw else u_raw[:6].strip()
        if u_cod not in uasgs:
            continue
        ger = str(r.get("UASG_Gerenciadora") or "").strip()
        pregao = str(r.get("Pregão") or "").replace("_", "/").strip()
        if not (ger and "/" in pregao):
            continue
        if _classificar_papel(str(r.get("Tipo UASG") or ""), ger, u_cod) != "carona":
            continue
        ini = data_br(r.get("Início Vig Ata"))
        if not ini:
            continue
        chave = f"{ger} · {pregao}"
        atual = saida.get(chave)
        if atual is None or ini.date() < atual[2]:
            saida[chave] = (ger, pregao, ini.date())
    return saida


def _homologado_do_pregao(chave: str, pncp_raw: dict | None) -> tuple[float | None, str]:
    """(valor, fonte) do homologado do pregão inteiro: API das atas, senão PNCP."""
    arp = _HOMOLOGADO_ARP.get(chave)
    if arp and arp.get("valor"):
        quando = str(arp.get("consultado_em") or "")
        quando = "/".join(reversed(quando.split("-"))) if quando else ""
        partes = [f"{arp.get('fonte', 'Compras.gov.br')}, consultado em {quando}"]
        if arp.get("valor_pncp"):
            partes.append(f"PNCP: {fmt_brl(arp['valor_pncp'])}")
        partes.append(f"soma das atas: {fmt_brl(arp.get('valor_atas', arp['valor']))} "
                      f"({arp.get('n_atas', 0)} ata(s), {arp.get('n_itens', 0)} itens)")
        if homologado_arp.diverge(arp):
            partes.append("ATENÇÃO: atas e PNCP divergem; o painel mostra o PNCP")
        return float(arp["valor"]), " · ".join(partes)
    vh = num((pncp_raw or {}).get("valor_homologado"))
    if vh:
        return float(vh), "PNCP (cache local)"
    return None, ""


def _extrair_contexto_global(linhas: list[dict]) -> tuple[dict[str, str], dict[str, dict]]:
    """Extrai nomes de UASGs gerenciadoras e mapa de participação na rede."""
    ger_nomes: dict[str, str] = {u["uasg"]: u["nome"] for u in UNIDADES}
    rede_pregoes: dict[str, dict] = {}
    for r in linhas:
        u_raw = str(r.get("UASG") or "").strip()
        tipo = str(r.get("Tipo UASG") or "").strip()
        ger = str(r.get("UASG_Gerenciadora") or "").strip()
        pregao = str(r.get("Pregão") or "").replace("_", "/").strip()
        u_cod = u_raw.split(" - ", 1)[0].strip() if " - " in u_raw else u_raw[:6].strip()
        if tipo == "Gerenciadora" and ger and ger not in ger_nomes and " - " in u_raw:
            nome_part = _normalizar_nome_om(u_raw.split(" - ", 1)[1].strip())
            if nome_part:
                ger_nomes[ger] = nome_part
        if ger and pregao:
            key = f"{ger} · {pregao}"
            rec = rede_pregoes.setdefault(key, {"part": set(), "carona": set(), "ger": set()})
            papel = _classificar_papel(tipo, ger, u_cod)
            if u_cod:
                rec[papel].add(u_cod)
    return ger_nomes, rede_pregoes


def etl(linhas: list[dict], contexto_global=None, uasgs=None, incluir_rede_omds: bool = True) -> dict:
    hoje = datetime.now()
    if contexto_global is None:
        ger_nomes, rede_pregoes = _extrair_contexto_global(linhas)
    else:
        ger_nomes, rede_pregoes = contexto_global
    if uasgs is None:
        uasgs_set = {UASG_ALVO}
    elif isinstance(uasgs, str):
        uasgs_set = {uasgs}
    else:
        uasgs_set = set(uasgs)
    multi_om = len(uasgs_set) > 1
    # ⚠️ Compensação de bug do extrator: "Qtd Homologada" vinha do site como
    # "100.0000" (ponto decimal, 4 casas) e o robô fazia .replace(".","") →
    # inflava o valor em ×10000. Detecta a corrupção no NÍVEL DO ARQUIVO (quase
    # todos múltiplos de 10000) para recuperar com segurança e se AUTO-CURAR
    # numa coleta futura já corrigida (aí a proporção cai e nada é dividido).
    _qh = [num(r.get("Qtd Homologada")) for r in linhas]
    _qh = [q for q in _qh if q and q > 0]
    qhom_x10000 = bool(_qh) and sum(1 for q in _qh if q % 10000 == 0) / len(_qh) > 0.95
    itens = []          # linhas da(s) UASG(s) alvo com saldo calculável
    datas_coleta = []
    for r in linhas:
        u_raw = str(r.get("UASG") or "").strip()
        u_cod = _cod_uasg(u_raw)
        if not u_cod or u_cod not in uasgs_set:
            continue
        d = data_br(r.get("Data_Coleta"))
        if d:
            datas_coleta.append(d)
        saldo, vu = num(r.get("Qtd. Saldo")), num(r.get("Val. Unitário"))
        # Auto-correção de anomalia de extração (Item 1 de 90010/2024 - Locação de ônibus):
        # Valor unitário digitado/extraído no consolidado como 10520 em vez de 10.52 (sem separador decimal)
        if vu is not None and vu == 10520 and ("90010" in str(r.get("Pregão") or "") or "ônibus" in str(r.get("Descrição detalhada") or "").lower()):
            vu = 10.52
        # Ata por MAIOR DESCONTO registra o item a R$ 1,00; o preço real é o líquido
        # do PNCP (Val_Unitario_Liquido, robo/pncp_desconto.py). Capacidade e total
        # usam o líquido; o valor da ata fica em "vuata" para exibição.
        vuata = vu
        pdesc = num(r.get("Percentual_Desconto"))
        crit = str(r.get("Criterio_Julgamento") or "").strip()
        if crit == "nan":
            crit = ""
        liq = num(r.get("Val_Unitario_Liquido"))
        if liq is not None and liq > 0 and crit == "Maior desconto":
            vu = liq
        cap = round(saldo * vu, 2) if (saldo is not None and vu is not None) else None
        # Qtd Homologada corrigida (÷10000 se a coluna estiver corrompida) e
        # Valor Total recalculado dela × valor unitário (a coluna do arquivo tem
        # o mesmo ×10000). Só afeta essas duas colunas — saldo/vu/capacidade não.
        qhom = num(r.get("Qtd Homologada"))
        if qhom is not None and qhom_x10000:
            qhom = qhom / 10000
        vtot = (round(qhom * vu, 2) if (qhom is not None and vu is not None)
                else num(r.get("Valor_Total_Homologado")))
        pregao = str(r.get("Pregão") or "").replace("_", "/")
        ger = str(r.get("UASG_Gerenciadora") or "")
        tipo_uasg = str(r.get("Tipo UASG") or "").strip()
        papel = _classificar_papel(tipo_uasg, ger, u_cod)
        om_sigla = NOME_POR_UASG.get(u_cod, u_cod) if multi_om else ""
        itens.append({
            "om_uasg": u_cod,
            "om_sigla": om_sigla,
            "pregao": pregao,
            "ger": ger,
            "key": f"{ger} · {pregao}",   # identifica o pregão de forma única (ger+nº)
            "tipo_uasg": tipo_uasg,
            "papel": papel,
            "origem": str(r.get("Origem_Dados") or "").strip(),
            "ugg": str(r.get("UGG") or "").strip(),
            "nr": r.get("Nr Item"),
            "desc": str(r.get("Descrição detalhada") or ""),
            "forn": str(r.get("Fornecedor") or ""),
            "cat": str(r.get("Categoria_Geral") or "").strip() or "Sem categoria",
            "nd": str(r.get("ND_Sugerida") or "").strip() or "—",
            "sub": str(r.get("Subitem_Sugerido") or "").strip(),
            "tipo": str(r.get("Catalogo_Tipo") or "").strip() or "—",
            "fim": data_br(r.get("Fim Vig Ata")),
            "st": classificar_status(r, hoje),
            "saldo": saldo, "vu": vu, "cap": cap,
            "vuata": vuata, "pdesc": pdesc, "crit": crit,
            "link": str(r.get("Link_Item") or ""),
            # campos extras usados só no detalhamento (modal ao clicar)
            "nrata": str(r.get("Nr Ata") or "").strip(),
            "catmat": str(r.get("CATMAT_CATSER_Nome") or "").strip(),
            "cod": str(r.get("CATMAT_CATSER_Codigo") or "").strip(),
            "conf": str(r.get("Confianca_ND") or "").strip(),
            "ini": data_br(r.get("Início Vig Ata")),
            "vtot": vtot,
            "qhom": qhom,
            "qaut": num(r.get("Qtd. Autorizada")),
            "stlabel": str(r.get("Status_Ata") or "").strip(),
        })

    ativos = [i for i in itens if i["st"] in ("vig", "v30") and (i["cap"] or 0) > 0]
    cap_vig = sum(i["cap"] for i in ativos if i["st"] == "vig")
    cap_v30 = sum(i["cap"] for i in ativos if i["st"] == "v30")
    cap_venc = sum(i["cap"] or 0 for i in itens if i["st"] == "venc" and (i["cap"] or 0) > 0)

    por_cat, por_pregao = {}, {}
    for i in ativos:
        por_cat[i["cat"]] = por_cat.get(i["cat"], 0) + i["cap"]
        chave = f"{i['ger']} · {i['pregao']}"
        por_pregao[chave] = por_pregao.get(chave, 0) + i["cap"]

    # Opções dos filtros, ordenadas por capacidade (as maiores primeiro), com
    # o valor e a contagem em cada opção — o usuário escolhe já vendo o peso.
    def opcoes(chave, rotulo=None):
        agg = {}
        for i in ativos:
            a = agg.setdefault(i[chave], {"cap": 0, "n": 0,
                                          "lab": rotulo(i) if rotulo else i[chave]})
            a["cap"] += i["cap"]
            a["n"] += 1
        return sorted(agg.items(), key=lambda x: -x[1]["cap"])

    # Vencimentos ≤60 dias, agrupados por pregão+data.
    venc60 = {}
    for i in ativos:
        if i["fim"] and i["fim"] < hoje + timedelta(days=60):
            k = (i["fim"], i["pregao"], i["ger"])
            v = venc60.setdefault(k, {"cap": 0, "n": 0})
            v["cap"] += i["cap"]
            v["n"] += 1

    # PLANEJAMENTO: pregões cujas atas ainda VALEM (vigentes ou vencendo ≤30d),
    # para o setor programar novas licitações antes de expirarem. Agrupa por
    # pregão (ger · nº); o "objeto" é derivado das categorias dos itens (a coluna
    # Objeto do consolidado é só "x"). Atas JÁ VENCIDAS ficam de fora — não há o
    # que planejar nelas, já expiraram.
    _PAPEL_PRIOR = {"ger": 3, "part": 2, "carona": 1}
    planej = {}
    for i in itens:
        # só atas com data de fim e que AINDA não venceram (pela data real, não
        # pelo Status_Ata que o robô congelou na coleta — entre a coleta e a
        # geração alguma pode ter expirado). Vencidas ficam totalmente de fora.
        if i["st"] not in ("vig", "v30", "venc") or not i["fim"]:
            continue
        if i["fim"].date() < hoje.date():
            continue
        p = planej.get(i["key"])
        if p is None:
            p = planej[i["key"]] = {"key": i["key"], "ger": i["ger"], "pregao": i["pregao"],
                                    "papel": i["papel"],
                                    "fim": i["fim"], "cap": 0.0, "n": 0, "cats": {}, "forns": set()}
        elif _PAPEL_PRIOR.get(i["papel"], 0) > _PAPEL_PRIOR.get(p["papel"], 0):
            p["papel"] = i["papel"]
        if i["fim"] < p["fim"]:
            p["fim"] = i["fim"]          # o vencimento mais próximo do pregão
        c = i["cap"] if isinstance(i["cap"], (int, float)) else 0
        p["cap"] += c
        p["n"] += 1
        # objeto = categorias por CONTAGEM de itens (sempre disponível, mesmo
        # quando a ata já foi 100% consumida — que é justo a que mais urge renovar)
        p["cats"][i["cat"]] = p["cats"].get(i["cat"], 0) + 1
        if str(i["forn"]).strip() not in ("", AUSENTE):
            p["forns"].add(i["forn"])
    planejamento = sorted(planej.values(), key=lambda p: p["fim"])

    # PREENCHIMENTO SAG:
    # Agrega todos os pregões mapeados da OM, separando estritamente:
    # - Gerenciador (Tipo UASG == Gerenciadora): Total homologado global do pregão.
    # - Participante (Tipo UASG == Participante): Cota autorizada na IRP da OM (Qtd Aut × VU).
    # - Adesão / Carona (Tipo UASG == Carona): Cota aderida pela OM em ata de outra UASG (Qtd Aut × VU).
    # O mesmo item do Gestão de Atas (mesmo Link_Item) às vezes vem no
    # consolidado sob duas gerenciadoras diferentes (erro de atribuição do
    # extrator). Para não contar o valor em dobro no SAG, cada link é somado
    # num só pregão; nos demais o item fica marcado como duplicado e fora das
    # somas.
    # Dono do item: o pregão cuja gerenciadora é a UASG que a linha
    # "Gerenciadora" do próprio item mostra no Gestão de Atas (mesmo id de
    # compra do link). Sem essa linha, ou se ela não bate com nenhum, o
    # primeiro. (remover_clones já tira os casos confirmados; isto é a segunda
    # barreira.)
    ger_tela = _ger_tela_por_compra(linhas)
    cand_link: dict[str, list] = {}
    for i in sorted(itens, key=lambda x: (x["key"], str(x["nr"]))):
        ln = str(i.get("link") or "").strip()
        if ln.startswith("http") and i["key"] not in [c["key"] for c in cand_link.get(ln, [])]:
            cand_link.setdefault(ln, []).append(i)
    dono_link: dict[str, str] = {}
    for ln, cands in cand_link.items():
        tela = ger_tela.get(_compra_id(ln), set())
        dono_link[ln] = next((c["key"] for c in cands if c["ger"].strip() in tela), cands[0]["key"])

    sag_map = {}
    for i in itens:
        k = f"{i['om_uasg']}|{i['key']}" if multi_om else i["key"]
        p = sag_map.get(k)
        if p is None:
            ano = i["pregao"].split("/")[-1] if "/" in i["pregao"] else ""
            p = sag_map[k] = {
                "key": i["key"],
                "sag_key": k,
                "om_uasg": i["om_uasg"],
                "om_sigla": i["om_sigla"],
                "ger": i["ger"],
                "pregao": i["pregao"],
                "papel": i["papel"],
                "ano": ano,
                "itens": {},
                "cats": {},
                "catmats": {},
                "nds": set(),
                "subitens": set(),
                "tipos": set(),
                "origens": set(),
                "atas": set(),
                "forns": set(),
                "forns_val": {},
                "ini": i.get("ini"),
                "fim": i["fim"],
                "fim_min": i["fim"],
                "st": i["st"],
                "link": i.get("link", ""),
            }
        elif _PAPEL_PRIOR.get(i["papel"], 0) > _PAPEL_PRIOR.get(p["papel"], 0):
            p["papel"] = i["papel"]
        nr = i["nr"]
        if nr not in p["itens"]:
            vtot = i["vtot"] or 0.0
            vu = i["vu"] or 0.0
            qaut = i["qaut"] or 0
            cota = round(qaut * vu, 2)
            saldo_val = i["saldo"] or 0
            cap_val = i["cap"] or 0.0
            qhom_i = i["qhom"] or 0
            lim_q = limite_adesao_unidades(qhom_i)
            p["itens"][nr] = {
                "vtot": vtot,
                # Valor limite da adesão do órgão não participante (Dec.
                # 11.462/2023, art. 32, I): 50% do quantitativo registrado de
                # cada item, em unidades inteiras (piso), × valor unitário.
                "lim_om": round(lim_q * vu, 2),
                # Disponível para mais adesão: o que ainda cabe pedir no item.
                "mais_om": round(max(0.0, lim_q - qaut) * vu, 2),
                "cota": cota,
                "vu": vu,
                "qaut": qaut,
                "qhom": i["qhom"] or 0,
                "saldo": saldo_val,
                "cap": cap_val,
                "st": i["st"],
                "dup_em": "",
            }
            dono = dono_link.get(str(i.get("link") or "").strip())
            if dono and dono != i["key"]:
                p["itens"][nr]["dup_em"] = dono
            forn_nome = str(i["forn"] or "").strip()
            if forn_nome and forn_nome != AUSENTE:
                p["forns"].add(forn_nome)
                fv = p["forns_val"].setdefault(forn_nome, {"n": 0, "cota": 0.0, "vtot": 0.0, "saldo": 0.0})
                fv["n"] += 1
                fv["cota"] += cota
                fv["vtot"] += vtot
                if i["st"] in ("vig", "v30"):
                    fv["saldo"] += cap_val
        p["cats"][i["cat"]] = p["cats"].get(i["cat"], 0) + 1
        if i.get("catmat"):
            p["catmats"][i["catmat"]] = p["catmats"].get(i["catmat"], 0) + 1
        if i.get("nd") and i["nd"] not in ("—", AUSENTE):
            p["nds"].add(i["nd"])
        if i.get("sub") and i["sub"] not in ("—", AUSENTE):
            p["subitens"].add(i["sub"])
        if i.get("tipo") and i["tipo"] not in ("—", AUSENTE):
            p["tipos"].add(i["tipo"])
        if i.get("origem"):
            p["origens"].add(i["origem"])
        if i.get("nrata") and i["nrata"] != AUSENTE:
            p["atas"].add(i["nrata"])
        if not p["link"] and str(i.get("link") or "").startswith("http"):
            p["link"] = i["link"]
        if i.get("ini"):
            if p["ini"] is None or i["ini"] < p["ini"]:
                p["ini"] = i["ini"]
        if i["fim"]:
            if p["fim"] is None or i["fim"] > p["fim"]:
                p["fim"] = i["fim"]
            if p["fim_min"] is None or i["fim"] < p["fim_min"]:
                p["fim_min"] = i["fim"]
        if i["st"] == "vig" or (i["st"] == "v30" and p["st"] != "vig"):
            p["st"] = i["st"]

    sag_gerenciados = []
    sag_participados = []
    sag_caronas = []
    pregoes_meta = {}
    _PAPEL_LABEL = {
        "ger": "Gerenciador",
        "part": "Participante",
        "carona": "Adesão / Carona",
    }

    # Pregões que repetem itens contados em outro pregão (e o inverso), para o aviso.
    repetidos_em: dict[str, set] = {}
    for p in sag_map.values():
        for it in p["itens"].values():
            if it["dup_em"]:
                repetidos_em.setdefault(p["key"], set()).add(it["dup_em"])
                repetidos_em.setdefault(it["dup_em"], set()).add(p["key"])

    for p in sag_map.values():
        contados = [it for it in p["itens"].values() if not it["dup_em"]]
        p["n_dup"] = len(p["itens"]) - len(contados)
        p["repetido_em"] = sorted(repetidos_em.get(p["key"], ()))
        valor_homologado = round(sum(it["vtot"] for it in contados), 2)
        cota_om = round(sum(it["cota"] for it in contados), 2)
        cap_ativa = round(sum(it["cap"] for it in contados if it["st"] in ("vig", "v30")), 2)
        cap_vencida = round(sum(it["cap"] for it in contados if it["st"] == "venc"), 2)
        n_itens_ativos = sum(1 for it in p["itens"].values() if it["st"] in ("vig", "v30") and it["saldo"] > 0)
        n_itens_zerados = sum(1 for it in p["itens"].values() if it["st"] in ("vig", "v30") and it["saldo"] <= 0)
        n_itens_vencidos = sum(1 for it in p["itens"].values() if it["st"] == "venc")

        limite_adesao_om = round(sum(it["lim_om"] for it in contados), 2)
        mais_adesao_om = round(sum(it["mais_om"] for it in contados), 2)
        # "Saldo p/ empenho zerado": toda a cota aderida/autorizada pela OM já
        # foi empenhada (Qtd. Saldo <= 0 em todos os itens aderidos, com cota > 0).
        p["saldo_zerado"] = (
            bool(contados)
            and cota_om > 0
            and all((it["saldo"] or 0) <= 1e-6 for it in contados)
        )
        # "Limite 50% aderido": a OM já solicitou o limite legal de 50% em todos
        # os itens aderidos (Dec. 11.462/2023, art. 32, I — não cabe nova adesão
        # nesses itens, mas ainda pode existir saldo livre para empenho). O limite
        # é o máximo inteiro (ver limite_adesao_unidades): 11 de 23 já atinge.
        p["limite_50_atingido"] = bool(contados) and all(
            (it["qhom"] or 0) > 0 and (it["qaut"] or 0) >= limite_adesao_unidades(it["qhom"]) - 1e-6
            for it in contados)
        p["esgotado"] = p["saldo_zerado"]

        p["valor_homologado"] = valor_homologado
        p["cota_om"] = cota_om
        p["cap_ativa"] = cap_ativa
        p["limite_adesao_om"] = limite_adesao_om
        p["mais_adesao_om"] = mais_adesao_om

        if p["papel"] == "ger":
            p["valor"] = valor_homologado
            sag_gerenciados.append(p)
        elif p["papel"] == "carona":
            p["valor"] = cota_om
            sag_caronas.append(p)
        else:
            p["valor"] = cota_om
            sag_participados.append(p)

        cat_key = _chave_catalogo(p["ger"], p["pregao"])
        pncp_raw = _CATALOGO_PNCP.get(cat_key)
        pncp_meta = None
        if pncp_raw:
            ve = num(pncp_raw.get("valor_estimado")) or 0.0
            vh = num(pncp_raw.get("valor_homologado")) or 0.0
            desagio_pct = round(((ve - vh) / ve) * 100, 2) if (ve > 0 and vh > 0 and ve >= vh) else None
            pncp_meta = {
                "processo": str(pncp_raw.get("processo") or ""),
                "situacao": str(pncp_raw.get("situacao") or ""),
                "srp": bool(pncp_raw.get("srp")),
                "valor_estimado": round(ve, 2),
                "valor_homologado": round(vh, 2),
                "desagio_pct": desagio_pct,
                "data_publicacao": str(pncp_raw.get("data_publicacao") or ""),
                "data_abertura": str(pncp_raw.get("data_abertura") or ""),
                "data_encerramento": str(pncp_raw.get("data_encerramento") or ""),
                "link_pncp": str(pncp_raw.get("link_pncp") or ""),
                "link_origem": str(pncp_raw.get("link_origem") or ""),
            }

        hom_pregao, hom_pregao_fonte = (_homologado_do_pregao(p["key"], pncp_raw)
                                        if p["papel"] == "carona" else (None, ""))
        p["hom_pregao"], p["hom_pregao_fonte"] = hom_pregao, hom_pregao_fonte
        p["hom_diverge"] = homologado_arp.diverge(_HOMOLOGADO_ARP.get(p["key"]) or {})
        arp_info = _HOMOLOGADO_ARP.get(p["key"]) or {}
        p["n_itens_pregao"] = int(arp_info.get("n_itens") or 0) if hom_pregao and arp_info.get("valor") else 0

        curto, detalhe = _objeto_sag(p)
        obj_pncp = _normalizar_nome_om(str((pncp_raw or {}).get("objeto") or "").strip())
        objeto_completo = _normalizar_nome_om(obj_pncp if len(obj_pncp) > len(detalhe) else (detalhe or obj_pncp or curto))

        ger_s = str(p["ger"]).strip()
        omd = OM_POR_UASG.get(ger_s)
        ger_sigla = omd["sigla"] if omd else ""
        ger_nome = (omd["nome"] if omd
                    else ger_nomes.get(ger_s) or _normalizar_nome_om(str((pncp_raw or {}).get("om_nome") or "")))

        rede_raw = rede_pregoes.get(p["key"], {"part": set(), "carona": set()})
        if incluir_rede_omds:
            omds_part = [OM_POR_UASG[u]["sigla"] for u in sorted(rede_raw["part"]) if u in OM_POR_UASG and u not in uasgs_set]
            omds_carona = [OM_POR_UASG[u]["sigla"] for u in sorted(rede_raw["carona"]) if u in OM_POR_UASG and u not in uasgs_set]
        else:
            omds_part = []
            omds_carona = []

        forns_lista = [
            {
                "nome": fn,
                "n": fv["n"],
                "cota": round(fv["cota"], 2),
                "vtot": round(fv["vtot"], 2),
                "saldo": round(fv["saldo"], 2),
            }
            for fn, fv in sorted(p["forns_val"].items(), key=lambda x: -(x[1]["cota"] or x[1]["vtot"]))
        ]

        pregoes_meta[p["key"]] = {
            "key": p["key"],
            "pregao": p["pregao"],
            "ano": p["ano"],
            "ger": ger_s,
            "ger_sigla": ger_sigla,
            "ger_nome": ger_nome,
            "papel": p["papel"],
            "papel_label": _PAPEL_LABEL.get(p["papel"], "Participante"),
            "objeto_curto": curto,
            "objeto_completo": objeto_completo,
            "atas": sorted(p["atas"]),
            "origens": sorted(p["origens"]),
            "tipos": sorted(p["tipos"]),
            "categorias": [c[0] for c in sorted(p["cats"].items(), key=lambda x: -x[1])],
            "nds": sorted(p["nds"]),
            "subitens": sorted(p["subitens"]),
            "ini": p["ini"].strftime("%d/%m/%Y") if p["ini"] else "—",
            "fim": p["fim"].strftime("%d/%m/%Y") if p["fim"] else "—",
            "fim_min": p["fim_min"].strftime("%d/%m/%Y") if p["fim_min"] else "—",
            "fim_ts": int(p["fim"].timestamp()) if p["fim"] else 0,
            "st": p["st"],
            "st_label": _ST_LABEL.get(p["st"], p["st"]),
            "n_itens": len(p["itens"]),
            "n_itens_ativos": n_itens_ativos,
            "n_itens_zerados": n_itens_zerados,
            "n_itens_vencidos": n_itens_vencidos,
            "valor_sag": round(p["valor"], 2),
            "valor_homologado": valor_homologado,
            "cota_om": cota_om,
            "cap_ativa": cap_ativa,
            "cap_vencida": cap_vencida,
            # Adesão (carona), sobre os itens aderidos pela OM:
            # limite da OM = 50% do registrado (art. 32, I); teto global de todas
            # as adesões = dobro do registrado (art. 32, II).
            "limite_adesao_om": limite_adesao_om,
            "mais_adesao_om": mais_adesao_om,
            "teto_adesao_global": round(TETO_ADESOES_GLOBAL * valor_homologado, 2),
            "n_itens_dup": p["n_dup"],
            "esgotado": p["saldo_zerado"],
            "saldo_zerado": p["saldo_zerado"],
            "limite_50_atingido": p["limite_50_atingido"],
            "hom_pregao": hom_pregao,
            "hom_pregao_fonte": hom_pregao_fonte,
            "hom_diverge": p["hom_diverge"],
            "n_itens_pregao": p["n_itens_pregao"],
            "repetido_em": p["repetido_em"],
            "fornecedores": forns_lista,
            "rede": {
                "n_part": len(rede_raw["part"]) if incluir_rede_omds else 0,
                "n_carona": len(rede_raw["carona"]) if incluir_rede_omds else 0,
                "omds_part": omds_part,
                "omds_carona": omds_carona,
            },
            "pncp": pncp_meta,
            "link_item_exemplo": p["link"],
        }

    sag_gerenciados.sort(key=lambda p: (p["ano"], p["valor"]), reverse=True)
    sag_participados.sort(key=lambda p: (p["ano"], p["valor"]), reverse=True)
    sag_caronas.sort(key=lambda p: (p["ano"], p["valor"]), reverse=True)

    tot_sag_ger = round(sum(p["valor"] for p in sag_gerenciados), 2)
    tot_sag_part = round(sum(p["valor"] for p in sag_participados), 2)
    tot_sag_carona = round(sum(p["valor"] for p in sag_caronas), 2)
    tot_carona_hom = round(sum(p["valor_homologado"] for p in sag_caronas), 2)
    tot_carona_hom_pregao = round(sum(p["hom_pregao"] or 0 for p in sag_caronas), 2)
    n_carona_sem_hom = sum(1 for p in sag_caronas if not p["hom_pregao"])
    tot_carona_lim = round(sum(p["limite_adesao_om"] for p in sag_caronas), 2)
    tot_carona_mais = round(sum(p["mais_adesao_om"] for p in sag_caronas), 2)
    tot_carona_saldo = round(sum(p["cap_ativa"] for p in sag_caronas), 2)
    tot_sag_geral = round(tot_sag_ger + tot_sag_part + tot_sag_carona, 2)

    return {
        "hoje": hoje,
        "posicao": max(datas_coleta).strftime("%d/%m/%Y") if datas_coleta else hoje.strftime("%d/%m/%Y"),
        "itens": itens, "ativos": ativos,
        "cap_total": cap_vig + cap_v30, "cap_vig": cap_vig, "cap_v30": cap_v30,
        "cap_venc": cap_venc,
        "n_itens": len(ativos),
        "n_pregoes": len({(i["ger"], i["pregao"]) for i in ativos}),
        "por_cat": sorted(por_cat.items(), key=lambda x: -x[1])[:12],
        "por_pregao": sorted(por_pregao.items(), key=lambda x: -x[1])[:12],
        "venc60": sorted(venc60.items())[:12],
        "op_cat": opcoes("cat"),
        "op_nd": opcoes("nd", lambda i: (f"{i['nd']} · {i['sub'].split(' - ', 1)[-1].title()}"
                                         if i["sub"] else i["nd"])),
        "op_pregao": opcoes("key"),   # valor = "ger · nº" (pregão preciso, com a UASG)
        "op_tipo": opcoes("tipo"),
        "op_om": opcoes("om_sigla") if multi_om else [],
        "multi_om": multi_om,
        # Fornecedor (empresa): valor = string completa "CNPJ - NOME" (dá pra
        # buscar por CNPJ ou nome). Descarta ausentes.
        "op_forn": [o for o in opcoes("forn")
                    if str(o[0]).strip() not in ("", AUSENTE)],
        "planejamento": planejamento,
        "sag_gerenciados": sag_gerenciados,
        "sag_participados": sag_participados,
        "sag_caronas": sag_caronas,
        "tot_sag_ger": tot_sag_ger,
        "tot_sag_part": tot_sag_part,
        "tot_sag_carona": tot_sag_carona,
        "tot_carona_hom": tot_carona_hom,
        "tot_carona_hom_pregao": tot_carona_hom_pregao,
        "n_carona_sem_hom": n_carona_sem_hom,
        "tot_carona_lim": tot_carona_lim,
        "tot_carona_mais": tot_carona_mais,
        "tot_carona_saldo": tot_carona_saldo,
        "tot_sag_geral": tot_sag_geral,
        "n_sag_ger": len(sag_gerenciados),
        "n_sag_part": len(sag_participados),
        "n_sag_carona": len(sag_caronas),
        "n_sag_total": len(sag_gerenciados) + len(sag_participados) + len(sag_caronas),
        "ger_nomes": ger_nomes,
        "pregoes_meta": pregoes_meta,
    }


# ---------------------------------------------------------------- histórico
def atualizar_historico(m: dict, arquivo: str = "history.json") -> list[dict]:
    os.makedirs(DATA, exist_ok=True)
    caminho = os.path.join(DATA, arquivo)
    hist = []
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                hist = json.load(f)
        except (json.JSONDecodeError, OSError):
            hist = []
    chave = m["posicao"]  # 1 snapshot por posição de coleta
    hist = [h for h in hist if h.get("posicao") != chave]
    hist.append({"posicao": chave, "cap_total": round(m["cap_total"], 2),
                 "cap_v30": round(m["cap_v30"], 2), "itens": m["n_itens"]})
    hist.sort(key=lambda h: data_br(h.get("posicao")) or datetime.min)
    hist = hist[-120:]
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(hist, f, ensure_ascii=False, indent=1)
    return hist


def sparkline(hist: list[dict]) -> str:
    if len(hist) < 2:
        pos_atual = hist[0]["posicao"] if hist else "Posição atual"
        val_atual = fmt_short(hist[0]["cap_total"]) if hist else "—"
        return (
            '<div class="spark-empty-state">'
            '<svg viewBox="0 0 560 120" role="img" aria-label="Evolução da capacidade" style="width:100%;height:auto;max-height:140px;display:block;overflow:visible">'
            '<defs><linearGradient id="gradSparkEmpty" x1="0" y1="0" x2="0" y2="1">'
            '<stop offset="0%" stop-color="var(--grafico-linha, var(--bcms-pri))" stop-opacity="0.32"/>'
            '<stop offset="100%" stop-color="var(--grafico-linha, var(--bcms-pri))" stop-opacity="0.02"/>'
            '</linearGradient></defs>'
            '<line x1="16" y1="25" x2="544" y2="25" stroke="var(--bcms-linha)" stroke-opacity="0.7" stroke-dasharray="4 4"/>'
            '<line x1="16" y1="60" x2="544" y2="60" stroke="var(--bcms-linha)" stroke-opacity="0.7" stroke-dasharray="4 4"/>'
            '<line x1="16" y1="95" x2="544" y2="95" stroke="var(--bcms-linha)" stroke-width="1"/>'
            '<path d="M 16 60 L 544 60 L 544 95 L 16 95 Z" fill="url(#gradSparkEmpty)"/>'
            '<line x1="16" y1="60" x2="544" y2="60" stroke="var(--grafico-linha, var(--bcms-pri))" stroke-width="2.5" stroke-dasharray="6 4"/>'
            '<circle cx="280" cy="60" r="6" fill="var(--grafico-ponto-atual, var(--bcms-destaque))" stroke="var(--bcms-superficie)" stroke-width="2" class="chart-point"/>'
            '</svg>'
            f'<div class="spark-leg"><span> Ponto inicial: <strong>{esc(pos_atual)} ({esc(val_atual)})</strong></span>'
            '<span>A curva histórica acumula a partir da 2ª coleta</span></div></div>'
        )
    vals = [h["cap_total"] for h in hist]
    vmin, vmax = min(vals), max(vals)
    faixa = (vmax - vmin) or 1
    W, H = 560, 120
    pts = []
    coords = []
    for i, v in enumerate(vals):
        x = 16 + i * (W - 32) / (len(vals) - 1)
        y = H - 20 - (v - vmin) / faixa * (H - 42)
        pts.append(f"{x:.1f},{y:.1f}")
        coords.append((x, y, hist[i]["posicao"], v))
    area_d = f"M {coords[0][0]:.1f} {H-16} L " + " L ".join(pts) + f" L {coords[-1][0]:.1f} {H-16} Z"
    ultimo_idx = len(coords) - 1
    circles = "".join(
        f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{"5.5" if idx == ultimo_idx else "4.2"}" '
        f'fill="{"var(--grafico-ponto-atual, var(--bcms-destaque))" if idx == ultimo_idx else "var(--grafico-linha, var(--bcms-pri))"}" '
        f'stroke="var(--bcms-superficie)" stroke-width="2" class="chart-point">'
        f'<title>{esc(pos)}: {fmt_brl(val)}</title></circle>'
        for idx, (cx, cy, pos, val) in enumerate(coords)
    )
    return (
        f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="Evolução da capacidade" '
        f'style="width:100%;height:auto;max-height:140px;display:block;overflow:visible">'
        f'<defs><linearGradient id="gradSparkArea" x1="0" y1="0" x2="0" y2="1">'
        f'<stop offset="0%" stop-color="var(--grafico-linha, var(--bcms-pri))" stop-opacity="0.34"/>'
        f'<stop offset="100%" stop-color="var(--grafico-linha, var(--bcms-pri))" stop-opacity="0.02"/>'
        f'</linearGradient></defs>'
        f'<line x1="16" y1="22" x2="{W-16}" y2="22" stroke="var(--bcms-linha)" stroke-opacity="0.7" stroke-dasharray="4 4"/>'
        f'<line x1="16" y1="{H//2}" x2="{W-16}" y2="{H//2}" stroke="var(--bcms-linha)" stroke-opacity="0.7" stroke-dasharray="4 4"/>'
        f'<line x1="16" y1="{H-16}" x2="{W-16}" y2="{H-16}" stroke="var(--bcms-linha)" stroke-width="1"/>'
        f'<path d="{area_d}" fill="url(#gradSparkArea)"/>'
        f'<polyline points="{" ".join(pts)}" fill="none" stroke="var(--grafico-linha, var(--bcms-pri))" '
        f'stroke-width="2.75" stroke-linejoin="round" stroke-linecap="round"/>'
        f'{circles}</svg>'
        f'<div class="spark-leg"><span>Início: <strong>{esc(hist[0]["posicao"])} · {fmt_short(vals[0])}</strong></span>'
        f'<span>Atual: <strong>{esc(hist[-1]["posicao"])} · {fmt_short(vals[-1])}</strong></span></div>'
    )


# ---------------------------------------------------------------- render
_ST_LABEL = {"vig": "Vigente", "v30": "≤30 dias", "venc": "Vencida",
             "semata": "Sem ata", "semdados": "Sem dados"}
# Ícone = 2º canal além da cor (exigido para daltonismo / impressão P&B).
_ST_ICONE = {"vig": "●", "v30": "▲", "venc": "✕", "semata": "○", "semdados": "–"}


def _barras(pares: list) -> str:
    """Barras horizontais: série única com top 3 destacado e percentual relativo."""
    if not pares:
        return '<p class="vazio">Sem dados para este filtro.</p>'
    topo = pares[0][1] or 1
    total_geral = sum(v for _, v in pares) or 1
    out = []
    for idx, (rotulo, valor) in enumerate(pares):
        pct_bar = max(valor / topo * 100, 1.5)
        pct_tot = (valor / total_geral * 100) if total_geral else 0
        rank_badge = f'<span class="rank-pos rank-{idx+1}">{idx+1}º</span> ' if idx < 3 else ""
        out.append(
            f'<div class="brow" tabindex="0" data-lab="{esc(rotulo)}" data-val="{fmt_brl(valor)}">'
            f'<div class="blabel" title="{esc(rotulo)}">{rank_badge}{esc(rotulo, 30)}</div>'
            f'<div class="btrack"><div class="bfill{" bfill-top" if idx < 3 else ""}" style="width:{pct_bar:.1f}%"></div></div>'
            f'<div class="bval"><span class="bval-num">{fmt_short(valor)}</span><span class="bval-pct">{pct_tot:.1f}%</span></div></div>')
    return "".join(out)


def _select(id_, rotulo, opcoes, todos_label) -> str:
    """<select> de filtro, com capacidade e contagem visíveis em cada opção."""
    ops = [f'<option value="">{esc(todos_label)}</option>']
    for valor, a in opcoes:
        ops.append(f'<option value="{esc(valor)}">{esc(a["lab"], 46)} — '
                   f'{fmt_short(a["cap"])} ({a["n"]})</option>')
    return (f'<label class="fl"><span>{esc(rotulo)}</span>'
            f'<select id="{id_}">{"".join(ops)}</select></label>')


def _itens_json(itens: list[dict]) -> str:
    """Serializa todos os itens em JSON compacto para hidratação preguiçosa (LOTE=120) no cliente.
    Mantém o DOM leve (6x menor) preservando busca, filtros, ordenação, modal e Excel completos."""
    visiveis = sorted(itens, key=lambda i: -(i["cap"] or 0))
    arr = []
    for i in visiveis:
        fim = i["fim"].strftime("%d/%m/%Y") if i["fim"] else "—"
        ts = int(i["fim"].timestamp()) if i["fim"] else 0
        ini = i["ini"].strftime("%d/%m/%Y") if i.get("ini") else ""
        rec = {
            "pg": i["pregao"],
            "ger": i["ger"],
            "key": i["key"],
            "nr": str(i["nr"] if i["nr"] is not None else ""),
            "desc": i["desc"][:400],
            "cat": i["cat"],
            "nd": i["nd"],
            "sub": i["sub"][:120],
            "tipo": i["tipo"],
            "forn": i["forn"],
            "fim": fim,
            "fimts": ts,
            "ini": ini,
            "st": i["st"],
            "stlabel": i["stlabel"],
            "saldo": i["saldo"] or 0,
            "vu": i["vu"] or 0,
            "cap": i["cap"] or 0,
            "vuata": i.get("vuata") or 0,
            "pdesc": "" if i.get("pdesc") is None else i["pdesc"],
            "crit": i.get("crit", ""),
            "qhom": i["qhom"] or 0,
            "qaut": i["qaut"] or 0,
            "limq": limite_adesao_unidades(i["qhom"] or 0),
            "vtot": i["vtot"] or 0,
            "nrata": i["nrata"],
            "catmat": i["catmat"][:200],
            "cod": i["cod"],
            "conf": i["conf"],
            "tipouasg": i.get("tipo_uasg", ""),
            "papel": i.get("papel", ""),
            "origem": i.get("origem", ""),
            "link": i["link"],
        }
        if i.get("om_sigla"):
            rec["om"] = i["om_sigla"]
        arr.append(rec)
    return json.dumps(arr, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


def _tabela(itens: list[dict]) -> str:
    linhas = []
    # Renderiza TODOS os itens (inclui saldo 0 / sem dados) para que o botão
    # "Mostrar todos os itens do pregão" possa exibir o pregão completo. O JS
    # esconde os itens sem saldo na visão de capacidade (padrão).
    visiveis = sorted(itens, key=lambda i: -(i["cap"] or 0))
    for i in visiveis:
        fim = i["fim"].strftime("%d/%m/%Y") if i["fim"] else "—"
        ts = f'{i["fim"].timestamp():.0f}' if i["fim"] else "0"
        ini = i["ini"].strftime("%d/%m/%Y") if i.get("ini") else ""
        link = (f'<a href="{esc(i["link"])}" target="_blank" rel="noopener" '
                f'aria-label="Abrir item no Compras.gov">↗</a>') if i["link"].startswith("http") else ""
        linhas.append(
            f'<tr data-st="{i["st"]}" data-cat="{esc(i["cat"])}" data-nd="{esc(i["nd"])}"'
            f' data-pg="{esc(i["pregao"])}" data-tipo="{esc(i["tipo"])}"'
            f' data-forn="{esc(i["forn"])}"'
            f' data-tipouasg="{esc(i.get("tipo_uasg", ""))}" data-papel="{esc(i.get("papel", ""))}"'
            f' data-origem="{esc(i.get("origem", ""))}"'
            f' data-cap="{i["cap"] or 0}" data-saldo="{i["saldo"] or 0}" data-fimts="{ts}"'
            f' data-key="{esc(i["key"])}"'
            f' data-desc="{esc(i["desc"], 400)}" data-catmat="{esc(i["catmat"], 200)}"'
            f' data-cod="{esc(i["cod"])}" data-sub="{esc(i["sub"], 120)}"'
            f' data-conf="{esc(i["conf"])}" data-ini="{ini}" data-fim="{fim}"'
            f' data-vu="{i["vu"] or 0}" data-vtot="{i["vtot"] or 0}"'
            f' data-vuata="{i.get("vuata") or 0}" data-pdesc="{"" if i.get("pdesc") is None else i["pdesc"]}"'
            f' data-crit="{esc(i.get("crit", ""))}"'
            f' data-qhom="{i["qhom"] or 0}" data-qaut="{i["qaut"] or 0}" data-limq="{limite_adesao_unidades(i["qhom"] or 0)}"'
            f' data-nrata="{esc(i["nrata"])}" data-stlabel="{esc(i["stlabel"])}"'
            f' data-link="{esc(i["link"])}" tabindex="0"'
            f' aria-label="Ver detalhes do item {esc(str(i["nr"]))}">'
            f'<td>{esc(i["pregao"])}</td><td>{esc(i["ger"])}</td>'
            f'<td class="num">{esc(i["nr"])}</td>'
            f'<td class="desc" title="{esc(i["desc"], 300)}">{esc(i["desc"], 90)}</td>'
            f'<td class="cat">{esc(i["cat"], 26)}</td>'
            f'<td class="nd" title="{esc(i["sub"])}">{esc(i["nd"])}</td>'
            f'<td class="forn" title="{esc(i["forn"], 160)}">{esc(i["forn"], 34)}</td>'
            f'<td data-v="{ts}">{fim}</td>'
            f'<td><span class="tag tag-{i["st"]}">'
            f'<span aria-hidden="true">{_ST_ICONE[i["st"]]}</span>{_ST_LABEL[i["st"]]}</span></td>'
            f'<td class="num" data-v="{i["saldo"] or 0}">{fmt_int(i["saldo"] or 0)}</td>'
            f'<td class="num" data-v="{i["vu"] or 0}">{_fmt_vu(i)}{_nota_desconto(i)}</td>'
            f'<td class="num" data-v="{i["cap"] or 0}"><strong>{fmt_brl(i["cap"])}</strong></td>'
            f'<td>{link}</td></tr>')
    return "\n".join(linhas)


def _fmt_vu(i: dict) -> str:
    """Valor unitário; em maior desconto até 4 casas (0,9512), como no empenho."""
    v = i.get("vu")
    if v is None or i.get("crit") != "Maior desconto" or round(v, 2) == round(v, 4):
        return fmt_brl(v)
    s = f"{v:,.4f}".rstrip("0").replace(",", "§").replace(".", ",").replace("§", ".")
    return f"R$ {s}"


def _nota_desconto(i: dict) -> str:
    """Linha pequena sob o valor: '−30% s/ R$ 1,00' (ata por maior desconto).

    Sem percentual no PNCP, avisa que o valor exibido é o da ata (R$ 1,00), não o
    preço de empenho.
    """
    if i.get("crit") != "Maior desconto":
        return ""
    if i.get("pdesc") is None:
        return ('<small class="vu-nota vu-alerta" title="Ata por maior desconto sem percentual '
                'no PNCP: confira a proposta">desconto não informado</small>')
    pct = f'{i["pdesc"]:.2f}'.rstrip("0").rstrip(".").replace(".", ",")
    return (f'<small class="vu-nota" title="Ata por maior desconto: valor registrado '
            f'{fmt_brl(i.get("vuata"))}, desconto de {pct}%">−{pct}% s/ {fmt_brl(i.get("vuata"))}</small>')


def _carregar_titulos_pregoes() -> dict[str, dict]:
    """Carrega catálogo com títulos oficiais do PNCP e especificações refinadas."""
    caminhos = [
        os.path.join(DATA, "titulos_pregoes.json"),
        os.path.join(BASE, "..", "Requisicoes-Empenho-BCMS", "dados", "titulos_pregoes.json"),
    ]
    for p in caminhos:
        if os.path.isfile(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
    return {}

_CATALOGO_TITULOS = _carregar_titulos_pregoes()


def _objeto_do_pregao(p: dict) -> str:
    """Retorna o título do pregão: preferencialmente o título oficial do PNCP / Catálogo."""
    ger = str(p.get("ger", "")).strip()
    pr = str(p.get("pregao", "")).strip()
    if "/" in pr:
        num, ano = pr.split("/")
    else:
        num, ano = pr, "2026"
    num_clean = num.lstrip("0")
    key = f"{ger}:{num_clean}:{ano}"

    if key in _CATALOGO_TITULOS:
        info = _CATALOGO_TITULOS[key]
        tit = info.get("titulo_curto") or info.get("objeto_completo")
        if tit:
            return tit

    cats = sorted(p["cats"].items(), key=lambda x: (x[0] == AUSENTE, -x[1]))
    if not cats:
        return "—"
    nomes = [c[0] for c in cats[:2]]
    if len(cats) > 2:
        nomes.append(f"+{len(cats) - 2}")
    return " · ".join(nomes)


def _tabela_planejamento(planejamento: list, ger_nomes: dict[str, str] | None = None) -> str:
    """Linhas da aba de planejamento: um pregão por linha, ordenado por
    vencimento. data-fimts alimenta o cálculo de dias no cliente."""
    ger_nomes = ger_nomes or {}
    _PL_ROTULO = {"ger": "gerencia", "part": "participa", "carona": "adesão/carona"}
    linhas = []
    for p in planejamento:
        ts = f'{p["fim"].timestamp():.0f}'
        fim = p["fim"].strftime("%d/%m/%Y")
        objeto = _objeto_do_pregao(p)
        forns = sorted(p["forns"])
        forn_lbl = ("—" if not forns else
                    forns[0].split(" - ", 1)[-1] if len(forns) == 1 else
                    f"{len(forns)} fornecedores")
        forn_tt = "; ".join(f.split(" - ", 1)[-1] for f in forns[:8])
        papel = p.get("papel") or ("ger" if str(p["ger"]).startswith(UASG_ALVO) else "part")
        papel_lbl = _PL_ROTULO.get(papel, "participa")
        ger_cod = str(p["ger"]).strip()
        omd = OM_POR_UASG.get(ger_cod)
        sigla = omd["sigla"] if omd else ger_nomes.get(ger_cod, "")
        nome_om = omd["nome"] if omd else ger_nomes.get(ger_cod, "")
        om = f'<span class="pl-om" title="{esc(nome_om)}">{esc(sigla, 22)}</span>' if sigla else ""
        ger_full = f'{p["ger"]} · {sigla}' if sigla else str(p["ger"])
        forns_all = "; ".join(f.split(" - ", 1)[-1] for f in forns)
        linhas.append(
            f'<tr data-fimts="{ts}" data-key="{esc(p["key"])}" data-papel="{papel}"'
            f' data-ger="{esc(str(p["ger"]))}" data-om="{esc(sigla)}"'
            f' data-omnome="{esc(nome_om)}" data-obj="{esc(objeto, 120)}"'
            f' data-forns="{esc(forns_all, 600)}" tabindex="0"'
            f' aria-label="Ver detalhes do pregão {esc(p["pregao"])}">'
            f'<td data-v="{ts}" class="pl-fim"><b>{fim}</b><span class="pl-dias" '
            f'data-fimts="{ts}"></span></td>'
            f'<td>{esc(p["pregao"])}</td>'
            f'<td class="pl-ger" data-ger="{esc(ger_full)}" title="{esc(nome_om)}">'
            f'<b>{esc(p["ger"])}</b>{om}'
            f'<span class="pl-papel p-{papel}">{papel_lbl}</span></td>'
            f'<td class="pl-obj" title="{esc(objeto, 120)}">{esc(objeto, 46)}</td>'
            f'<td class="num" data-v="{p["n"]}">{fmt_int(p["n"])}</td>'
            f'<td class="num" data-v="{p["cap"]:.0f}"><strong>{fmt_brl(p["cap"])}</strong></td>'
            f'<td class="forn" title="{esc(forn_tt, 240)}">{esc(forn_lbl, 34)}</td>'
            f'</tr>')
    return "\n".join(linhas)


def _objeto_sag(p: dict) -> tuple[str, str]:
    """Retorna (objeto_curto, objeto_completo_para_tooltip)."""
    key = _chave_catalogo(p.get("ger", ""), p.get("pregao", ""))

    if key in _CATALOGO_TITULOS:
        info = _CATALOGO_TITULOS[key]
        completo = _normalizar_nome_om(info.get("objeto_completo") or "")
        curto = _normalizar_nome_om(info.get("titulo_curto") or completo)
        if completo:
            return curto, completo

    pncp = _CATALOGO_PNCP.get(key)
    if pncp and pncp.get("objeto"):
        obj = _normalizar_nome_om(str(pncp["objeto"]).strip())
        return obj, obj

    cats = sorted(p["cats"].items(), key=lambda x: (x[0] == AUSENTE, -x[1]))
    cat_str = " · ".join([c[0] for c in cats[:2]]) if cats else "Diversos"
    catmats = sorted(p["catmats"].items(), key=lambda x: -x[1])
    mats_top = [m[0].title() for m in catmats[:2] if m[0]]
    if mats_top:
        curto = f"{cat_str} ({', '.join(mats_top)})"
    else:
        curto = cat_str
    mats_all = [m[0].title() for m in catmats[:8] if m[0]]
    detalhes = f"{cat_str} · Principais itens: {', '.join(mats_all)}" if mats_all else cat_str
    return curto, detalhes


def _tabela_sag_gerenciados(gerenciados: list) -> str:
    """Linhas da tabela de pregões gerenciados para o SAG."""
    linhas = []
    for p in gerenciados:
        curto, detalhe = _objeto_sag(p)
        fim = p["fim"].strftime("%d/%m/%Y") if p["fim"] else "—"
        forns_txt = "; ".join(f.split(" - ", 1)[-1] for f in p["forns"])
        st = p["st"]
        st_tag = (f'<span class="tag tag-{st}"><span aria-hidden="true">{_ST_ICONE.get(st, "●")}</span>'
                  f'{_ST_LABEL.get(st, st)}</span>')
        search_txt = f"{p['pregao']} {p.get('om_sigla','')} {p['ger']} {p['ano']} {curto} {forns_txt}".lower()
        om_sub = f'<span class="pl-om">{esc(p["om_sigla"])}</span>' if p.get("om_sigla") else ""
        linhas.append(
            f'<tr data-key="{esc(p["key"])}" data-pregao="{esc(p["pregao"])}" data-papel="ger"'
            f' data-ano="{esc(p["ano"])}" data-valor="{p["valor"]:.2f}" data-ger="{esc(str(p["ger"]))}"'
            f' data-search="{esc(search_txt, 300)}" tabindex="0"'
            f' aria-label="Abrir detalhes do pregão gerenciado {esc(p["pregao"])}">'
            f'<td><b>{esc(p["pregao"])}</b>{om_sub}</td>'
            f'<td class="pl-obj" title="{esc(detalhe, 240)}">{esc(curto, 60)}</td>'
            f'<td class="num" data-v="{len(p["itens"])}">{fmt_int(len(p["itens"]))}</td>'
            f'<td class="num" data-v="{p["valor"]:.2f}"><strong>{fmt_brl(p["valor"])}</strong></td>'
            f'<td style="white-space:nowrap">{fim}</td>'
            f'<td><div class="status-stack">{st_tag}</div></td>'
            f'<td style="text-align:center">'
            f'<button type="button" class="btn-copiar-linha" data-copia="{esc(p["pregao"])}\tGerenciador\t{esc(str(p["ger"]))}\t{esc(curto)}\t{len(p["itens"])}\t{p["valor"]:.2f}\t{fim}\t{_ST_LABEL.get(st, st)}"'
            f' title="Copiar dados desta linha para o SAG">📋</button>'
            f'</td>'
            f'</tr>')
    return "\n".join(linhas) if linhas else '<tr><td colspan="7" class="muted">Nenhum pregão gerenciador encontrado.</td></tr>'


def _aviso_repetido(p: dict) -> str:
    """Selo para pregão com item que o consolidado repete sob outra gerenciadora."""
    if not p.get("repetido_em"):
        return ""
    outros = ", ".join(p["repetido_em"])
    if p.get("n_dup"):
        txt = (f"{p['n_dup']} item(ns) deste pregão já contado(s) em {outros} "
               f"(mesmo item no Gestão de Atas); fora dos totais aqui. Conferir a gerenciadora.")
    else:
        txt = (f"Item(ns) deste pregão também aparece(m) em {outros} (mesmo item no "
               f"Gestão de Atas); contado(s) só aqui. Conferir a gerenciadora.")
    return f' <span class="tag tag-v30" title="{esc(txt)}">⚠ repetido</span>'


def _tabela_sag_externos(lista: list, papel: str, papel_label: str,
                         ger_nomes: dict[str, str] | None = None,
                         vazio_msg: str = "Nenhum pregão encontrado.") -> str:
    """Linhas das tabelas SAG de pregões externos (Participante ou Adesão/Carona)."""
    ger_nomes = ger_nomes or {}
    linhas = []
    for p in lista:
        curto, detalhe = _objeto_sag(p)
        fim = p["fim"].strftime("%d/%m/%Y") if p["fim"] else "—"
        ger_cod = str(p["ger"]).strip()
        omd = OM_POR_UASG.get(ger_cod)
        sigla = omd["sigla"] if omd else ger_nomes.get(ger_cod, "")
        nome_om = omd["nome"] if omd else ger_nomes.get(ger_cod, "")
        ger_html = (f'<b>{esc(p["ger"])}</b><span class="pl-om" title="{esc(nome_om)}">{esc(sigla, 22)}</span>'
                    if sigla else f'<b>{esc(p["ger"])}</b>')
        forns_txt = "; ".join(f.split(" - ", 1)[-1] for f in p["forns"])
        st = p["st"]
        st_tag = (f'<span class="tag tag-{st}"><span aria-hidden="true">{_ST_ICONE.get(st, "●")}</span>'
                  f'{_ST_LABEL.get(st, st)}</span>')
        search_txt = f"{p['pregao']} {p.get('om_sigla','')} {p['ger']} {sigla} {nome_om} {p['ano']} {curto} {forns_txt}".lower()
        om_sub = f'<span class="pl-om">{esc(p["om_sigla"])}</span>' if p.get("om_sigla") else ""
        ger_copia = f"{p['ger']} {sigla}".strip()
        linhas.append(
            f'<tr data-key="{esc(p["key"])}" data-pregao="{esc(p["pregao"])}" data-papel="{esc(papel)}"'
            f' data-ano="{esc(p["ano"])}" data-valor="{p["valor"]:.2f}" data-ger="{esc(ger_cod)}"'
            f' data-om="{esc(sigla)}" data-search="{esc(search_txt, 300)}" tabindex="0"'
            f' aria-label="Abrir detalhes do pregão {esc(papel_label.lower())} {esc(p["pregao"])}">'
            f'<td><b>{esc(p["pregao"])}</b>{om_sub}</td>'
            f'<td class="pl-ger" title="{esc(nome_om)}">{ger_html}</td>'
            f'<td class="pl-obj" title="{esc(detalhe, 240)}">{esc(curto, 54)}{_aviso_repetido(p)}</td>'
            f'<td class="num" data-v="{len(p["itens"])}">{fmt_int(len(p["itens"]))}</td>'
            f'<td class="num" data-v="{p["valor"]:.2f}"><strong>{fmt_brl(p["valor"])}</strong></td>'
            f'<td style="white-space:nowrap">{fim}</td>'
            f'<td><div class="status-stack">{st_tag}</div></td>'
            f'<td style="text-align:center">'
            f'<button type="button" class="btn-copiar-linha" data-copia="{esc(p["pregao"])}\t{esc(papel_label)}\t{esc(ger_copia)}\t{esc(curto)}\t{len(p["itens"])}\t{p["valor"]:.2f}\t{fim}\t{_ST_LABEL.get(st, st)}"'
            f' title="Copiar dados desta linha para o SAG">📋</button>'
            f'</td>'
            f'</tr>')
    return "\n".join(linhas) if linhas else f'<tr><td colspan="8" class="muted">{esc(vazio_msg)}</td></tr>'


def _tabela_sag_participados(participados: list, ger_nomes: dict[str, str] | None = None) -> str:
    return _tabela_sag_externos(
        participados, "part", "Participante", ger_nomes,
        "Nenhum pregão participante encontrado.",
    )


def _tabela_sag_caronas(caronas: list, ger_nomes: dict[str, str] | None = None) -> str:
    """Linhas da tabela SAG de Adesão / Carona com os quatro valores da adesão.

    Homologado do pregão  = soma das atas do pregão inteiro (todos os itens), pela
                            API do Compras.gov.br; sem ela, o valor do PNCP em cache.
    Os demais são somados sobre os itens que a OM aderiu (Qtd × Vlr. unit.):
      Homologado itens aderidos = Qtd Homologada (registrada na ata) × VU
      Valor limite da adesão = piso de 50% da Qtd Homologada × VU (limite por
                               órgão, Dec. 11.462/2023, art. 32, I)
      Valor solicitado       = Qtd. Autorizada da OM × VU (valor SAG da adesão)
      Disponível p/ empenho  = Qtd. Saldo × VU, só de ata vigente
      Disponível p/ mais adesão = (limite − Qtd. Autorizada) × VU, item a item
    """
    ger_nomes = ger_nomes or {}
    linhas = []
    for p in caronas:
        curto, detalhe = _objeto_sag(p)
        fim = p["fim"].strftime("%d/%m/%Y") if p["fim"] else "—"
        ger_cod = str(p["ger"]).strip()
        omd = OM_POR_UASG.get(ger_cod)
        sigla = omd["sigla"] if omd else ger_nomes.get(ger_cod, "")
        nome_om = omd["nome"] if omd else ger_nomes.get(ger_cod, "")
        ger_html = (f'<b>{esc(p["ger"])}</b><span class="pl-om" title="{esc(nome_om)}">{esc(sigla, 22)}</span>'
                    if sigla else f'<b>{esc(p["ger"])}</b>')
        forns_txt = "; ".join(f.split(" - ", 1)[-1] for f in p["forns"])
        st = p["st"]
        st_tag = (f'<span class="tag tag-{st}"><span aria-hidden="true">{_ST_ICONE.get(st, "●")}</span>'
                  f'{_ST_LABEL.get(st, st)}</span>')
        search_txt = f"{p['pregao']} {p.get('om_sigla','')} {p['ger']} {sigla} {nome_om} {p['ano']} {curto} {forns_txt}".lower()
        om_sub = f'<span class="pl-om">{esc(p["om_sigla"])}</span>' if p.get("om_sigla") else ""
        ger_copia = f"{p['ger']} {sigla}".strip()
        hom, lim = p["valor_homologado"], p["limite_adesao_om"]
        hp = p.get("hom_pregao")
        hp_txt = fmt_brl(hp) if hp else "—"
        if p.get("hom_diverge"):
            hp_txt += '<span class="tag tag-v30 tag-inline-sub" title="Atas e PNCP divergem; passe o mouse no valor">≠ atas</span>'
        hp_tit = p.get("hom_pregao_fonte") or "Sem valor: a API das atas e o PNCP não trouxeram este pregão"
        n_tot = p.get("n_itens_pregao") or 0
        sal_zer = bool(p.get("saldo_zerado"))
        lim50 = bool(p.get("limite_50_atingido"))
        tr_cls = ' class="sag-esgotado"' if sal_zer else ""
        if sal_zer:
            st_tag += ('<span class="tag tag-esgotado" title="Toda a cota aderida pela OM já foi empenhada '
                       '(Saldo do Solicitado = R$ 0,00)">Saldo zerado</span>')
            search_txt += " saldo p/ empenho zerado saldo zerado esgotado"
        if lim50:
            st_tag += ('<span class="tag tag-limite50" title="A OM já solicitou o limite legal de 50% em todos os '
                       'itens aderidos deste pregão (Dec. 11.462/2023, art. 32, I) — não cabe nova adesão nesses itens">'
                       'Limite 50%</span>')
            search_txt += " limite 50% aderido limite 50"
        itens_txt = f"{fmt_int(len(p['itens']))} de {fmt_int(n_tot)}" if n_tot else fmt_int(len(p["itens"]))
        sol, sal = p["cota_om"], p["cap_ativa"]
        mais = p.get("mais_adesao_om", 0.0)
        pct_sal = f"{(sal / sol * 100):.0f}% do solicitado" if sol > 0 else "sem solicitação"
        aviso = _aviso_repetido(p)

        st_copia = _ST_LABEL.get(st, st)
        if sal_zer:
            st_copia += " · Saldo p/ empenho zerado"
        if lim50:
            st_copia += " · Limite 50% aderido"

        copia = "\t".join([
            esc(p["pregao"]), "Adesão / Carona", esc(ger_copia), esc(curto), str(len(p["itens"])),
            f"{(hp or 0):.2f}", f"{hom:.2f}", f"{lim:.2f}", f"{sol:.2f}", f"{sal:.2f}", f"{mais:.2f}", fim,
            st_copia,
        ])
        linhas.append(
            f'<tr{tr_cls} data-key="{esc(p["key"])}" data-pregao="{esc(p["pregao"])}" data-papel="carona"'
            f' data-ano="{esc(p["ano"])}" data-valor="{p["valor"]:.2f}" data-homp="{(hp or 0):.2f}" data-hom="{hom:.2f}"'
            f' data-lim="{lim:.2f}" data-sol="{sol:.2f}" data-sal="{sal:.2f}" data-mais="{mais:.2f}" data-ger="{esc(ger_cod)}"'
            f' data-om="{esc(sigla)}" data-search="{esc(search_txt, 300)}" tabindex="0"'
            f' aria-label="Abrir detalhes do pregão adesão / carona {esc(p["pregao"])}">'
            f'<td><b>{esc(p["pregao"])}</b>{om_sub}</td>'
            f'<td class="pl-ger" title="{esc(nome_om)}">{ger_html}</td>'
            f'<td class="pl-obj" title="{esc(detalhe, 240)}">{esc(curto, 54)}{aviso}</td>'
            f'<td class="num" data-v="{len(p["itens"])}" title="Itens aderidos pela OM de itens do pregão">{itens_txt}</td>'
            f'<td class="num" data-v="{(hp or 0):.2f}" title="{esc(hp_tit)}">{hp_txt}</td>'
            f'<td class="num" data-v="{hom:.2f}" title="Qtd homologada × valor unitário dos itens aderidos">{fmt_brl(hom)}</td>'
            f'<td class="num" data-v="{lim:.2f}" title="Valor limite da adesão: 50% da qtd homologada de cada item aderido, em unidades inteiras, × valor unitário (Dec. 11.462/2023, art. 32, I)">{fmt_brl(lim)}</td>'
            f'<td class="num" data-v="{sol:.2f}" title="Valor solicitado: qtd autorizada para a OM × valor unitário"><strong>{fmt_brl(sol)}</strong></td>'
            f'<td class="num" data-v="{sal:.2f}" title="Disponível para empenho: saldo do que já foi solicitado × valor unitário, só de ata vigente ({pct_sal})">{fmt_brl(sal)}</td>'
            f'<td class="num" data-v="{mais:.2f}" title="Disponível para mais adesão: valor limite menos o já solicitado, item a item">{fmt_brl(mais)}</td>'
            f'<td style="white-space:nowrap">{fim}</td>'
            f'<td><div class="status-stack">{st_tag}</div></td>'
            f'<td style="text-align:center">'
            f'<button type="button" class="btn-copiar-linha" data-copia="{copia}"'
            f' title="Copiar dados desta linha para o SAG">📋</button>'
            f'</td>'
            f'</tr>')
    return "\n".join(linhas) if linhas else '<tr><td colspan="13" class="muted">Nenhuma adesão / carona encontrada.</td></tr>'


def _ranking_omds(com_dados, atual_uasg: str, assets_base: str = "assets/") -> tuple[str, str, str]:
    """Gera cards e tabela do Ranqueamento Comparativo das 6 OMDS."""
    if not isinstance(com_dados, dict) or not com_dados:
        return (
            '<p class="vazio">Ranqueamento consolidado indisponível nesta visão.</p>',
            '<tr><td colspan="9" class="muted">Dados comparativos indisponíveis.</td></tr>',
            "R$ 0,00"
        )
    
    lista = []
    tot_rede = 0.0
    for u in UNIDADES:
        uasg = u["uasg"]
        if uasg in com_dados:
            mu = com_dados[uasg]
            cap = mu.get("cap_total", 0.0)
            tot_rede += cap
            lista.append({
                "u": u,
                "mu": mu,
                "cap": cap,
                "sag": mu.get("tot_sag_geral", 0.0),
                "pregoes": mu.get("n_pregoes", 0),
                "itens": mu.get("n_itens", 0),
                "v30": mu.get("cap_v30", 0.0),
            })
    
    lista.sort(key=lambda x: -x["cap"])
    cards = []
    tabela = []
    podium_icons = ["🥇", "🥈", "🥉", "4º", "5º", "6º"]
    
    for idx, item in enumerate(lista):
        u = item["u"]
        mu = item["mu"]
        eh_atual = (u["uasg"] == atual_uasg)
        link = pagina_da_unidade(u, "baaplog")
        pct = (item["cap"] / tot_rede * 100) if tot_rede > 0 else 0
        medalha = podium_icons[idx] if idx < len(podium_icons) else f"{idx+1}º"
        
        active_tag_html = '<span class="rank-current-tag"><span class="rank-pulse-dot" aria-hidden="true"></span>Unidade Ativa</span>' if eh_atual else ""
        cards.append(
            f'<div class="rank-item-card{" is-current-om" if eh_atual else ""}" '
            f'data-uasg="{u["uasg"]}" data-cap="{item["cap"]:.2f}" data-sag="{item["sag"]:.2f}" '
            f'data-pregoes="{item["pregoes"]}" data-itens="{item["itens"]}" '
            f'onclick="window.location.href=\'{link}\'">'
            f'<div class="rank-card-header">'
            f'  <div class="rank-header-left">'
            f'    <div class="rank-pos-badge rank-{idx+1}">{medalha}</div>'
            f'    <div class="rank-om-crest"><img src="{assets_base}logos/{u["logo"]}" alt="{esc(u["sigla"])}"></div>'
            f'    <div class="rank-om-info">'
            f'      <div class="rank-om-sigla">{esc(u["sigla"])}</div>'
            f'      <div class="rank-om-uasg">UASG {u["uasg"]}</div>'
            f'    </div>'
            f'  </div>'
            f'  {active_tag_html}'
            f'</div>'
            f'<div class="rank-metric-block">'
            f'  <div class="rank-metric-main">'
            f'    <span class="rank-metric-lbl">Capacidade Saldo Total</span>'
            f'    <span class="rank-val-num">{fmt_brl(item["cap"])}</span>'
            f'  </div>'
            f'  <span class="rank-val-pct-badge">{pct:.1f}% da rede</span>'
            f'</div>'
            f'<div class="rank-track-wrap">'
            f'  <div class="rank-track-bar" style="width:{max(pct, 2.0):.1f}%;background:{u["accent"]}"></div>'
            f'</div>'
            f'<div class="rank-card-footer">'
            f'  <span>📦 <b>{item["itens"]}</b> itens c/ saldo</span>'
            f'  <span>📋 <b>{item["pregoes"]}</b> pregões</span>'
            f'  <span>🤝 SAG: <b>{fmt_short(item["sag"])}</b></span>'
            f'</div>'
            f'</div>'
        )
        
        tabela.append(
            f'<tr class="{"rank-row-current" if eh_atual else ""}" onclick="window.location.href=\'{link}\'">'
            f'<td class="rank-col-pos"><span class="rank-pos-badge rank-{idx+1}">{medalha}</span></td>'
            f'<td class="rank-col-om">'
            f'  <div style="display:flex;align-items:center;gap:10px">'
            f'    <img src="{assets_base}logos/{u["logo"]}" alt="{esc(u["sigla"])}" style="width:28px;height:28px;object-fit:contain">'
            f'    <div><strong>{esc(u["sigla"])}</strong><br><small class="muted" style="font-size:11px">{esc(u["nome"], 36)}</small></div>'
            f'  </div>'
            f'</td>'
            f'<td>{u["uasg"]}</td>'
            f'<td class="num" data-v="{item["cap"]:.2f}"><strong>{fmt_brl(item["cap"])}</strong></td>'
            f'<td class="num" data-v="{item["sag"]:.2f}">{fmt_brl(item["sag"])}</td>'
            f'<td class="num" data-v="{item["pregoes"]}">{item["pregoes"]}</td>'
            f'<td class="num" data-v="{item["itens"]}">{item["itens"]}</td>'
            f'<td class="num" data-v="{item["v30"]:.2f}">{fmt_brl(item["v30"])}</td>'
            f'<td style="text-align:center"><a href="{link}" class="btn btn-sm btn-rank-link">Acessar ↗</a></td>'
            f'</tr>'
        )
        
    return "\n".join(cards), "\n".join(tabela), fmt_brl(tot_rede)


def carregar_template() -> str:
    caminho = os.path.join(BASE, "template_sicof.html")
    if os.path.exists(caminho):
        with open(caminho, "r", encoding="utf-8") as f:
            return f.read()
    return _TEMPLATE


UNIDADE_CONSOLIDADA = {
    "sigla": "Ba Ap Log",
    "nome": "Base de Apoio Logístico (Consolidado 6 OMDS)",
    "uasg": "ALL",
    "logo": "BaApLog.png",
    "accent": "#0f3d3e",
    "rgb": "15, 61, 62",
    "id": "CONSOLIDADO",
}

PORTAL_BCMS_URL = "https://portal-bcms.vercel.app/"


def render(m: dict, hist: list[dict], com_dados, modo: str = "baaplog", ativa: dict | None = None) -> str:
    tpl = carregar_template()
    ativa = ativa or unidade_ativa()
    eh_bcms = (modo == "bcms")
    eh_consolidado = (ativa["uasg"] == "ALL")
    ui_base = "../ui/" if eh_bcms else "ui/"
    assets_base = "../assets/" if eh_bcms else "assets/"

    if eh_bcms:
        html_attrs = 'data-modo="bcms"'
        page_title = "Capacidade de Empenho · BCMS (UASG 160329)"
        meta_desc = (
            "Painel de Capacidade de Empenho, Planejamento de Atas e Prestação de Contas SAG — "
            "Batalhão Central de Manutenção e Suprimento (BCMS · UASG 160329)."
        )
        header_h1 = "Capacidade de Empenho · BCMS"
        header_sub = 'Batalhão Central de Manutenção e Suprimento · <span id="uUasg">UASG 160329</span>'
        banner_sub = "UASG 160329 · Batalhão Central de Manutenção e Suprimento"
        portal_back_html = (
            f'<a href="{PORTAL_BCMS_URL}" class="btn btn-secondary" data-leva-tema '
            f'title="Voltar ao Portal de Sistemas do BCMS">← Portal BCMS</a>'
        )
        omds_showcase_header = ""
        omds_logos_grid = ""
        tab_rank_btn = ""
        tab_rank_panel = ""
        rank_cards, rank_table, tot_rede = "", "", "R$ 0,00"
        omnomes_dict = {"160329": {"s": "BCMS", "n": "Batalhão Central de Manutenção e Suprimento"}}
        pncp_label = "🏛️ Pregões no PNCP"
    else:
        cons_attr = ' data-consolidado="true"' if eh_consolidado else ""
        html_attrs = (
            f'data-modo="baaplog"{cons_attr} '
            f'style="--unit-accent:{ativa["accent"]};--unit-accent-rgb:{ativa.get("rgb", "15, 61, 62")}"'
        )
        if eh_consolidado:
            page_title = "Capacidade de Empenho · Base de Apoio Logístico (Consolidado)"
            meta_desc = (
                "Painel Consolidado de Capacidade de Empenho, Planejamento de Atas e Prestação de Contas SAG — "
                "Base de Apoio Logístico (6 OMDS)."
            )
            header_h1 = "Capacidade de Empenho · Ba Ap Log"
            header_sub = '<span id="uNome">Base de Apoio Logístico</span> · <span id="uUasg">Consolidado das 6 OMDS</span>'
            banner_sub = "Consolidado das 6 OMDS · Base de Apoio Logístico"
        else:
            page_title = f"Capacidade de Empenho · {ativa['sigla']} · Ba Ap Log"
            meta_desc = (
                f"Painel de Capacidade de Empenho, Planejamento de Atas e Prestação de Contas SAG — "
                f"{ativa['nome']} (UASG {ativa['uasg']}) · Base de Apoio Logístico."
            )
            header_h1 = f"Capacidade de Empenho · Ba Ap Log"
            header_sub = f'<span id="uNome">{esc(ativa["nome"])}</span> · <span id="uUasg">UASG {esc(ativa["uasg"])}</span>'
            banner_sub = f"UASG {esc(ativa['uasg'])} · Base de Apoio Logístico"
        portal_back_html = ""
        omds_showcase_header = (
            '<div class="showcase-header"><div>'
            '<h2>Organizações Militares Diretamente Subordinadas (OMDS) · Base de Apoio Logístico</h2>'
            '<p>Visão consolidada das 6 UASGs ou selecione uma OMDS para detalhar sua capacidade de empenho</p>'
            '</div></div>'
        )
        omds_logos_grid = f'<div class="logos-grid">{omds_nav_html(com_dados, ativa["uasg"], assets_base)}</div>'
        rank_cards, rank_table, tot_rede = _ranking_omds(com_dados, ativa["uasg"], assets_base)
        tab_rank_btn = (
            '<button class="sicof-tab-btn" id="tabRank" role="tab" aria-selected="false" aria-controls="tab-ranking">'
            '🏆 Ranqueamento das OMDS (6 OM)</button>'
        )
        tab_rank_panel = (
            '<!-- ABA 4: RANQUEAMENTO & COMPARATIVO DAS 6 OMDS -->\n'
            '  <div id="tab-ranking" class="tab-content-panel" role="tabpanel" hidden>\n'
            '    <div class="bento-card bento-card-main" style="margin-bottom:1.5rem">\n'
            '      <p class="hero-label">Rede de Suprimento da Base de Apoio Logístico</p>\n'
            f'      <p class="hero-big">{tot_rede}</p>\n'
            '      <p class="hero-cap">Volume monetário global de capacidade de empenho disponível na rede logística das 6 Organizações Militares Diretamente Subordinadas (OMDS). Compare o volume de atas ativas e prestação de contas SAG.</p>\n'
            '    </div>\n'
            '    <div class="ranking-leaderboard-grid" id="ranking-items-container">\n'
            f'{rank_cards}\n'
            '    </div>\n'
            '    <section class="card">\n'
            '      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:0.75rem;margin-bottom:1rem">\n'
            '        <div>\n'
            '          <h2>Quadro Comparativo Consolidado das OMDS</h2>\n'
            '          <p class="cap" style="margin:0">Clique no nome de qualquer unidade para abrir seu respectivo painel completo</p>\n'
            '        </div>\n'
            '      </div>\n'
            '      <div class="tblwrap">\n'
            '        <table id="tbRanking">\n'
            '          <thead>\n'
            '            <tr>\n'
            '              <th style="width:48px">Pos.</th>\n'
            '              <th>Organização Militar</th>\n'
            '              <th>UASG</th>\n'
            '              <th class="num">Capacidade Total</th>\n'
            '              <th class="num">Volume SAG</th>\n'
            '              <th class="num">Pregões</th>\n'
            '              <th class="num">Itens Saldo</th>\n'
            '              <th class="num">Vencendo ≤30d</th>\n'
            '              <th style="width:74px;text-align:center">Ação</th>\n'
            '            </tr>\n'
            '          </thead>\n'
            f'          <tbody id="ranking-table-body">\n{rank_table}\n          </tbody>\n'
            '        </table>\n'
            '      </div>\n'
            '    </section>\n'
            '  </div><!-- /tab-ranking -->'
        )
        omnomes_dict = {u["uasg"]: {"s": u["sigla"], "n": u["nome"]} for u in UNIDADES}
        pncp_label = "🏛️ Portal PNCP"

    sel_om = (
        _select("fOm", "Unidade (OMDS)", m["op_om"], "Todas as OMDS")
        if m.get("multi_om") and m.get("op_om") else ""
    )

    subs = {
        "%%HTML_ATTRS%%": html_attrs,
        "%%PAGE_TITLE%%": page_title,
        "%%META_DESC%%": meta_desc,
        "%%HEADER_H1%%": header_h1,
        "%%HEADER_SUB%%": header_sub,
        "%%BANNER_SUB%%": banner_sub,
        "%%PORTAL_BACK%%": portal_back_html,
        "%%PNCP_LABEL%%": pncp_label,
        "%%UI_BASE%%": ui_base,
        "%%ASSETS_BASE%%": assets_base,
        "%%OMDS_SHOWCASE_HEADER%%": omds_showcase_header,
        "%%OMDS_LOGOS_GRID%%": omds_logos_grid,
        "%%TAB_RANK_BTN%%": tab_rank_btn,
        "%%TAB_RANK_PANEL%%": tab_rank_panel,
        "%%POSICAO%%": m["posicao"],
        "%%GERADO%%": m["hoje"].strftime("%d/%m/%Y %H:%M"),
        "%%UASG%%": ativa["uasg"],
        "%%UNIDADE%%": ativa["nome"],
        "%%UNIDADE_CURTA%%": ativa["sigla"],
        "%%UNIDADE_ARQ%%": _slug(ativa) if not eh_consolidado else "BaApLog_Consolidado",
        "%%EMBLEMA%%": f'{assets_base}logos/{ativa["logo"]}',
        "%%ACCENT%%": ativa["accent"],
        "%%UNIT_RGB%%": ativa.get("rgb", "15, 61, 62"),
        "%%UNIT_ID%%": ativa.get("id", "BCMS"),
        "%%OMDS_NAV%%": omds_nav_html(com_dados, ativa["uasg"], assets_base) if not eh_bcms else "",
        "%%TABELA_PLANEJ%%": _tabela_planejamento(m["planejamento"], m.get("ger_nomes")),
        "%%N_PLANEJ%%": fmt_int(len(m["planejamento"])),
        "%%TABELA_SAG_GER%%": _tabela_sag_gerenciados(m["sag_gerenciados"]),
        "%%TABELA_SAG_PART%%": _tabela_sag_participados(m["sag_participados"], m.get("ger_nomes")),
        "%%TABELA_SAG_CARONA%%": _tabela_sag_caronas(m["sag_caronas"], m.get("ger_nomes")),
        "%%N_SAG_GER%%": fmt_int(m["n_sag_ger"]),
        "%%N_SAG_PART%%": fmt_int(m["n_sag_part"]),
        "%%N_SAG_CARONA%%": fmt_int(m["n_sag_carona"]),
        "%%N_SAG_TOTAL%%": fmt_int(m["n_sag_total"]),
        "%%TOT_SAG_GER%%": fmt_brl(m["tot_sag_ger"]),
        "%%TOT_SAG_PART%%": fmt_brl(m["tot_sag_part"]),
        "%%TOT_SAG_CARONA%%": fmt_brl(m["tot_sag_carona"]),
        "%%TOT_CARONA_HOM%%": fmt_brl(m["tot_carona_hom"]),
        "%%TOT_CARONA_HOM_PREGAO%%": fmt_brl(m["tot_carona_hom_pregao"])
            + (f" ({m['n_carona_sem_hom']} sem valor)" if m["n_carona_sem_hom"] else ""),
        "%%TOT_CARONA_LIM%%": fmt_brl(m["tot_carona_lim"]),
        "%%TOT_CARONA_MAIS%%": fmt_brl(m["tot_carona_mais"]),
        "%%TOT_CARONA_SALDO%%": fmt_brl(m["tot_carona_saldo"]),
        "%%TOT_SAG_GERAL%%": fmt_brl(m["tot_sag_geral"]),
        "%%CAP_TOTAL%%": fmt_brl(m["cap_total"]),
        "%%CAP_VIG%%": fmt_brl(m["cap_vig"]),
        "%%CAP_V30%%": fmt_brl(m["cap_v30"]),
        "%%CAP_VENC%%": fmt_brl(m["cap_venc"]),
        "%%N_ITENS%%": fmt_int(m["n_itens"]),
        "%%N_PREGOES%%": fmt_int(m["n_pregoes"]),
        "%%PCT_V30%%": f"{(m['cap_v30'] / m['cap_total'] * 100 if m['cap_total'] else 0):.1f}%".replace(".", ","),
        "%%BARRAS_CAT%%": _barras(m["por_cat"]),
        "%%BARRAS_PREGAO%%": _barras(m["por_pregao"]),
        "%%PCT_VIG_M%%": f"{(m['cap_vig'] / m['cap_total'] * 100 if m['cap_total'] else 0):.2f}",
        "%%PCT_V30_M%%": f"{(m['cap_v30'] / m['cap_total'] * 100 if m['cap_total'] else 0):.2f}",
        "%%SPARK%%": sparkline(hist),
        "%%ITENS_JSON%%": _itens_json(m["itens"]),
        "%%TABELA%%": _tabela(m["itens"]) if "%%ITENS_JSON%%" not in tpl else "",
        "%%OMNOMES%%": json.dumps(omnomes_dict, ensure_ascii=False),
        "%%SEL_OM%%": sel_om,
        "%%SEL_CAT%%": _select("fCat", "Tipo de material / serviço", m["op_cat"],
                               "Todas as categorias"),
        "%%SEL_ND%%": _select("fNd", "Natureza de despesa (sugerida)", m["op_nd"],
                              "Todas as ND"),
        "%%SEL_PG%%": _select("fPg", "Pregão", m["op_pregao"], "Todos os pregões"),
        "%%SEL_FORN%%": _select("fForn", "Empresa / fornecedor", m["op_forn"],
                                "Todas as empresas"),
        "%%SEL_TP%%": _select("fTp", "Material ou serviço", m["op_tipo"], "Ambos"),
        "%%VENC60%%": "".join(
            f'<tr data-key="{esc(f"{ger} · {pregao}")}" tabindex="0" aria-label="Ver detalhes do pregão {esc(pregao)}">'
            f'<td>{fim.strftime("%d/%m/%Y")}</td><td>{esc(pregao)}</td>'
            f'<td class="num">{v["n"]}</td>'
            f'<td class="num"><strong>{fmt_brl(v["cap"])}</strong></td></tr>'
            for (fim, pregao, ger), v in m["venc60"]) or
            '<tr><td colspan="4" class="muted">Nenhuma ata vencendo nos próximos 60 dias.</td></tr>',
        "%%PREGOES_META%%": json.dumps(m["pregoes_meta"], ensure_ascii=False).replace("</", "<\\/"),
        "%%RANKING_CARDS%%": rank_cards,
        "%%RANKING_TABLE%%": rank_table,
        "%%TOT_REDE%%": tot_rede,
    }
    for k, v in subs.items():
        tpl = tpl.replace(k, str(v))
    return tpl


_TEMPLATE = r"""<!DOCTYPE html>
<html lang="pt-BR" style="--accent:%%ACCENT%%">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="color-scheme" content="light dark">
<script>try{var t=new URLSearchParams(location.search).get("tema")||localStorage.getItem("bcms.tema");if(t==="light"||t==="dark")document.querySelector('meta[name="color-scheme"]').content=t}catch(e){}</script>
<script src="%%UI_BASE%%ponte/bcms-ponte-legado.js"></script>
<title>Capacidade de Empenho — Atas %%UNIDADE_CURTA%%</title>
<meta name="description" content="Painel de Capacidade de Empenho, Planejamento de Atas e Prestação de Contas SAG — %%UNIDADE%% (UASG %%UASG%%) · Base de Apoio Logístico.">
<style>
/* ---------------------------------------------------------------- tokens
   Cores MEDIDAS (não estimadas): marcas >= 3:1 e textos >= 4.5:1 contra a
   superfície; trio de status com separação para daltonismo (OKLab dE >= 8). */
:root{
  --bg:#F1F4F8; --surface:#FFFFFF; --surface-2:#F7F9FC; --surface-3:#EDF1F6;
  --ink:#0F1B2A; --ink-2:#42505F; --ink-muted:#566374;
  --border:#DCE3EC; --border-2:#C6D0DC;
  --primary:#1C4A73;            /* marca (9,22:1) */
  --primary-ink:#164062;
  --accent:#DB2819;             /* cor da OMDS ativa (só no cromo); sobrescrita inline */
  --track:#D6E2EE;              /* trilho = passo claro do mesmo matiz */
  --success:#0F7A5A; --success-fill:#0F7A5A;   /* texto 5,31:1 */
  --warning:#8A631C; --warning-fill:#B5822B;   /* texto 5,41:1 */
  --danger:#B23A2E;                            /* texto 5,94:1 */
  --gold:#C8901E;               /* decorativo — NUNCA texto ou dado */
  --focus:#1C4A73;
  --shadow:0 1px 2px rgba(15,27,42,.05), 0 1px 3px rgba(15,27,42,.04);
  --shadow-2:0 4px 14px rgba(15,27,42,.08);
  --serif:Georgia,"Times New Roman",serif;
  --sans:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;
  --r:12px; --r-sm:8px;
}
[data-theme="dark"]{
  --bg:#0B1219; --surface:#131E2E; --surface-2:#182636; --surface-3:#1C2B3D;
  --ink:#E7EDF4; --ink-2:#C3CEDB; --ink-muted:#97A6B8;
  --border:#26374C; --border-2:#35495F;
  --primary:#4E86BD; --primary-ink:#8FB8DC; --track:#22405F;
  --success:#35C08F; --success-fill:#1F8959;
  --warning:#D9A94A; --warning-fill:#B98918;
  --danger:#E06A5E; --gold:#D9A94A; --focus:#8FB8DC;
  --shadow:0 1px 2px rgba(0,0,0,.35); --shadow-2:0 6px 18px rgba(0,0,0,.45);
}
*{box-sizing:border-box;margin:0}
html{scroll-behavior:smooth}
@media (prefers-reduced-motion:reduce){
  html{scroll-behavior:auto} *{transition:none!important;animation:none!important}
}
body{background:var(--bg);color:var(--ink);font:15px/1.55 var(--sans);
  -webkit-font-smoothing:antialiased;overflow-x:hidden}
:focus-visible{outline:2px solid var(--focus);outline-offset:2px;border-radius:4px}

/* ---------------------------------------------------------------- topo */
.bcms-bar{height:4px;background:var(--accent);transition:background .2s}
.hdr{position:sticky;top:0;z-index:40;background:color-mix(in srgb,var(--surface) 88%,transparent);
  backdrop-filter:saturate(1.6) blur(10px);border-bottom:1px solid var(--border)}
.hdr-in{max-width:1200px;margin:0 auto;padding:10px 20px;display:flex;
  justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap}
.hdr-l{display:flex;align-items:center;gap:12px;min-width:0}
.emblema{height:46px;width:46px;object-fit:contain;flex:none;
  filter:drop-shadow(0 1px 2px rgba(0,0,0,.18))}
h1{font-family:var(--serif);font-size:19px;font-weight:600;letter-spacing:-.01em;line-height:1.15}
.sub{font-size:12.5px;color:var(--ink-muted);margin-top:1px}
.hdr-r{display:flex;align-items:center;gap:10px}

/* barra de troca de OMDS */
.omds-nav{position:sticky;top:66px;z-index:35;background:var(--surface);
  border-bottom:1px solid var(--border);overflow-x:auto;scrollbar-width:none;-ms-overflow-style:none}
.omds-nav::-webkit-scrollbar,.tabs::-webkit-scrollbar,.seg::-webkit-scrollbar{display:none}
@media(min-width:1025px){.hdr-in,.hdr-r{flex-wrap:nowrap!important}.hdr-r{flex-shrink:0}}
@media(max-width:560px){.omds-nav{top:60px}}
.omds-nav-in{max-width:1200px;margin:0 auto;padding:8px 20px;display:flex;gap:8px}
.omds{display:inline-flex;align-items:center;gap:7px;flex:none;cursor:pointer;
  background:var(--surface-2);border:1px solid var(--border);border-radius:999px;
  padding:5px 13px 5px 6px;font:12.5px var(--sans);color:var(--ink-2);
  text-decoration:none;
  transition:background .15s,border-color .15s,color .15s}
a.omds:hover{border-color:var(--ink-muted);color:var(--ink)}
.omds-off{opacity:.5;cursor:default}
.omds-off:hover{border-color:var(--border);color:var(--ink-2)}
.omds img{height:24px;width:24px;object-fit:contain;border-radius:50%;
  background:#fff;padding:1px}
.omds[aria-current="true"]{background:var(--accent);border-color:var(--accent);
  color:#fff;font-weight:600}
.omds-selo{color:var(--ink-muted);font-size:16px;line-height:1;margin-left:-2px}
.omds[aria-current="true"] .omds-selo{color:rgba(255,255,255,.85)}

/* painel "aguardando coleta" */
.aguardando{display:none;text-align:center;padding:56px 24px}
.aguardando img{height:130px;width:130px;object-fit:contain;
  filter:drop-shadow(0 3px 8px rgba(0,0,0,.16));margin-bottom:18px}
.aguardando h2{font-family:var(--serif);font-size:22px;font-weight:600;margin-bottom:4px}
.aguardando .u-uasg{font-size:13px;color:var(--ink-muted);margin-bottom:18px}
.aguardando .u-badge{display:inline-block;background:var(--surface-3);
  border:1px solid var(--border);border-radius:999px;padding:8px 18px;
  font-size:13.5px;color:var(--ink-2)}
.aguardando .u-hint{margin-top:14px;font-size:12.5px;color:var(--ink-muted);max-width:440px;
  margin-left:auto;margin-right:auto}
.chip-pos{background:var(--surface-3);border:1px solid var(--border);border-radius:999px;
  padding:5px 12px;font-size:12px;color:var(--ink-2);white-space:nowrap}
.chip-pos b{color:var(--ink);font-variant-numeric:tabular-nums}
.btn{background:var(--surface);border:1px solid var(--border-2);border-radius:var(--r-sm);
  padding:7px 13px;cursor:pointer;color:var(--ink);font:13px var(--sans);
  transition:background .15s,border-color .15s}
.btn:hover{background:var(--surface-3);border-color:var(--ink-muted)}
.btn-pregao{border-color:var(--accent);color:var(--accent);font-weight:600}
.btn-pregao[aria-pressed="true"]{background:var(--accent);border-color:var(--accent);color:#fff}
[data-theme="dark"] .btn-pregao[aria-pressed="true"]{color:#0B1219}

.wrap{max-width:1200px;margin:0 auto;padding:22px 20px 72px}

/* abas (Capacidade / Planejamento) */
.tabs{display:flex;gap:4px;margin-bottom:18px;border-bottom:1px solid var(--border);
  overflow-x:auto;scrollbar-width:none;-ms-overflow-style:none}
.tab{background:none;border:0;border-bottom:2px solid transparent;padding:10px 16px 12px;
  cursor:pointer;font:14px var(--sans);color:var(--ink-muted);font-weight:600;
  white-space:nowrap;border-radius:8px 8px 0 0;transition:color .15s,border-color .15s,background .15s}
.tab:hover{color:var(--ink);background:var(--surface-2)}
.tab[aria-selected="true"]{color:var(--accent);border-bottom-color:var(--accent)}
/* aba de planejamento */
.pl-fim{white-space:nowrap}
.pl-dias{display:block;font-size:11px;font-weight:600;margin-top:1px}
.pl-dias.d-venc{color:var(--danger)}
.pl-dias.d-30{color:var(--warning)}
.pl-dias.d-ok{color:var(--ink-muted)}
.pl-obj{max-width:300px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:var(--ink-2)}
.pl-bandas{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:0 0 10px}
@media(max-width:640px){.pl-bandas{grid-template-columns:repeat(2,1fr)}}
.pl-card{display:flex;flex-direction:column;gap:3px;align-items:flex-start;text-align:left;
  background:var(--surface);border:1px solid var(--border-2);
  border-left:4px solid var(--bc,var(--ink-muted));border-radius:var(--r-sm);
  padding:11px 13px;cursor:pointer;transition:background .12s,box-shadow .12s;min-width:0;width:100%}
.pl-card:hover{background:var(--surface-3)}
.pl-card[aria-pressed="true"]{box-shadow:inset 0 0 0 2px var(--bc,var(--accent))}
.pl-card.b-30{--bc:var(--danger)}
.pl-card.b-90{--bc:var(--warning)}
.pl-card.b-180{--bc:color-mix(in srgb,var(--warning) 45%,var(--success))}
.pl-card.b-max{--bc:var(--success)}
.pl-card-n{font-size:26px;font-weight:800;line-height:1;font-variant-numeric:tabular-nums;color:var(--bc,var(--ink))}
.pl-card-lb{font-size:12px;color:var(--ink-muted);line-height:1.2}
.pl-card-cap{font-size:12.5px;font-weight:700;color:var(--ink-2);font-variant-numeric:tabular-nums}
.pl-bandas.tem-sel .pl-card:not([aria-pressed="true"]){opacity:.55}
.pl-ger{white-space:nowrap}
.pl-om{display:block;font-size:12px;font-weight:600;color:var(--ink-2);margin-top:1px}
.pl-papel{display:block;font-size:11px;font-weight:600;margin-top:1px}
.pl-papel.p-ger{color:var(--accent)}
.pl-papel.p-part{color:var(--ink-muted);font-weight:500}
.pl-papel.p-carona{color:var(--warning);font-weight:600}

/* ==================== SAG (PREENCHIMENTO SAG) ==================== */
.sag-kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:0 0 14px}
@media(max-width:1024px){.sag-kpis{grid-template-columns:repeat(2,1fr)}}
@media(max-width:600px){.sag-kpis{grid-template-columns:1fr}}
.sag-kpi-card{background:var(--surface);border:1px solid var(--border-2);border-radius:var(--r-sm);
  padding:14px 16px;display:flex;flex-direction:column;gap:3px;text-align:left;transition:background .15s,box-shadow .15s;min-width:0;width:100%}
.sag-kpi-card.sag-kpi-tot{border-left:4px solid var(--primary)}
.sag-kpi-card.sag-kpi-ger{border-left:4px solid var(--accent);cursor:pointer}
.sag-kpi-card.sag-kpi-part{border-left:4px solid #0070F3;cursor:pointer}
.sag-kpi-card.sag-kpi-carona{border-left:4px solid #d97706;cursor:pointer}
.sag-kpi-card:hover{background:var(--surface-3)}
.sag-kpi-card[aria-pressed="true"]{box-shadow:inset 0 0 0 2px var(--accent)}
.sag-kpi-val{font-size:21px;font-weight:800;font-variant-numeric:tabular-nums;line-height:1.1;color:var(--ink)}
.sag-kpi-lb{font-size:12.5px;font-weight:600;color:var(--ink-muted)}
.sag-kpi-sub{font-size:11.5px;color:var(--ink-muted);font-weight:500}

.sag-bloco{background:var(--surface);border:1px solid var(--border-2);border-radius:var(--r-sm);padding:16px;transition:opacity .15s;margin-bottom:18px}
.sag-bloco-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px;flex-wrap:wrap;gap:8px;padding-bottom:10px;border-bottom:1px solid var(--border-2)}
.sag-bloco-tit{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.sag-bloco-tit h3{margin:0;font-size:16px;font-weight:700;color:var(--ink)}
.sag-bloco-total{font-size:13.5px;font-weight:700;color:var(--ink);background:var(--surface-2);padding:5px 12px;border-radius:6px;border:1px solid var(--border)}

.sag-tag{display:inline-block;padding:3px 9px;border-radius:4px;font-size:11px;font-weight:700;letter-spacing:.3px;text-transform:uppercase}
.sag-tag-ger{background:color-mix(in srgb, var(--accent) 15%, transparent);color:var(--accent);border:1px solid color-mix(in srgb, var(--accent) 30%, transparent)}
.sag-tag-part{background:color-mix(in srgb, #0070F3 15%, transparent);color:#0070F3;border:1px solid color-mix(in srgb, #0070F3 30%, transparent)}
.sag-tag-carona{background:color-mix(in srgb, #d97706 16%, transparent);color:var(--warning);border:1px solid color-mix(in srgb, #d97706 35%, transparent)}

.tb-sag td.num{font-variant-numeric:tabular-nums;text-align:right}
.tb-sag td strong{font-weight:700}
.btn-copiar-linha{background:none;border:1px solid var(--border);border-radius:4px;padding:3px 7px;cursor:pointer;font-size:12px;color:var(--ink-muted);transition:background .12s,color .12s,border-color .12s}
.btn-copiar-linha:hover{background:var(--surface-3);color:var(--ink);border-color:var(--ink-muted)}

/* ---------------------------------------------------------------- hero */
.hero{background:var(--surface);border:1px solid var(--border);border-radius:var(--r);
  padding:26px 28px;box-shadow:var(--shadow);position:relative;overflow:hidden}
.hero::before{content:"";position:absolute;inset:0 auto 0 0;width:4px;background:var(--accent);transition:background .2s}
.hero-label{font-size:12.5px;text-transform:uppercase;letter-spacing:.08em;
  color:var(--ink-muted);font-weight:600}
/* Figura-herói: MESMA sans do resto (serifada seria decoração fora de marca)
   e figuras proporcionais (tabular deixa números grandes "soltos"). */
.hero-big{font-size:clamp(38px,6vw,54px);font-weight:700;letter-spacing:-.025em;
  line-height:1.05;margin:6px 0 4px;color:var(--ink);font-variant-numeric:proportional-nums}
.hero-cap{font-size:13px;color:var(--ink-muted);margin-bottom:16px}
/* Medidor de composição: 2px de superfície separando os segmentos (o branco
   separa, não uma borda desenhada). */
.meter{display:flex;gap:2px;height:12px;background:var(--track);
  border-radius:6px;overflow:hidden;max-width:640px}
.mseg{height:100%;transition:width .25s ease}
.mseg-vig{background:var(--success-fill)}
.mseg-v30{background:var(--warning-fill)}
.mleg{list-style:none;display:flex;gap:20px;flex-wrap:wrap;margin-top:10px;font-size:13px}
.mleg li{display:flex;align-items:center;gap:7px;color:var(--ink-2)}
.mleg b{color:var(--ink);font-variant-numeric:tabular-nums}
.key{width:10px;height:10px;border-radius:3px;flex:none}
.key-vig{background:var(--success-fill)} .key-v30{background:var(--warning-fill)}
.pills{margin-top:14px;display:none;align-items:center;gap:6px;flex-wrap:wrap}
.pills.on{display:flex}
.pills .lbl{font-size:12px;color:var(--ink-muted)}
.pill{background:var(--primary);color:#fff;border-radius:999px;padding:3px 11px;font-size:12px}
[data-theme="dark"] .pill{color:#0B1219}

/* ---------------------------------------------------------------- filtros */
.filtros{background:var(--surface);
  border:1px solid var(--border);border-radius:var(--r);padding:16px 18px;
  margin:16px 0;box-shadow:var(--shadow)}
.filtros-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px}
.fl{display:flex;flex-direction:column;gap:5px;min-width:0}
.fl>span{font-size:11.5px;font-weight:600;color:var(--ink-muted);
  text-transform:uppercase;letter-spacing:.04em}
.fl select,#busca,.cb-in{width:100%;background:var(--surface-2);color:var(--ink);
  border:1px solid var(--border-2);border-radius:var(--r-sm);padding:9px 11px;
  font:13.5px var(--sans);transition:border-color .15s}
.fl select:hover,#busca:hover,.cb-in:hover{border-color:var(--ink-muted)}
/* combobox pesquisável (input + lista filtrada) */
.cb{position:relative}
.cb-in{padding-right:30px;cursor:text;text-overflow:ellipsis}
.cb-in::placeholder{color:var(--ink-muted)}
.cb-clear{position:absolute;right:6px;top:50%;transform:translateY(-50%);
  width:22px;height:22px;border:0;background:none;color:var(--ink-muted);
  font-size:18px;line-height:1;cursor:pointer;border-radius:50%}
.cb-clear:hover{background:var(--surface-3);color:var(--ink)}
.cb-list{position:absolute;z-index:50;top:calc(100% + 4px);left:0;right:0;margin:0;
  padding:4px;list-style:none;max-height:280px;overflow-y:auto;
  background:var(--surface);border:1px solid var(--border-2);border-radius:var(--r-sm);
  box-shadow:var(--shadow-2)}
.cb-opt{padding:7px 9px;border-radius:6px;font-size:13px;cursor:pointer;
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:var(--ink)}
.cb-opt:hover{background:var(--surface-3)}
.cb-opt[aria-selected="true"]{background:color-mix(in srgb,var(--accent) 16%,transparent);
  font-weight:600}
.cb-vazio{padding:8px 9px;font-size:12.5px;color:var(--ink-muted)}
.frow2{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-top:13px}
#busca{flex:1;min-width:200px}
/* Controle segmentado (status) — visualmente distinto dos dropdowns */
.seg{display:inline-flex;background:var(--surface-3);border:1px solid var(--border);
  border-radius:999px;padding:3px;gap:2px}
.seg button{background:none;border:0;border-radius:999px;padding:6px 14px;cursor:pointer;
  font:12.5px var(--sans);color:var(--ink-2);transition:background .15s,color .15s}
.seg button:hover{color:var(--ink)}
.seg button[aria-pressed="true"]{background:var(--primary);color:#fff;font-weight:600}
[data-theme="dark"] .seg button[aria-pressed="true"]{color:#0B1219}

/* ---------------------------------------------------------------- KPIs (Padrão Tremor & IBM Carbon) */
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:14px;margin:16px 0}
.kpi{position:relative;background:var(--surface);border:1px solid var(--border);border-radius:var(--r);
  padding:16px 18px;box-shadow:var(--shadow);transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}
.kpi:hover{transform:translateY(-2px);border-color:var(--border-2);box-shadow:var(--shadow-2)}
.kpi .lbl{font-size:11.5px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;color:var(--ink-muted)}
.kpi .v{font-size:26px;font-weight:700;letter-spacing:-.02em;margin-top:3px;
  font-variant-numeric:tabular-nums;font-feature-settings:"tnum" 1}
.kpi .v.warn{color:var(--warning)} .kpi .v.bad{color:var(--danger)}
.kpi .hint{font-size:11.5px;color:var(--ink-muted);margin-top:4px}

/* ---------------------------------------------------------------- cards */
.card{background:var(--surface);border:1px solid var(--border);border-radius:var(--r);
  padding:20px 22px;box-shadow:var(--shadow);min-width:0}
.card h2{font-family:var(--serif);font-size:17px;font-weight:600;margin-bottom:3px}
.card .cap{font-size:12.5px;color:var(--ink-muted);margin-bottom:16px}
/* min-width:0 nos itens: sem isso, o min-width:auto do grid impede o card de
   encolher abaixo do conteúdo e a PÁGINA rola na horizontal (o certo é a
   tabela rolar dentro do próprio container). */
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin:16px 0}
.grid2>*{min-width:0}
@media(max-width:860px){.grid2{grid-template-columns:1fr}}

/* ---------------------------------------------------------------- barras
   Visualização Analítica: Direct Labeling, Percentual do Todo e Pódio Top 3 */
.brow{display:grid;grid-template-columns:minmax(100px,160px) 1fr 92px;gap:12px;
  align-items:center;padding:5px 8px;margin:0 -6px;border-radius:var(--r-sm);
  cursor:pointer;transition:background .15s}
.brow:hover,.brow:focus-visible{background:var(--surface-3)}
.brow:active{background:var(--track)}
.blabel{font-size:12.5px;color:var(--ink-2);white-space:nowrap;overflow:hidden;
  text-overflow:ellipsis;display:flex;align-items:center;gap:4px}
.rank-pos{font-size:10px;font-weight:700;padding:1px 5px;border-radius:4px;
  background:var(--surface-3);color:var(--ink-muted);line-height:1.2;flex:none}
.rank-1{background:rgba(200,144,30,.15);color:#B5822B;border:1px solid rgba(200,144,30,.35)}
.rank-2{background:rgba(100,116,139,.12);color:var(--ink-2);border:1px solid rgba(100,116,139,.25)}
.rank-3{background:rgba(180,83,9,.12);color:#B45309;border:1px solid rgba(180,83,9,.25)}
.btrack{background:var(--track);border-radius:0 6px 6px 0;height:14px;overflow:hidden}
.bfill{height:100%;background:var(--primary);border-radius:0 4px 4px 0;
  transition:width .25s ease}
.bfill-top{background:var(--primary-600, #2563EB);filter:saturate(1.2)}
.brow:hover .bfill{filter:brightness(1.12)}
.bval{font-size:12px;text-align:right;color:var(--ink-2);
  font-variant-numeric:tabular-nums;white-space:nowrap;display:flex;flex-direction:column;
  align-items:flex-end;line-height:1.2}
.bval-num{font-weight:600}
.bval-pct{font-size:10px;color:var(--ink-muted);font-weight:500}
.vazio{color:var(--ink-muted);font-size:13px;padding:14px 0;text-align:center}

/* ---------------------------------------------------------------- tabelas */
.tblwrap{overflow-x:auto;max-width:100%;-webkit-overflow-scrolling:touch}
table{width:100%;border-collapse:collapse;font-size:12.5px}
th,td{padding:8px 9px;border-bottom:1px solid var(--border);text-align:left;vertical-align:top}
thead th{position:sticky;top:0;background:var(--surface);z-index:1;
  color:var(--ink-muted);font-weight:600;white-space:nowrap;cursor:pointer;
  user-select:none;border-bottom:1.5px solid var(--border-2)}
thead th:hover{color:var(--ink)}
tbody tr:hover{background:var(--surface-2)}
#tb tbody tr,#tbPlan tbody tr,#tbSagGer tbody tr[data-key],#tbSagPart tbody tr[data-key],#tbSagCarona tbody tr[data-key],#tbVenc tr[data-key]{cursor:pointer}
#tb tbody tr:focus-visible,#tbPlan tbody tr:focus-visible,#tbSagGer tbody tr[data-key]:focus-visible,#tbSagPart tbody tr[data-key]:focus-visible,#tbSagCarona tbody tr[data-key]:focus-visible,#tbVenc tr[data-key]:focus-visible{outline:2px solid var(--accent);outline-offset:-2px}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
/* ---- modal de detalhes (clique na linha) ---- */
.modal-bg{position:fixed;inset:0;z-index:80;background:rgba(8,14,22,.55);
  display:flex;align-items:flex-start;justify-content:center;padding:5vh 16px;
  overflow-y:auto;-webkit-overflow-scrolling:touch}
.modal-bg[hidden]{display:none}
.modal{position:relative;background:var(--surface);color:var(--ink);
  border:1px solid var(--border-2);border-radius:14px;max-width:760px;width:100%;
  box-shadow:0 24px 60px rgba(0,0,0,.4);padding:22px 24px 26px}
.modal-x{position:absolute;top:12px;right:12px;width:34px;height:34px;border-radius:9px;
  border:1px solid var(--border-2);background:var(--surface-3);color:var(--ink-muted);
  font-size:15px;cursor:pointer;line-height:1}
.modal-x:hover{color:var(--ink);background:var(--surface)}
.modal h3{font-family:var(--sans);font-size:19px;margin:0 34px 3px 0;line-height:1.25}
.modal .m-sub{color:var(--ink-muted);font-size:13px;margin:0 0 16px}
.m-grid{display:grid;grid-template-columns:1fr 1fr;gap:12px 22px;margin:0 0 6px}
@media(max-width:560px){.m-grid{grid-template-columns:1fr}}
.m-f{min-width:0}
.m-f .k{display:block;font-size:11px;text-transform:uppercase;letter-spacing:.03em;
  color:var(--ink-muted);font-weight:600;margin-bottom:2px}
.m-f .v{display:block;font-size:14px;color:var(--ink);overflow-wrap:anywhere}
.m-f.wide{grid-column:1/-1}
.m-sec{margin:18px 0 8px;font-size:12px;font-weight:700;text-transform:uppercase;
  letter-spacing:.04em;color:var(--ink-muted);border-top:1px solid var(--border);padding-top:14px}
.modal .tblwrap{max-height:44vh;overflow:auto}
.modal table{font-size:12px}
.m-badge{display:inline-block;padding:2px 9px;border-radius:999px;font-size:12px;font-weight:600}
.modal.modal-wide{max-width:1040px}
.m-actions{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:14px}
.m-kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin-bottom:14px}
@media(max-width:740px){.m-kpis{grid-template-columns:repeat(2,1fr)}}
@media(max-width:460px){.m-kpis{grid-template-columns:1fr}}
.m-kpi{background:var(--surface-2);border:1px solid var(--border);border-radius:10px;padding:10px 12px}
.m-kpi .k{display:block;font-size:10.5px;font-weight:700;text-transform:uppercase;color:var(--ink-muted);margin-bottom:2px}
.m-kpi .v{display:block;font-size:16px;font-weight:800;color:var(--ink);font-variant-numeric:tabular-nums;overflow-wrap:anywhere}
.m-kpi .s{display:block;font-size:11px;color:var(--ink-muted);margin-top:2px}
.m-forn-list{display:flex;flex-direction:column;gap:8px}
.m-forn-item{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;padding:8px 12px;border-radius:8px;background:var(--surface-2);border:1px solid var(--border)}
.m-forn-info{min-width:0;flex:1}
.m-forn-nome{font-size:13px;font-weight:700;color:var(--ink);overflow-wrap:anywhere}
.m-forn-meta{font-size:11.5px;color:var(--ink-muted)}
.m-items-toolbar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:10px}
.m-items-busca{flex:1;min-width:190px;background:var(--surface-2);color:var(--ink);border:1px solid var(--border-2);border-radius:8px;padding:7px 10px;font-size:13px}
.m-modal-tb tbody tr{cursor:pointer}
.m-badge.p-ger{background:color-mix(in srgb,var(--accent) 15%,transparent);color:var(--accent)}
.m-badge.p-part{background:var(--surface-3);color:var(--ink-muted)}
.m-badge.p-carona{background:color-mix(in srgb,#d97706 16%,transparent);color:var(--warning)}
.m-link{display:inline-flex;align-items:center;gap:6px;margin-top:4px;font-weight:600;color:var(--accent)}
td.desc{max-width:270px;color:var(--ink-2)}
td.forn{max-width:160px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:var(--ink-2)}
td.cat{white-space:nowrap;font-size:11.5px;color:var(--ink-muted)}
td.nd{white-space:nowrap;font-variant-numeric:tabular-nums;font-size:11.5px;color:var(--ink-muted)}
/* Status: cor + ÍCONE + rótulo (nunca cor sozinha) */
.tag{display:inline-flex;align-items:center;gap:5px;border-radius:999px;
  padding:2px 9px;font-size:11px;white-space:nowrap;font-weight:500}
.tag-vig{background:color-mix(in srgb,var(--success) 14%,transparent);color:var(--success)}
.tag-v30{background:color-mix(in srgb,var(--warning) 16%,transparent);color:var(--warning)}
.tag-venc{background:color-mix(in srgb,var(--danger) 14%,transparent);color:var(--danger)}
.tag-semata{background:var(--surface-3);color:var(--ink-muted)}
.tbl-foot{display:flex;justify-content:center;margin-top:14px}
a{color:var(--primary-ink)} a:hover{text-decoration:underline}
.spark-leg{display:flex;justify-content:space-between;font-size:11.5px;
  color:var(--ink-muted);margin-top:4px;font-variant-numeric:tabular-nums}

/* ---------------------------------------------------------------- tooltip */
.tip{position:fixed;z-index:60;pointer-events:none;opacity:0;transition:opacity .12s;
  background:var(--ink);color:var(--bg);border-radius:var(--r-sm);padding:8px 11px;
  font-size:12.5px;box-shadow:var(--shadow-2);max-width:280px}
.tip.on{opacity:1}
.tip .tv{font-weight:700;font-size:14px;display:block}
.tip .tl{color:var(--ink-muted);display:block;margin-top:1px}
[data-theme="dark"] .tip{background:#E7EDF4;color:#0B1219}
[data-theme="dark"] .tip .tl{color:#42505F}

footer{margin-top:30px;font-size:12px;color:var(--ink-muted);text-align:center;line-height:1.7}
.sr{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}

/* ---------------------------------------------------------------- impressão */
@media print{
  .hdr,.filtros,.tbl-foot,.btn,.seg,.tip{display:none!important}
  body{background:#fff;color:#000;font-size:10pt}
  .card,.hero,.kpi{box-shadow:none;border:1px solid #999;break-inside:avoid}
  .grid2{grid-template-columns:1fr 1fr}
  .tblwrap{overflow:visible} thead th{position:static}
  a{text-decoration:none;color:#000}
}

/* ==========================================================================
   ENGENHARIA GOVTECH: CORREÇÃO DE BOTÕES, CONTROLES & 7 ESTADOS DE UI
   ========================================================================== */
button, .btn, .omds, .tab, .chip-pos, .modal-x, .flt-select, .flt-input {
  display: inline-flex !important;
  align-items: center !important;
  justify-content: center !important;
  gap: 0.5rem !important;
  white-space: nowrap !important;
  line-height: 1 !important;
  transition: transform var(--tr-fast, 150ms), background-color var(--tr-fast), border-color var(--tr-fast), box-shadow var(--tr-fast), color var(--tr-fast) !important;
}

button:active, .btn:active {
  transform: translateY(1px) !important;
}

button:focus-visible, .btn:focus-visible, .tab:focus-visible, .omds:focus-visible {
  outline: 2px solid var(--primary, #1C4A73) !important;
  outline-offset: 2px !important;
  box-shadow: 0 0 0 4px rgba(28, 74, 115, 0.2) !important;
}

button:disabled, .btn:disabled {
  opacity: 0.5 !important;
  cursor: not-allowed !important;
}

button[aria-busy="true"], .btn[aria-busy="true"] {
  cursor: wait !important;
  opacity: 0.75 !important;
}

@media (max-width: 768px) {
  button, .btn, .tab, .omds {
    min-height: 48px !important;
    padding: 0.65rem 1rem !important;
  }
}

</style>
  <link rel="stylesheet" href="design-tokens.css">
  <script src="%%UI_BASE%%v1/bcms-tema.js" defer></script>
</head>
<body>
<div class="bcms-bar" aria-hidden="true"></div>

<header class="hdr">
  <div class="hdr-in">
    <div class="hdr-l">
      <img class="emblema" id="emblema" src="%%EMBLEMA%%" alt="Brasão %%UNIDADE_CURTA%%"
           onerror="this.style.visibility='hidden'">
      <div>
        <h1>Capacidade de Empenho</h1>
        <p class="sub"><span id="uNome">%%UNIDADE%%</span> · <span id="uUasg">UASG %%UASG%%</span></p>
      </div>
    </div>
    <div class="hdr-r">
      <span class="chip-pos">Posição <b>%%POSICAO%%</b></span>
      <button class="btn" id="btTheme" type="button" data-bcms-tema aria-label="Alternar tema claro/escuro">◐ Tema</button>
    </div>
  </div>
</header>

<nav class="omds-nav" aria-label="Trocar de organização militar">
  <div class="omds-nav-in">%%OMDS_NAV%%</div>
</nav>

<main class="wrap">
  <section class="aguardando" id="semColeta" aria-live="polite">
    <img id="scEmblema" src="" alt="" onerror="this.style.display='none'">
    <h2 id="scNome"></h2>
    <p class="u-uasg" id="scUasg"></p>
    <span class="u-badge">⏳ Pregões desta OM ainda não coletados</span>
    <p class="u-hint">Assim que o robô extrator coletar as atas desta unidade,
      o painel de capacidade de empenho aparecerá aqui automaticamente.</p>
  </section>

  <div id="painel">
  <nav class="tabs" role="tablist" aria-label="Seções">
    <button class="tab" id="tabCap" role="tab" aria-selected="true"
            aria-controls="tab-capacidade">Capacidade de empenho</button>
    <button class="tab" id="tabPlan" role="tab" aria-selected="false"
            aria-controls="tab-planejamento">📅 Planejamento · atas vencendo</button>
    <button class="tab" id="tabSag" role="tab" aria-selected="false"
            aria-controls="tab-sag">📋 Preenchimento Sag</button>
  </nav>

  <div id="tab-capacidade" role="tabpanel">
  <section class="hero" aria-labelledby="heroLabel">
    <p class="hero-label" id="heroLabel">Capacidade de empenho disponível</p>
    <p class="hero-big" id="heroBig">%%CAP_TOTAL%%</p>
    <p class="hero-cap">Saldo das atas × valor unitário registrado — o quanto ainda
      pode ser empenhado sem nova licitação.</p>
    <div class="meter" role="img" id="meter"
         aria-label="Composição: vigentes e vencendo em até 30 dias">
      <div class="mseg mseg-vig" id="segVig" style="width:%%PCT_VIG_M%%%"></div>
      <div class="mseg mseg-v30" id="segV30" style="width:%%PCT_V30_M%%%"></div>
    </div>
    <ul class="mleg">
      <li><span class="key key-vig" aria-hidden="true"></span>Vigentes <b id="heroVig">%%CAP_VIG%%</b></li>
      <li><span class="key key-v30" aria-hidden="true"></span>Vencem em ≤30 dias
        <b id="heroV30">%%CAP_V30%%</b> <span class="muted">(<span id="heroPct">%%PCT_V30%%</span>)</span></li>
    </ul>
    <div class="pills" id="ativo"><span class="lbl">Filtros:</span><span id="ativoPills"></span></div>
  </section>

  <section class="kpis">
    <div class="kpi"><div class="lbl">Itens com saldo</div>
      <div class="v" id="kItens">%%N_ITENS%%</div>
      <div class="hint">linhas de ata disponíveis</div></div>
    <div class="kpi"><div class="lbl">Pregões</div>
      <div class="v" id="kPregoes">%%N_PREGOES%%</div>
      <div class="hint">com saldo remanescente</div></div>
    <div class="kpi"><div class="lbl">Vence em ≤30 dias</div>
      <div class="v warn" id="kV30">%%CAP_V30%%</div>
      <div class="hint">usar ou perder</div></div>
    <div class="kpi"><div class="lbl">Já perdido</div>
      <div class="v bad" id="kVenc">%%CAP_VENC%%</div>
      <div class="hint">saldo em atas vencidas</div></div>
  </section>

  <div class="grid2">
    <section class="card">
      <h2>Onde está a capacidade</h2>
      <p class="cap">Por tipo de material ou serviço — 12 maiores · <b>clique para filtrar</b></p>
      <div id="barCat">%%BARRAS_CAT%%</div>
    </section>
    <section class="card">
      <h2>Por pregão</h2>
      <p class="cap">UASG gerenciadora · número — 12 maiores · <b>clique para filtrar</b></p>
      <div id="barPg">%%BARRAS_PREGAO%%</div>
    </section>
  </div>

  <div class="grid2">
    <section class="card">
      <h2>Vencendo em até 60 dias</h2>
      <p class="cap">Prioridade de empenho antes da perda do saldo</p>
      <div class="tblwrap"><table>
        <thead><tr><th>Fim vigência</th><th>Pregão</th><th class="num">Itens</th>
        <th class="num">Capacidade</th></tr></thead>
        <tbody id="tbVenc">%%VENC60%%</tbody>
      </table></div>
    </section>
    <section class="card">
      <h2>Evolução</h2>
      <p class="cap">Capacidade total a cada atualização</p>
      %%SPARK%%
    </section>
  </div>

  

  <section class="filtros" aria-label="Filtros">
    <div class="filtros-grid">
      %%SEL_CAT%%
      %%SEL_ND%%
      %%SEL_PG%%
      %%SEL_FORN%%
      %%SEL_TP%%
    </div>
    <div class="frow2">
      <input id="busca" type="search" placeholder="Buscar item, fornecedor, pregão…"
             aria-label="Buscar no texto dos itens">
      <button class="btn" id="btLimpar">Limpar filtros</button>
    </div>
    <p class="sr" id="vivo" role="status" aria-live="polite"></p>
  </section>

  <section class="card">
    <h2>Itens <span class="cap" id="cont" style="font-family:var(--sans)"></span></h2>
    <p class="cap"><b>Clique numa linha</b> para ver todos os detalhes do item ·
      clique nos títulos para ordenar · ↗ abre o item no Compras.gov.br. Atas já
      vencidas não são listadas.</p>
    <div class="frow2" style="margin:0 0 14px;align-items:center">
      <div class="seg" id="segSit" role="group" aria-label="Situação da ata (filtra apenas esta lista)">
        <button data-f="ativos" aria-pressed="true">Válidas</button>
        <button data-f="v30" aria-pressed="false">≤30 dias</button>
        <button data-f="all" aria-pressed="false">Todas</button>
      </div>
      <button class="btn btn-pregao" id="btPregao" aria-pressed="false" hidden>Mostrar todos os itens do pregão</button>
      <span class="cap" style="margin:0">Vigentes e vencendo — sem as vencidas.</span>
      <button type="button" class="btn" id="btCsvItens" style="margin-left:auto"
              title="Baixar em Excel (.xlsx) a tabela com o filtro atual">⬇ Exportar Excel</button>
    </div>
    <div class="tblwrap">
      <table id="tb">
        <thead><tr>
          <th>Pregão</th><th>Ger.</th><th class="num">Item</th><th>Descrição</th>
          <th>Categoria</th><th>ND sug.</th><th>Fornecedor</th><th>Fim vig.</th>
          <th>Situação</th><th class="num">Saldo</th><th class="num">Vlr. unit.</th>
          <th class="num">Valor total</th><th><span class="sr">Link</span></th>
        </tr></thead>
        <tbody>
%%TABELA%%
        </tbody>
      </table>
    </div>
    <p class="vazio" id="semResultado" style="display:none">
      Nenhum item para esta combinação de filtros.</p>
    <div class="tbl-foot"><button class="btn" id="btMais" style="display:none"></button></div>
  </section>
  </div><!-- /tab-capacidade -->

  <div id="tab-planejamento" role="tabpanel" hidden>
    <section class="hero" style="--accent:var(--warning-fill)">
      <p class="hero-label">Planejamento de novas licitações</p>
      <p class="hero-big" id="planTitulo" style="font-size:clamp(26px,4vw,34px)">—</p>
      <p class="hero-cap">Atas vencendo, agrupadas por pregão e ordenadas pelo
        vencimento mais próximo. Use para o setor se antecipar e abrir novos
        pregões antes que o registro de preços expire.</p>
    </section>

    <section class="card">
      <div class="pl-bandas" id="planBandas" role="group"
           aria-label="Resumo por prazo — clique para filtrar a lista">
        <button type="button" class="pl-card b-30" data-band="b30" aria-pressed="false">
          <span class="pl-card-n" data-n>0</span>
          <span class="pl-card-lb">vencendo em ≤30 dias</span>
          <span class="pl-card-cap" data-cap>—</span></button>
        <button type="button" class="pl-card b-90" data-band="b90" aria-pressed="false">
          <span class="pl-card-n" data-n>0</span>
          <span class="pl-card-lb">vencem em 31–90 dias</span>
          <span class="pl-card-cap" data-cap>—</span></button>
        <button type="button" class="pl-card b-180" data-band="b180" aria-pressed="false">
          <span class="pl-card-n" data-n>0</span>
          <span class="pl-card-lb">vencem em 91–180 dias</span>
          <span class="pl-card-cap" data-cap>—</span></button>
        <button type="button" class="pl-card b-max" data-band="bmax" aria-pressed="false">
          <span class="pl-card-n" data-n>0</span>
          <span class="pl-card-lb">vigentes &gt; 180 dias</span>
          <span class="pl-card-cap" data-cap>—</span></button>
      </div>
      <div class="frow2" style="margin:0 0 8px;align-items:center">
        <div class="seg" id="planPapel" role="group" aria-label="Papel do BCMS no pregão">
          <button data-p="all" aria-pressed="true">Todos</button>
          <button data-p="ger" aria-pressed="false">Gerenciador</button>
          <button data-p="part" aria-pressed="false">Participante</button>
          <button data-p="carona" aria-pressed="false">Adesão / Carona</button>
        </div>
        <span class="cap" style="margin:0" id="planResumo"></span>
        <button type="button" class="btn" id="btPlanCsv" style="margin-left:auto"
                title="Baixar a lista visível em Excel (.xlsx)">⬇ Exportar Excel</button>
      </div>
      <p class="cap">Cartões acima resumem os pregões por prazo — <b>clique</b> em um
        para filtrar a lista (clique de novo para ver todos). <b>Gerencia</b> = o BCMS
        conduz o pregão (precisa abrir a nova licitação); <b>participa</b> = carona de
        pregão de outra OM. O "objeto" é resumido pelas categorias dos itens (o
        Compras.gov não traz o objeto do pregão). Clique nos títulos para ordenar.</p>
      <div class="tblwrap">
        <table id="tbPlan">
          <thead><tr>
            <th>Vencimento</th><th>Pregão</th><th>Ger.</th><th>Objeto (categorias)</th>
            <th class="num">Itens</th><th class="num">Capacidade</th><th>Fornecedor</th>
          </tr></thead>
          <tbody>
%%TABELA_PLANEJ%%
          </tbody>
        </table>
      </div>
      <p class="vazio" id="planVazio" style="display:none">
        Nenhuma ata vencendo neste horizonte.</p>
    </section>
  </div><!-- /tab-planejamento -->

  <div id="tab-sag" role="tabpanel" hidden>
    <section class="hero" style="--accent:var(--primary)">
      <p class="hero-label">Sistema de Acompanhamento da Gestão (SAG)</p>
      <p class="hero-big" id="sagTitulo" style="font-size:clamp(26px,4vw,34px)">%%TOT_SAG_GERAL%%</p>
      <p class="hero-cap">Consolidado para prestação de contas no SAG, separado por papel: <b>Gerenciadores</b> (total homologado), <b>Participantes</b> (cota IRP) e <b>Adesões / Caronas</b> (cotas aderidas em atas de outras OMs).</p>
    </section>

    <section class="card">
      <div class="sag-kpis" role="group" aria-label="Resumo SAG">
        <div class="sag-kpi-card sag-kpi-tot">
          <span class="sag-kpi-val" id="sagCardTotVal">%%TOT_SAG_GERAL%%</span>
          <span class="sag-kpi-lb">Total Mapeado SAG</span>
          <span class="sag-kpi-sub" id="sagCardTotQtd">%%N_SAG_TOTAL%% pregões no painel</span>
        </div>
        <button type="button" class="sag-kpi-card sag-kpi-ger" id="cardFiltroGer" data-papel="ger" aria-pressed="false"
                title="Filtrar apenas pregões gerenciadores">
          <span class="sag-kpi-val" id="sagCardGerVal">%%TOT_SAG_GER%%</span>
          <span class="sag-kpi-lb">👑 Gerenciador (Pregão Total)</span>
          <span class="sag-kpi-sub" id="sagCardGerQtd">%%N_SAG_GER%% pregões gerenciados</span>
        </button>
        <button type="button" class="sag-kpi-card sag-kpi-part" id="cardFiltroPart" data-papel="part" aria-pressed="false"
                title="Filtrar apenas pregões participantes (IRP)">
          <span class="sag-kpi-val" id="sagCardPartVal">%%TOT_SAG_PART%%</span>
          <span class="sag-kpi-lb">🤝 Participante (Cota IRP)</span>
          <span class="sag-kpi-sub" id="sagCardPartQtd">%%N_SAG_PART%% participações</span>
        </button>
        <button type="button" class="sag-kpi-card sag-kpi-carona" id="cardFiltroCarona" data-papel="carona" aria-pressed="false"
                title="Filtrar apenas adesões / caronas">
          <span class="sag-kpi-val" id="sagCardCaronaVal">%%TOT_SAG_CARONA%%</span>
          <span class="sag-kpi-lb">🚗 Adesão / Carona (Cota Aderida)</span>
          <span class="sag-kpi-sub" id="sagCardCaronaQtd">%%N_SAG_CARONA%% adesões</span>
        </button>
      </div>

      <div class="frow2" style="margin:16px 0 10px;align-items:center;flex-wrap:wrap;gap:8px">
        <div class="seg" id="sagPapel" role="group" aria-label="Filtrar por papel">
          <button data-p="all" aria-pressed="true">Todos (%%N_SAG_TOTAL%%)</button>
          <button data-p="ger" aria-pressed="false">👑 Gerenciadores (%%N_SAG_GER%%)</button>
          <button data-p="part" aria-pressed="false">🤝 Participantes (%%N_SAG_PART%%)</button>
          <button data-p="carona" aria-pressed="false">🚗 Adesão / Carona (%%N_SAG_CARONA%%)</button>
        </div>

        <div class="seg" id="sagAno" role="group" aria-label="Filtrar por ano">
          <button data-ano="all" aria-pressed="true">Todos Anos</button>
          <button data-ano="2026" aria-pressed="false">2026</button>
          <button data-ano="2025" aria-pressed="false">2025</button>
          <button data-ano="2024" aria-pressed="false">2024</button>
        </div>

        <input id="sagBusca" type="search" placeholder="Buscar nº pregão, objeto, gerenciador…"
               style="max-width:280px;flex:1" aria-label="Buscar na tabela SAG">

        <div style="margin-left:auto;display:flex;gap:8px">
          <button type="button" class="btn" id="btSagCopiar"
                  title="Copiar linhas visíveis tabuladas para colar direto no Excel do SAG">📋 Copiar Tabela</button>
          <button type="button" class="btn" id="btSagExcel"
                  title="Baixar lista visível em planilha Excel (.xlsx)">⬇ Exportar Excel</button>
        </div>
      </div>

      <p class="cap" id="sagAvisoFiltro">
        <b>Clique em qualquer pregão</b> para abrir o dossiê completo com todas as informações disponíveis. Clique nos títulos das colunas para ordenar.
      </p>

      <!-- BLOCO 1: GERENCIADORES -->
      <div id="sagBlocoGer" class="sag-bloco">
        <div class="sag-bloco-hdr">
          <div class="sag-bloco-tit">
            <span class="sag-tag sag-tag-ger">👑 Gerenciador</span>
            <h3>Pregões Gerenciados pela Unidade</h3>
            <span class="cap" style="margin:0">(Total homologado global do certame)</span>
          </div>
          <span class="sag-bloco-total" id="sagSubtotalGer">Total: %%TOT_SAG_GER%% (%%N_SAG_GER%%)</span>
        </div>
        <div class="tblwrap">
          <table id="tbSagGer" class="tb-sag">
            <thead><tr>
              <th style="width:130px">Pregão</th>
              <th>Objeto do Pregão</th>
              <th class="num" style="width:85px">Itens</th>
              <th class="num" style="width:175px">Total Homologado (R$)</th>
              <th style="width:115px">Vigência</th>
              <th style="width:110px">Status</th>
              <th style="width:55px;text-align:center">Copiar</th>
            </tr></thead>
            <tbody>
%%TABELA_SAG_GER%%
            </tbody>
          </table>
        </div>
      </div>

      <!-- BLOCO 2: PARTICIPANTES -->
      <div id="sagBlocoPart" class="sag-bloco" style="margin-top:20px">
        <div class="sag-bloco-hdr">
          <div class="sag-bloco-tit">
            <span class="sag-tag sag-tag-part">🤝 Participante</span>
            <h3>Pregões com Participação da Unidade (IRP)</h3>
            <span class="cap" style="margin:0">(Cota de participação autorizada da OM)</span>
          </div>
          <span class="sag-bloco-total" id="sagSubtotalPart">Total: %%TOT_SAG_PART%% (%%N_SAG_PART%%)</span>
        </div>
        <div class="tblwrap">
          <table id="tbSagPart" class="tb-sag">
            <thead><tr>
              <th style="width:130px">Pregão</th>
              <th style="width:150px">Gerenciador</th>
              <th>Objeto do Pregão</th>
              <th class="num" style="width:85px">Itens Cota</th>
              <th class="num" style="width:175px">Cota OM (R$)</th>
              <th style="width:115px">Vigência</th>
              <th style="width:110px">Status</th>
              <th style="width:55px;text-align:center">Copiar</th>
            </tr></thead>
            <tbody>
%%TABELA_SAG_PART%%
            </tbody>
          </table>
        </div>
      </div>

      <!-- BLOCO 3: ADESÃO / CARONA -->
      <div id="sagBlocoCarona" class="sag-bloco" style="margin-top:20px">
        <div class="sag-bloco-hdr">
          <div class="sag-bloco-tit">
            <span class="sag-tag sag-tag-carona">🚗 Adesão / Carona</span>
            <h3>Pregões por Adesão à Ata (Carona)</h3>
            <span class="cap" style="margin:0">(Cota aderida em ata de outra unidade)</span>
          </div>
          <span class="sag-bloco-total" id="sagSubtotalCarona">Total: %%TOT_SAG_CARONA%% (%%N_SAG_CARONA%%)</span>
        </div>
        <div class="tblwrap">
          <table id="tbSagCarona" class="tb-sag">
            <thead><tr>
              <th style="width:130px">Pregão</th>
              <th style="width:150px">Gerenciador</th>
              <th>Objeto do Pregão</th>
              <th class="num" style="width:85px">Itens Aderidos</th>
              <th class="num" style="width:175px">Valor Adesão (R$)</th>
              <th style="width:115px">Vigência</th>
              <th style="width:110px">Status</th>
              <th style="width:55px;text-align:center">Copiar</th>
            </tr></thead>
            <tbody>
%%TABELA_SAG_CARONA%%
            </tbody>
          </table>
        </div>
      </div>

      <p class="vazio" id="sagVazio" style="display:none">
        Nenhum pregão encontrado para os filtros selecionados.</p>
    </section>
  </div><!-- /tab-sag -->

  </div><!-- /painel -->

  <footer>
    Dados extraídos do Compras.gov.br pelo Robô Extrator de Pregões.<br>
    Gerado em %%GERADO%% · Capacidade = Qtd. Saldo × Valor Unitário das atas registradas.<br>
    A Natureza de Despesa é <b>sugerida automaticamente</b> pela descrição do item — confira antes de empenhar.
  </footer>
</main>

<div class="tip" id="tip" role="tooltip" aria-hidden="true"></div>

<div class="modal-bg" id="modal" hidden>
  <div class="modal" role="dialog" aria-modal="true" aria-labelledby="modalTit">
    <button class="modal-x" id="modalX" aria-label="Fechar detalhes">✕</button>
    <div id="modalBody"></div>
  </div>
</div>

<script>
(function(){
  "use strict";
  // Tema gerenciado por ui/v1/bcms-tema.js + ui/ponte/bcms-ponte-legado.js

  // Troca de OMDS: cada unidade é uma PÁGINA (index.html / <slug>.html), já
  // pronta no servidor (tema, brasão, dados). Os brasões são links <a> — a
  // navegação normal do navegador cuida da troca; nada a fazer aqui via JS.

  var LOTE=120;                       // linhas renderizadas por vez
  var tb=document.getElementById('tb'), corpo=tb.tBodies[0];
  var dados=[].slice.call(corpo.rows).map(function(tr){
    return {tr:tr, st:tr.dataset.st, cat:tr.dataset.cat, nd:tr.dataset.nd,
            pg:tr.dataset.pg, tipo:tr.dataset.tipo, forn:tr.dataset.forn||'',
            key:tr.dataset.key,
            cap:parseFloat(tr.dataset.cap)||0, saldo:parseFloat(tr.dataset.saldo)||0,
            fim:parseFloat(tr.dataset.fimts)||0, txt:tr.textContent.toLowerCase()};
  });
  var fCat=document.getElementById('fCat'), fNd=document.getElementById('fNd'),
      fPg=document.getElementById('fPg'), fTp=document.getElementById('fTp'),
      fForn=document.getElementById('fForn'),
      busca=document.getElementById('busca'), btMais=document.getElementById('btMais'),
      btPregao=document.getElementById('btPregao'),
      status='ativos', verTudo=false, verTudoKey='', mostrando=LOTE, filtrados=[];

  function brl(v){return v.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});}

  // ===== gerador de .xlsx (Excel real) em JS puro — o xlsx é um ZIP de XMLs =====
  function _crc32(buf){
    var t=_crc32.t; if(!t){t=_crc32.t=[];for(var n=0;n<256;n++){var c=n;for(var k=0;k<8;k++)c=c&1?(0xEDB88320^(c>>>1)):(c>>>1);t[n]=c>>>0;}}
    var crc=-1; for(var i=0;i<buf.length;i++) crc=(crc>>>8)^t[(crc^buf[i])&255]; return (crc^-1)>>>0;
  }
  function _u8(s){return new TextEncoder().encode(s);}
  function _zip(files){                      // STORE (sem compressão); Excel lê ok
    var parts=[],cen=[],off=0;
    function u16(n){return [n&255,(n>>8)&255];}
    function u32(n){return [n&255,(n>>8)&255,(n>>16)&255,(n>>24)&255];}
    files.forEach(function(f){
      var nm=_u8(f.name),crc=_crc32(f.data),sz=f.data.length,lho=off;
      var lh=new Uint8Array([].concat(u32(0x04034b50),u16(20),u16(0),u16(0),u16(0),u16(0),u32(crc),u32(sz),u32(sz),u16(nm.length),u16(0)));
      parts.push(lh,nm,f.data); off+=lh.length+nm.length+sz;
      cen.push(new Uint8Array([].concat(u32(0x02014b50),u16(20),u16(20),u16(0),u16(0),u16(0),u16(0),u32(crc),u32(sz),u32(sz),u16(nm.length),u16(0),u16(0),u16(0),u16(0),u32(0),u32(lho))),nm);
    });
    var cs=0; cen.forEach(function(c){cs+=c.length;});
    var eo=new Uint8Array([].concat(u32(0x06054b50),u16(0),u16(0),u16(files.length),u16(files.length),u32(cs),u32(off),u16(0)));
    var all=parts.concat(cen,[eo]),tot=0; all.forEach(function(a){tot+=a.length;});
    var out=new Uint8Array(tot),p=0; all.forEach(function(a){out.set(a,p);p+=a.length;}); return out;
  }
  function _xe(s){return (''+s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
  function baixarExcel(nome, cab, linhas, colsNum){
    colsNum=colsNum||[];
    function col(i){return String.fromCharCode(65+i);}      // até 26 colunas (A..Z)
    var todas=[cab].concat(linhas), rows='';
    todas.forEach(function(r,ri){
      var cs='';
      r.forEach(function(v,ci){
        if(v===''||v==null) return;
        var ref=col(ci)+(ri+1);
        if(ri>0 && colsNum.indexOf(ci)>=0 && !isNaN(parseFloat(v)))
          cs+='<c r="'+ref+'"><v>'+parseFloat(v)+'</v></c>';
        else
          cs+='<c r="'+ref+'" t="inlineStr"><is><t xml:space="preserve">'+_xe(v)+'</t></is></c>';
      });
      rows+='<row r="'+(ri+1)+'">'+cs+'</row>';
    });
    var sheet='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>';
    var ct='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>';
    var rels='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    var wb='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Dados" sheetId="1" r:id="rId1"/></sheets></workbook>';
    var wbr='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>';
    var zip=_zip([
      {name:'[Content_Types].xml',data:_u8(ct)},
      {name:'_rels/.rels',data:_u8(rels)},
      {name:'xl/workbook.xml',data:_u8(wb)},
      {name:'xl/_rels/workbook.xml.rels',data:_u8(wbr)},
      {name:'xl/worksheets/sheet1.xml',data:_u8(sheet)}
    ]);
    var blob=new Blob([zip],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    var url=URL.createObjectURL(blob),a=document.createElement('a');
    a.href=url; a.download=nome+'.xlsx';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},1500);
  }
  function curto(v){
    if(Math.abs(v)>=1e6) return 'R$ '+(v/1e6).toFixed(2).replace('.',',')+' mi';
    if(Math.abs(v)>=1e3) return 'R$ '+Math.round(v/1e3)+' mil';
    return brl(v);
  }
  function txt(id,v){document.getElementById(id).textContent=v;}
  function elem(tag,cls,texto){
    var e=document.createElement(tag);
    if(cls)e.className=cls;
    if(texto!=null)e.textContent=texto;   // rótulos vêm da planilha: nunca innerHTML
    return e;
  }

  // ---- tooltip das barras (o valor também está rotulado na ponta) ----
  var tip=document.getElementById('tip');
  function mostraTip(ev,lab,val){
    tip.textContent='';
    tip.appendChild(elem('span','tv',val));
    tip.appendChild(elem('span','tl',lab));
    tip.classList.add('on');
    var r=(ev.currentTarget||ev.target).getBoundingClientRect();
    var x=(ev.clientX||r.left+r.width/2), y=r.top;
    tip.style.left=Math.min(Math.max(10,x-tip.offsetWidth/2),innerWidth-tip.offsetWidth-10)+'px';
    tip.style.top=Math.max(8,y-tip.offsetHeight-10)+'px';
  }
  function escondeTip(){tip.classList.remove('on');}

  function barras(el,mapa,tipoFiltro){
    var arr=Object.keys(mapa).map(function(k){return [k,mapa[k].cap,mapa[k].val];})
              .sort(function(a,b){return b[1]-a[1];}).slice(0,12);
    el.textContent='';
    if(!arr.length){el.appendChild(elem('p','vazio','Sem dados para este filtro.'));return;}
    var topo=arr[0][1]||1;
    var totalGeral=arr.reduce(function(acc,x){return acc+x[1];},0)||1;
    arr.forEach(function(p,idx){
      var row=elem('div','brow'); row.tabIndex=0; row.setAttribute('role','button');
      row.setAttribute('aria-label','Filtrar por '+p[0]); row.title='Filtrar por '+p[0];
      var lblDiv=elem('div','blabel');
      if(idx<3){
        var rk=elem('span','rank-pos rank-'+(idx+1),(idx+1)+'º');
        lblDiv.appendChild(rk);
      }
      lblDiv.appendChild(document.createTextNode(p[0]));
      row.appendChild(lblDiv);
      var tr=elem('div','btrack'), fl=elem('div','bfill'+(idx<3?' bfill-top':''));
      fl.style.width=Math.max(p[1]/topo*100,1.5).toFixed(1)+'%';
      tr.appendChild(fl); row.appendChild(tr);
      var valDiv=elem('div','bval');
      valDiv.appendChild(elem('span','bval-num',curto(p[1])));
      var pctTot=((p[1]/totalGeral)*100).toFixed(1)+'%';
      valDiv.appendChild(elem('span','bval-pct',pctTot));
      row.appendChild(valDiv);
      var lab=p[0], val=brl(p[1]), fval=p[2];
      row.addEventListener('pointermove',function(e){mostraTip(e,lab,val);});
      row.addEventListener('pointerleave',escondeTip);
      row.addEventListener('focus',function(e){mostraTip(e,lab,val);});
      row.addEventListener('blur',escondeTip);
      // clicar na barra aplica o filtro correspondente na lista abaixo
      row.addEventListener('click',function(){escondeTip(); aplicaFiltro(tipoFiltro,fval);});
      row.addEventListener('keydown',function(e){
        if(e.key==='Enter'||e.key===' '){e.preventDefault(); escondeTip(); aplicaFiltro(tipoFiltro,fval);}});
      el.appendChild(row);
    });
  }

  // Clique numa barra → aplica o filtro de categoria ou de pregão e rola até a
  // lista, para o usuário ver os itens daquele grupo.
  function aplicaFiltro(tipo, val){
    var sel = (tipo==='cat') ? fCat : (tipo==='pg') ? fPg : null;
    if(sel){ sel.value=val; if(sel._refletirCombo) sel._refletirCombo(); }
    aplica();
    var tbl=document.getElementById('tb');
    var card=tbl.closest ? tbl.closest('.card') : null;
    (card||tbl).scrollIntoView({behavior:'smooth', block:'start'});
  }

  // ---- combobox pesquisável: transforma um <select> num campo com busca ----
  function montarCombo(sel){
    var wrap=document.createElement('div'); wrap.className='cb';
    var inp=document.createElement('input'); inp.type='text'; inp.className='cb-in';
    inp.setAttribute('role','combobox'); inp.setAttribute('aria-autocomplete','list');
    inp.setAttribute('aria-expanded','false'); inp.autocomplete='off';
    var lista=document.createElement('ul'); lista.className='cb-list'; lista.hidden=true;
    lista.setAttribute('role','listbox');
    var clr=document.createElement('button'); clr.type='button'; clr.className='cb-clear';
    clr.setAttribute('aria-label','Limpar'); clr.textContent='×'; clr.hidden=true;
    var opts=[].slice.call(sel.options).map(function(o){return {val:o.value, txt:o.text};});
    var placeholder=opts.length?opts[0].txt:'';
    inp.placeholder=placeholder;

    function textoDe(val){
      for(var i=0;i<opts.length;i++) if(opts[i].val===val) return opts[i].txt;
      return '';
    }
    function refletir(){                       // sincroniza input ↔ select
      inp.value = sel.value==='' ? '' : textoDe(sel.value);
      clr.hidden = sel.value==='';
    }
    function render(filtro){
      lista.textContent='';
      var f=(filtro||'').toLowerCase();
      var achou=0;
      opts.forEach(function(o){
        // busca no texto E no valor (o valor do fornecedor tem CNPJ+nome completos)
        if(f && (o.txt+' '+o.val).toLowerCase().indexOf(f)===-1) return;
        achou++;
        var li=document.createElement('li'); li.className='cb-opt'; li.setAttribute('role','option');
        li.textContent=o.txt; li.dataset.val=o.val;
        if(o.val===sel.value) li.setAttribute('aria-selected','true');
        li.addEventListener('mousedown',function(e){e.preventDefault(); escolher(o.val);});
        lista.appendChild(li);
      });
      if(!achou){var li=document.createElement('li'); li.className='cb-vazio';
                 li.textContent='Nada encontrado'; lista.appendChild(li);}
    }
    function abrir(){ render(''); lista.hidden=false; inp.setAttribute('aria-expanded','true'); }
    function fechar(){ lista.hidden=true; inp.setAttribute('aria-expanded','false'); refletir(); }
    function escolher(val){ sel.value=val;
      sel.dispatchEvent(new Event('change')); refletir(); fechar(); }

    inp.addEventListener('focus',function(){ inp.select(); abrir(); });
    inp.addEventListener('input',function(){ lista.hidden=false; clr.hidden=inp.value===''; render(inp.value); });
    inp.addEventListener('keydown',function(e){
      if(e.key==='Escape'){ fechar(); inp.blur(); }
      else if(e.key==='Enter'){ var o=lista.querySelector('.cb-opt');
        if(o){ e.preventDefault(); escolher(o.dataset.val); } }
    });
    inp.addEventListener('blur',function(){ setTimeout(fechar,140); }); // deixa o mousedown rodar
    clr.addEventListener('click',function(){ escolher(''); inp.focus(); });

    sel._refletirCombo=refletir;               // p/ cliques nas barras e "Limpar"
    sel.style.display='none';
    sel.parentNode.insertBefore(wrap, sel);
    wrap.appendChild(inp); wrap.appendChild(clr); wrap.appendChild(lista); wrap.appendChild(sel);
    refletir();
  }

  function pinta(){
    filtrados.forEach(function(d,i){d.tr.style.display = i<mostrando ? '' : 'none';});
    var resta=filtrados.length-mostrando;
    btMais.style.display = resta>0 ? '' : 'none';
    if(resta>0) btMais.textContent='Mostrar mais '+Math.min(resta,LOTE)+
      ' (de '+resta.toLocaleString('pt-BR')+' restantes)';
    document.getElementById('semResultado').style.display=filtrados.length?'none':'';
  }

  function aplica(reset){
    if(reset!==false) mostrando=LOTE;
    var vc=fCat.value, vn=fNd.value, vp=fPg.value, vt=fTp.value, vf=fForn.value,
        termo=busca.value.trim().toLowerCase();
    // "Ver pregão completo" só vale para o pregão em que foi ligado; ao trocar
    // ou limpar o pregão, volta à visão de capacidade.
    if(vp!==verTudoKey) verTudo=false;
    var capV=0, capW=0, capVenc=0, cats={}, pgs={}, chaves={}, nItens=0;
    var lim=Date.now()/1000+60*86400, venc={};
    filtrados=[];

    dados.forEach(function(d){
      // DIMENSÃO (categoria/ND/pregão/empresa/tipo/busca) governa TODOS os
      // números do resumo — inclusive "já perdido", que olha as vencidas.
      // O pregão é casado pela CHAVE (ger · nº) — pregão preciso, com a UASG.
      var okDim = (!vc||d.cat===vc) && (!vn||d.nd===vn) && (!vp||d.key===vp)
                && (!vt||d.tipo===vt) && (!vf||d.forn===vf) && (!termo||d.txt.indexOf(termo)>-1);
      // "Item de capacidade" = tem saldo E não é "sem dados" (era o que a lista
      // mostrava antes). SITUAÇÃO é só um seletor de visualização da lista.
      var temItem = d.saldo>0 && d.st!=='semdados';
      // Itens VENCIDOS nunca entram na lista (o usuário não quer vê-los); seguem
      // no DOM só para alimentar o KPI "Já perdido".
      var okS = d.st!=='venc' && ((status==='all') || (status==='ativos' && (d.st==='vig'||d.st==='v30'))
              || (status==='v30' && d.st==='v30'));
      // No modo "todos do pregão", a lista mostra TODO item do pregão (menos as
      // vencidas); na visão normal, só itens com saldo e da situação.
      var naLista = verTudo ? (okDim && d.st!=='venc') : (okDim && temItem && okS);
      d.tr.style.display = naLista ? '' : 'none';
      if(naLista) filtrados.push(d);
      // Os NÚMEROS do resumo só contam itens com capacidade (saldo × vu > 0),
      // independentemente do modo de exibição da lista.
      if(!okDim || !(d.cap>0)) return;
      if(d.st==='venc'){capVenc+=d.cap;return;}
      if(d.st==='vig'){capV+=d.cap;} else if(d.st==='v30'){capW+=d.cap;} else {return;}
      nItens++; chaves[d.key]=1;
      // guarda {cap, val}: val é o que o filtro recebe ao clicar na barra
      (cats[d.cat]=cats[d.cat]||{cap:0,val:d.cat}).cap+=d.cap;
      (pgs[d.key]=pgs[d.key]||{cap:0,val:d.key}).cap+=d.cap;
      if(d.fim && d.fim<lim){
        var k=d.fim+'|'+d.key, v=venc[k]||(venc[k]={cap:0,n:0,fim:d.fim,key:d.key});
        v.cap+=d.cap; v.n++;
      }
    });
    pinta();

    var total=capV+capW;
    txt('heroBig',brl(total)); txt('heroVig',brl(capV)); txt('heroV30',brl(capW));
    txt('heroPct',(total?(capW/total*100).toFixed(1).replace('.',','):'0,0')+'%');
    document.getElementById('segVig').style.width=(total?capV/total*100:0).toFixed(2)+'%';
    document.getElementById('segV30').style.width=(total?capW/total*100:0).toFixed(2)+'%';
    txt('kItens',nItens.toLocaleString('pt-BR'));
    txt('kPregoes',Object.keys(chaves).length.toLocaleString('pt-BR'));
    txt('kV30',brl(capW)); txt('kVenc',brl(capVenc));
    txt('cont','· '+filtrados.length.toLocaleString('pt-BR')+' listados');
    txt('vivo',filtrados.length.toLocaleString('pt-BR')+' itens; capacidade '+brl(total));

    barras(document.getElementById('barCat'),cats,'cat');
    barras(document.getElementById('barPg'),pgs,'pg');

    var alvo=document.getElementById('tbVenc'); alvo.textContent='';
    var vs=Object.keys(venc).map(function(k){return venc[k];})
            .sort(function(a,b){return a.fim-b.fim;}).slice(0,12);
    if(!vs.length){
      var tr0=document.createElement('tr'), td0=elem('td','vazio',
        'Nenhuma ata vencendo nos próximos 60 dias.');
      td0.colSpan=4; tr0.appendChild(td0); alvo.appendChild(tr0);
    } else vs.forEach(function(v){
      var d=new Date(v.fim*1000), tr=document.createElement('tr');
      tr.dataset.key=v.key;
      tr.tabIndex=0;
      tr.setAttribute('aria-label', 'Ver detalhes do pregão ' + v.key);
      tr.appendChild(elem('td',null,('0'+d.getDate()).slice(-2)+'/'+
        ('0'+(d.getMonth()+1)).slice(-2)+'/'+d.getFullYear()));
      tr.appendChild(elem('td',null,v.key));
      tr.appendChild(elem('td','num',String(v.n)));
      var tdc=elem('td','num'); tdc.appendChild(elem('strong',null,brl(v.cap)));
      tr.appendChild(tdc); alvo.appendChild(tr);
    });

    var box=document.getElementById('ativo'), alvoP=document.getElementById('ativoPills');
    alvoP.textContent='';
    var pills=[];
    if(vc)pills.push(vc); if(vn)pills.push('ND '+vn);
    if(vp)pills.push('Pregão '+vp); if(vt)pills.push(vt);
    if(vf){var nomeF=vf.indexOf(' - ')>-1?vf.split(' - ').slice(1).join(' - '):vf;
           pills.push('Empresa: '+(nomeF.length>34?nomeF.slice(0,33)+'…':nomeF));}
    if(termo)pills.push('“'+busca.value.trim()+'”');
    pills.forEach(function(p){alvoP.appendChild(elem('span','pill',p));});
    box.classList.toggle('on',pills.length>0);
    txt('heroLabel',pills.length?'Capacidade de empenho (filtrada)'
                                :'Capacidade de empenho disponível');

    // Botão "todos os itens do pregão": só quando 1 pregão está selecionado.
    if(vp){
      btPregao.hidden=false;
      btPregao.setAttribute('aria-pressed', verTudo?'true':'false');
      btPregao.textContent = verTudo
        ? '✓ Mostrando o pregão completo — voltar aos itens com saldo'
        : 'Mostrar todos os itens do pregão';
      // Em modo "pregão completo", os chips de situação não se aplicam.
      document.getElementById('segSit').style.opacity = verTudo ? '.45' : '';
      document.getElementById('segSit').style.pointerEvents = verTudo ? 'none' : '';
    } else {
      btPregao.hidden=true;
      document.getElementById('segSit').style.opacity='';
      document.getElementById('segSit').style.pointerEvents='';
    }
  }

  [fCat,fNd,fPg,fForn,fTp].forEach(function(s){s.addEventListener('change',function(){aplica();});});
  busca.addEventListener('input',function(){aplica();});
  // Torna os selects longos pesquisáveis (digite para achar). Aprimoramento
  // progressivo: se o JS falhar, o <select> puro continua funcionando.
  [fCat,fNd,fPg,fForn].forEach(montarCombo);
  [].forEach.call(document.querySelectorAll('#segSit button'),function(b){
    b.onclick=function(){
      [].forEach.call(document.querySelectorAll('#segSit button'),function(x){
        x.setAttribute('aria-pressed','false');});
      b.setAttribute('aria-pressed','true'); status=b.dataset.f;
      verTudo=false; aplica();};});   // escolher situação sai do "pregão completo"
  btPregao.onclick=function(){
    verTudo=!verTudo; verTudoKey=fPg.value; aplica();
    document.getElementById('tb').scrollIntoView({behavior:'smooth', block:'start'});
  };
  document.getElementById('btLimpar').onclick=function(){
    fCat.value=fNd.value=fPg.value=fForn.value=fTp.value=''; busca.value='';
    [fCat,fNd,fPg,fForn].forEach(function(s){if(s._refletirCombo)s._refletirCombo();});
    [].forEach.call(document.querySelectorAll('#segSit button'),function(x){
      x.setAttribute('aria-pressed', x.dataset.f==='ativos'?'true':'false');});
    status='ativos'; aplica();};
  btMais.onclick=function(){mostrando+=LOTE; pinta();};

  // Exporta a tabela do FILTRO ATUAL (todos os itens de `filtrados`, não só a
  // página visível) em EXCEL (.xlsx). Colunas completas lidas dos data-* das
  // linhas (mesmos campos do detalhe); valores/quantidades como número.
  document.getElementById('btCsvItens').onclick=function(){
    if(!filtrados.length){ alert('Não há itens no filtro atual para exportar.'); return; }
    var cab=['Pregao','UASG_Gerenciadora','Item','Descricao','CATMAT_Nome','CATMAT_Codigo',
             'Categoria','ND_Sugerida','Subitem','Confianca_ND','Fornecedor','Nr_Ata',
             'Inicio_Vigencia','Fim_Vigencia','Situacao','Qtd_Homologada','Qtd_Autorizada',
             'Saldo','Valor_Unitario','Valor_Total_Homologado','Capacidade_saldoxunit','Link'];
    var linhas=filtrados.map(function(d){
      var tr=d.tr, x=tr.dataset;
      return [tr.cells[0].textContent.trim(), tr.cells[1].textContent.trim(),
              tr.cells[2].textContent.trim(), x.desc||'', x.catmat||'', x.cod||'',
              x.cat||'', x.nd||'', x.sub||'', x.conf||'', x.forn||'', x.nrata||'',
              x.ini||'', x.fim||'', x.stlabel||'', x.qhom||'', x.qaut||'', x.saldo||'',
              x.vu||'', x.vtot||'', x.cap||'', x.link||''];
    });
    var hoje=new Date().toISOString().slice(0,10);
    baixarExcel('capacidade_itens_%%UNIDADE_CURTA%%_'+hoje, cab, linhas, [15,16,17,18,19,20]);
  };

  var ord={col:-1,asc:false};
  [].forEach.call(tb.tHead.rows[0].cells,function(th,i){
    th.onclick=function(){
      ord.asc = ord.col===i ? !ord.asc : false; ord.col=i;
      var isNum = th.classList.contains('num') || i===7;
      dados.sort(function(a,b){
        var ca=a.tr.cells[i], cb=b.tr.cells[i], va, vb;
        if(isNum){va=parseFloat(ca.dataset.v||0)||0; vb=parseFloat(cb.dataset.v||0)||0;}
        else {va=ca.textContent.toLowerCase(); vb=cb.textContent.toLowerCase();}
        return (va<vb?-1:va>vb?1:0)*(ord.asc?1:-1);
      });
      var frag=document.createDocumentFragment();
      dados.forEach(function(d){frag.appendChild(d.tr);});
      corpo.appendChild(frag);
      aplica(false);
    };});

  aplica();

  // ==================== ABAS (CAPACIDADE / PLANEJAMENTO / SAG) ====================
  var tabCap=document.getElementById('tabCap'),
      tabPlan=document.getElementById('tabPlan'),
      tabSag=document.getElementById('tabSag'),
      painelCap=document.getElementById('tab-capacidade'),
      painelPlan=document.getElementById('tab-planejamento'),
      painelSag=document.getElementById('tab-sag');
  function trocaAba(qual){
    var ehCap = qual==='cap', ehPlan = qual==='plan', ehSag = qual==='sag';
    if(tabCap) tabCap.setAttribute('aria-selected', ehCap?'true':'false');
    if(tabPlan) tabPlan.setAttribute('aria-selected', ehPlan?'true':'false');
    if(tabSag) tabSag.setAttribute('aria-selected', ehSag?'true':'false');
    if(painelCap) painelCap.hidden=!ehCap;
    if(painelPlan) painelPlan.hidden=!ehPlan;
    if(painelSag) painelSag.hidden=!ehSag;
    if(ehPlan) aplicaPlanej();
    if(ehSag) aplicaSag();
    window.scrollTo(0,0);
    try{localStorage.setItem('bcms-aba', qual);}catch(e){}
  }
  if(tabCap) tabCap.onclick=function(){trocaAba('cap');};
  if(tabPlan) tabPlan.onclick=function(){trocaAba('plan');};
  if(tabSag) tabSag.onclick=function(){trocaAba('sag');};

  var planTb=document.getElementById('tbPlan'), planCorpo=planTb.tBodies[0];
  var planLinhas=[].slice.call(planCorpo.rows), planP='all', planBand=null;
  function diasDe(ts){ return Math.ceil((ts*1000 - Date.now())/86400000); }
  function bandaDe(d){ return d<=30?'b30':d<=90?'b90':d<=180?'b180':'bmax'; }
  var BANDA_LB={b30:'vencendo em ≤30 dias', b90:'vencendo em 31–90 dias',
                b180:'vencendo em 91–180 dias', bmax:'vigentes (mais de 180 dias)'};
  function aplicaPlanej(){
    var tot={b30:{n:0,c:0},b90:{n:0,c:0},b180:{n:0,c:0},bmax:{n:0,c:0}};
    var n=0, cap=0, nGer=0, nPart=0, nCarona=0;
    planLinhas.forEach(function(tr){
      var ts=parseFloat(tr.dataset.fimts)||0, dias=diasDe(ts);
      var span=tr.querySelector('.pl-dias');
      if(span){
        if(dias<0){span.textContent='venceu há '+(-dias)+' d'; span.className='pl-dias d-venc';}
        else if(dias===0){span.textContent='vence hoje'; span.className='pl-dias d-venc';}
        else if(dias<=30){span.textContent='em '+dias+' dias'; span.className='pl-dias d-30';}
        else {span.textContent='em '+dias+' dias'; span.className='pl-dias d-ok';}
      }
      var band=bandaDe(dias), capv=parseFloat(tr.cells[5].dataset.v)||0;
      var okP = planP==='all' || tr.dataset.papel===planP;
      if(okP){ tot[band].n++; tot[band].c+=capv; }   // cartões seguem o papel
      var ok = okP && (planBand===null || band===planBand);
      tr.style.display = ok?'':'none';
      if(ok){
        n++; cap+=capv;
        if(tr.dataset.papel==='ger') nGer++;
        else if(tr.dataset.papel==='carona') nCarona++;
        else nPart++;
      }
    });
    [].forEach.call(document.querySelectorAll('#planBandas .pl-card'),function(c){
      var b=c.dataset.band;
      c.querySelector('[data-n]').textContent=tot[b].n.toLocaleString('pt-BR');
      c.querySelector('[data-cap]').textContent=tot[b].c>0?brl(tot[b].c):'sem saldo';
    });
    document.getElementById('planBandas').classList.toggle('tem-sel', planBand!==null);
    document.getElementById('planVazio').style.display = n?'none':'';
    var papelTxt = planP==='ger'?' · só gerenciados pela unidade'
                 : planP==='part'?' · só participações (IRP)'
                 : planP==='carona'?' · só adesões / caronas'
                 : (' · '+nGer+' geren. + '+nPart+' partic. + '+nCarona+' carona');
    document.getElementById('planResumo').textContent =
      n.toLocaleString('pt-BR')+' pregões · '+brl(cap)+' em capacidade'+papelTxt;
    document.getElementById('planTitulo').textContent = planBand===null
      ? n.toLocaleString('pt-BR')+' pregões com atas a renovar'
      : n.toLocaleString('pt-BR')+' pregões '+BANDA_LB[planBand];
  }
  [].forEach.call(document.querySelectorAll('#planBandas .pl-card'),function(b){
    b.onclick=function(){
      var jaSel=b.getAttribute('aria-pressed')==='true';
      [].forEach.call(document.querySelectorAll('#planBandas .pl-card'),function(x){
        x.setAttribute('aria-pressed','false');});
      if(jaSel){ planBand=null; }
      else { b.setAttribute('aria-pressed','true'); planBand=b.dataset.band; }
      aplicaPlanej();};});
  [].forEach.call(document.querySelectorAll('#planPapel button'),function(b){
    b.onclick=function(){
      [].forEach.call(document.querySelectorAll('#planPapel button'),function(x){
        x.setAttribute('aria-pressed','false');});
      b.setAttribute('aria-pressed','true'); planP=b.dataset.p; aplicaPlanej();};});
  // Exporta a lista VISÍVEL (respeita banda + papel) em EXCEL (.xlsx). Usa os
  // dados completos das linhas (não o texto cortado); Itens/Capacidade número.
  document.getElementById('btPlanCsv').onclick=function(){
    var cab=['Vencimento','Situacao','Pregao','UASG_Gerenciadora','Papel','Objeto',
             'Itens','Capacidade_saldo_R$','Fornecedores'];
    var linhas=[];
    planLinhas.forEach(function(tr){
      if(tr.style.display==='none') return;
      var venc=(tr.cells[0].querySelector('b')||{}).textContent||'';
      var sit=(tr.querySelector('.pl-dias')||{}).textContent||'';
      var pg=tr.cells[1].textContent.trim();
      var ger=tr.cells[2].dataset.ger||(tr.cells[2].querySelector('b')||tr.cells[2]).textContent.trim();
      var papel=tr.dataset.papel==='ger'?'Gerenciador':(tr.dataset.papel==='carona'?'Adesão / Carona':'Participante');
      var obj=(tr.cells[3].getAttribute('title')||tr.cells[3].textContent).trim();
      var itens=tr.cells[4].dataset.v||tr.cells[4].textContent.trim();
      var capv=tr.cells[5].dataset.v||'0';
      var forn=(tr.cells[6].getAttribute('title')||tr.cells[6].textContent).trim();
      linhas.push([venc,sit,pg,ger,papel,obj,itens,capv,forn]);
    });
    if(!linhas.length){ alert('Nada para exportar neste filtro.'); return; }
    var hoje=new Date().toISOString().slice(0,10);
    baixarExcel('planejamento_atas_%%UNIDADE_CURTA%%_'+hoje, cab, linhas, [6,7]);
  };
  var pord={col:-1,asc:false};
  [].forEach.call(planTb.tHead.rows[0].cells,function(th,i){
    th.style.cursor='pointer';
    th.onclick=function(){
      pord.asc = pord.col===i ? !pord.asc : false; pord.col=i;
      var isNum = th.classList.contains('num');
      planLinhas.sort(function(a,b){
        var va,vb;
        if(i===0){va=parseFloat(a.dataset.fimts)||0; vb=parseFloat(b.dataset.fimts)||0;}
        else if(isNum){va=parseFloat(a.cells[i].dataset.v||0)||0; vb=parseFloat(b.cells[i].dataset.v||0)||0;}
        else {va=a.cells[i].textContent.toLowerCase(); vb=b.cells[i].textContent.toLowerCase();}
        return (va<vb?-1:va>vb?1:0)*(pord.asc?1:-1);
      });
      var frag=document.createDocumentFragment();
      planLinhas.forEach(function(tr){frag.appendChild(tr);});
      planCorpo.appendChild(frag);
    };});
  aplicaPlanej();                         // calcula os números já no carregamento

  // ==================== LÓGICA PREENCHIMENTO SAG ====================
  var tbSagGer=document.getElementById('tbSagGer'),
      tbSagPart=document.getElementById('tbSagPart'),
      tbSagCarona=document.getElementById('tbSagCarona'),
      sagLinhasGer=tbSagGer?[].slice.call(tbSagGer.tBodies[0].rows):[],
      sagLinhasPart=tbSagPart?[].slice.call(tbSagPart.tBodies[0].rows):[],
      sagLinhasCarona=tbSagCarona?[].slice.call(tbSagCarona.tBodies[0].rows):[],
      blocoGer=document.getElementById('sagBlocoGer'),
      blocoPart=document.getElementById('sagBlocoPart'),
      blocoCarona=document.getElementById('sagBlocoCarona'),
      sagP='all', sagAnoVal='all';

  function aplicaSag(){
    var busca=(document.getElementById('sagBusca')?document.getElementById('sagBusca').value:'').trim().toLowerCase();
    var totGer=0, nGer=0, totPart=0, nPart=0, totCarona=0, nCarona=0;

    sagLinhasGer.forEach(function(tr){
      if(!tr.dataset.pregao) return;
      var anoOk = sagAnoVal==='all' || tr.dataset.ano===sagAnoVal;
      var buscaOk = !busca || (tr.dataset.search||'').indexOf(busca)!==-1;
      var papelOk = sagP==='all' || sagP==='ger';
      var vis = papelOk && anoOk && buscaOk;
      tr.style.display = vis ? '' : 'none';
      if(vis){ nGer++; totGer += parseFloat(tr.dataset.valor)||0; }
    });

    sagLinhasPart.forEach(function(tr){
      if(!tr.dataset.pregao) return;
      var anoOk = sagAnoVal==='all' || tr.dataset.ano===sagAnoVal;
      var buscaOk = !busca || (tr.dataset.search||'').indexOf(busca)!==-1;
      var papelOk = sagP==='all' || sagP==='part';
      var vis = papelOk && anoOk && buscaOk;
      tr.style.display = vis ? '' : 'none';
      if(vis){ nPart++; totPart += parseFloat(tr.dataset.valor)||0; }
    });

    sagLinhasCarona.forEach(function(tr){
      if(!tr.dataset.pregao) return;
      var anoOk = sagAnoVal==='all' || tr.dataset.ano===sagAnoVal;
      var buscaOk = !busca || (tr.dataset.search||'').indexOf(busca)!==-1;
      var papelOk = sagP==='all' || sagP==='carona';
      var vis = papelOk && anoOk && buscaOk;
      tr.style.display = vis ? '' : 'none';
      if(vis){ nCarona++; totCarona += parseFloat(tr.dataset.valor)||0; }
    });

    if(blocoGer) blocoGer.style.display = ((sagP==='all' || sagP==='ger') && nGer>0) ? '' : 'none';
    if(blocoPart) blocoPart.style.display = ((sagP==='all' || sagP==='part') && nPart>0) ? '' : 'none';
    if(blocoCarona) blocoCarona.style.display = ((sagP==='all' || sagP==='carona') && nCarona>0) ? '' : 'none';

    var elSubGer=document.getElementById('sagSubtotalGer');
    if(elSubGer) elSubGer.textContent = 'Total: ' + brl(totGer) + ' (' + nGer + ')';
    var elSubPart=document.getElementById('sagSubtotalPart');
    if(elSubPart) elSubPart.textContent = 'Total: ' + brl(totPart) + ' (' + nPart + ')';
    var elSubCarona=document.getElementById('sagSubtotalCarona');
    if(elSubCarona) elSubCarona.textContent = 'Total: ' + brl(totCarona) + ' (' + nCarona + ')';

    var elKpiTotVal=document.getElementById('sagCardTotVal');
    if(elKpiTotVal) elKpiTotVal.textContent = brl(totGer + totPart + totCarona);
    var elKpiTotQtd=document.getElementById('sagCardTotQtd');
    if(elKpiTotQtd) elKpiTotQtd.textContent = (nGer + nPart + nCarona) + ' pregões';

    var elKpiGerVal=document.getElementById('sagCardGerVal');
    if(elKpiGerVal) elKpiGerVal.textContent = brl(totGer);
    var elKpiGerQtd=document.getElementById('sagCardGerQtd');
    if(elKpiGerQtd) elKpiGerQtd.textContent = nGer + ' pregões gerenciados';

    var elKpiPartVal=document.getElementById('sagCardPartVal');
    if(elKpiPartVal) elKpiPartVal.textContent = brl(totPart);
    var elKpiPartQtd=document.getElementById('sagCardPartQtd');
    if(elKpiPartQtd) elKpiPartQtd.textContent = nPart + ' participações';

    var elKpiCarVal=document.getElementById('sagCardCaronaVal');
    if(elKpiCarVal) elKpiCarVal.textContent = brl(totCarona);
    var elKpiCarQtd=document.getElementById('sagCardCaronaQtd');
    if(elKpiCarQtd) elKpiCarQtd.textContent = nCarona + ' adesões';

    var elVazio=document.getElementById('sagVazio');
    if(elVazio) elVazio.style.display = (nGer===0 && nPart===0 && nCarona===0) ? '' : 'none';
  }

  [].forEach.call(document.querySelectorAll('#sagPapel button'), function(btn){
    btn.onclick = function(){
      [].forEach.call(document.querySelectorAll('#sagPapel button'), function(b){ b.setAttribute('aria-pressed', 'false'); });
      btn.setAttribute('aria-pressed', 'true');
      sagP = btn.dataset.p;
      var cGer = document.getElementById('cardFiltroGer'),
          cPart = document.getElementById('cardFiltroPart'),
          cCarona = document.getElementById('cardFiltroCarona');
      if(cGer) cGer.setAttribute('aria-pressed', sagP==='ger'?'true':'false');
      if(cPart) cPart.setAttribute('aria-pressed', sagP==='part'?'true':'false');
      if(cCarona) cCarona.setAttribute('aria-pressed', sagP==='carona'?'true':'false');
      aplicaSag();
    };
  });

  [
    {id: 'cardFiltroGer', p: 'ger'},
    {id: 'cardFiltroPart', p: 'part'},
    {id: 'cardFiltroCarona', p: 'carona'}
  ].forEach(function(cfg){
    var card = document.getElementById(cfg.id);
    if(card){
      card.onclick = function(){
        var novo = sagP===cfg.p ? 'all' : cfg.p;
        var bt = document.querySelector('#sagPapel button[data-p="'+novo+'"]');
        if(bt) bt.click();
      };
    }
  });

  [].forEach.call(document.querySelectorAll('#sagAno button'), function(btn){
    btn.onclick = function(){
      [].forEach.call(document.querySelectorAll('#sagAno button'), function(b){ b.setAttribute('aria-pressed', 'false'); });
      btn.setAttribute('aria-pressed', 'true');
      sagAnoVal = btn.dataset.ano;
      aplicaSag();
    };
  });

  var inpSagBusca = document.getElementById('sagBusca');
  if(inpSagBusca){ inpSagBusca.oninput = aplicaSag; }

  document.addEventListener('click', function(e){
    var bt = e.target.closest('.btn-copiar-linha');
    if(!bt) return;
    e.stopPropagation();
    var texto = bt.dataset.copia;
    if(!texto) return;
    if(navigator.clipboard && navigator.clipboard.writeText){
      navigator.clipboard.writeText(texto).then(function(){
        var orig = bt.textContent;
        bt.textContent = '✓';
        setTimeout(function(){ bt.textContent = orig; }, 1500);
      });
    } else {
      prompt('Copie os dados abaixo:', texto);
    }
  });

  function coletarLinhasSagVisiveis(){
    var linhas = [];
    if(sagP==='all' || sagP==='ger'){
      sagLinhasGer.forEach(function(tr){
        if(tr.style.display!=='none' && tr.dataset.pregao){
          linhas.push([tr.cells[0].textContent.trim(), 'Gerenciador', tr.dataset.ger||'', (tr.cells[1].getAttribute('title')||tr.cells[1].textContent).trim(), tr.cells[2].textContent.trim(), tr.dataset.valor||'0', tr.cells[4].textContent.trim(), tr.cells[5].textContent.trim()]);
        }
      });
    }
    if(sagP==='all' || sagP==='part'){
      sagLinhasPart.forEach(function(tr){
        if(tr.style.display!=='none' && tr.dataset.pregao){
          linhas.push([tr.cells[0].textContent.trim(), 'Participante', tr.cells[1].textContent.trim(), (tr.cells[2].getAttribute('title')||tr.cells[2].textContent).trim(), tr.cells[3].textContent.trim(), tr.dataset.valor||'0', tr.cells[5].textContent.trim(), tr.cells[6].textContent.trim()]);
        }
      });
    }
    if(sagP==='all' || sagP==='carona'){
      sagLinhasCarona.forEach(function(tr){
        if(tr.style.display!=='none' && tr.dataset.pregao){
          linhas.push([tr.cells[0].textContent.trim(), 'Adesão / Carona', tr.cells[1].textContent.trim(), (tr.cells[2].getAttribute('title')||tr.cells[2].textContent).trim(), tr.cells[3].textContent.trim(), tr.dataset.valor||'0', tr.cells[5].textContent.trim(), tr.cells[6].textContent.trim()]);
        }
      });
    }
    return linhas;
  }

  var btSagCopiar = document.getElementById('btSagCopiar');
  if(btSagCopiar){
    btSagCopiar.onclick = function(){
      var cab = ['Pregão\tPapel\tGerenciador\tObjeto\tItens\tValor Homologado / Cota SAG (R$)\tVigência\tStatus'];
      var linhas = coletarLinhasSagVisiveis().map(function(r){ return r.join('\t'); });
      if(!linhas.length){ alert('Nenhum dado visível para copiar.'); return; }
      var tsv = cab.concat(linhas).join('\n');
      if(navigator.clipboard && navigator.clipboard.writeText){
        navigator.clipboard.writeText(tsv).then(function(){
          var orig = btSagCopiar.textContent;
          btSagCopiar.textContent = '✓ Tabela Copiada!';
          setTimeout(function(){ btSagCopiar.textContent = orig; }, 2000);
        });
      } else {
        prompt('Copie a tabela abaixo para colar no SAG:', tsv);
      }
    };
  }

  var btSagExcel = document.getElementById('btSagExcel');
  if(btSagExcel){
    btSagExcel.onclick = function(){
      var cab = ['Pregão', 'Papel SAG', 'Gerenciador', 'Objeto do Pregão', 'Qtd Itens', 'Valor Homologado / Cota SAG (R$)', 'Fim Vigência', 'Status'];
      var linhas = coletarLinhasSagVisiveis();
      if(!linhas.length){ alert('Nenhum pregão para exportar neste filtro.'); return; }
      var hoje = new Date().toISOString().slice(0,10);
      baixarExcel('preenchimento_sag_%%UNIDADE_CURTA%%_'+hoje, cab, linhas, [4,5]);
    };
  }

  function bindOrdSag(tabela, listaLinhas){
    if(!tabela) return;
    var ordem = {col:-1, asc:false};
    [].forEach.call(tabela.tHead.rows[0].cells, function(th, i){
      if(i === tabela.tHead.rows[0].cells.length - 1) return;
      th.style.cursor = 'pointer';
      th.onclick = function(){
        ordem.asc = ordem.col===i ? !ordem.asc : false;
        ordem.col = i;
        var isNum = th.classList.contains('num');
        listaLinhas.sort(function(a, b){
          var va, vb;
          if(isNum){
            va = parseFloat(a.cells[i].dataset.v||a.dataset.valor||0);
            vb = parseFloat(b.cells[i].dataset.v||b.dataset.valor||0);
          } else {
            va = a.cells[i].textContent.toLowerCase();
            vb = b.cells[i].textContent.toLowerCase();
          }
          return (va<vb ? -1 : va>vb ? 1 : 0) * (ordem.asc ? 1 : -1);
        });
        var frag = document.createDocumentFragment();
        listaLinhas.forEach(function(tr){ frag.appendChild(tr); });
        tabela.tBodies[0].appendChild(frag);
      };
    });
  }
  bindOrdSag(tbSagGer, sagLinhasGer);
  bindOrdSag(tbSagPart, sagLinhasPart);
  bindOrdSag(tbSagCarona, sagLinhasCarona);

  aplicaSag();

  try{
    var abaSalva = localStorage.getItem('bcms-aba');
    if(abaSalva==='sag') trocaAba('sag');
    else if(abaSalva==='plan') trocaAba('plan');
    else if(window.location.hash==='#sag') trocaAba('sag');
    else if(window.location.hash==='#planejamento') trocaAba('plan');
  }catch(e){}

  // ==================== DETALHAMENTO (modal ao clicar) ====================
  var OMNOMES=%%OMNOMES%%;
  var PREGOES_META=%%PREGOES_META%%;
  var modal=document.getElementById('modal'), modalBox=modal?modal.querySelector('.modal'):null,
      modalBody=document.getElementById('modalBody'), ultimoFoco=null;
  function mk(tag,cls,txt){var e=document.createElement(tag); if(cls)e.className=cls;
    if(txt!=null)e.textContent=txt; return e;}
  function campo(k,v,wide){var f=mk('div','m-f'+(wide?' wide':''));
    f.appendChild(mk('span','k',k));
    f.appendChild(mk('span','v',(v==null||v==='')?'—':v)); return f;}
  function money(x){var n=parseFloat(x); return isFinite(n)?brl(n):'—';}
  function qtd(x){var n=parseFloat(x); return isFinite(n)?n.toLocaleString('pt-BR'):'—';}
  function abrirModal(){ ultimoFoco=document.activeElement; modal.hidden=false;
    document.body.style.overflow='hidden'; document.getElementById('modalX').focus(); }
  function fecharModal(){ modal.hidden=true; document.body.style.overflow='';
    if(modalBox) modalBox.classList.remove('modal-wide');
    if(ultimoFoco&&ultimoFoco.focus)ultimoFoco.focus(); }
  document.getElementById('modalX').onclick=fecharModal;
  modal.addEventListener('click',function(e){ if(e.target===modal) fecharModal(); });
  document.addEventListener('keydown',function(e){
    if(e.key==='Escape'&&!modal.hidden) fecharModal(); });

  function abrirRaioXNoModal(cnpjStr, fnVoltar){
    modalBody.textContent = '';
    var backBtn = mk('button', 'btn', '← Voltar');
    backBtn.style.cssText = 'margin-bottom: 12px;';
    backBtn.onclick = fnVoltar;
    modalBody.appendChild(backBtn);
    var ifrm = mk('iframe');
    ifrm.src = 'https://raiox-fornecedor-api.onrender.com/?cnpj=' + cnpjStr;
    ifrm.style.cssText = 'width: 100%; height: 75vh; border: 1px solid var(--border); border-radius: 8px; background: #fff;';
    modalBody.appendChild(ifrm);
  }

  // TODO valor dinâmico vem de textContent (nunca innerHTML) p/ evitar XSS.
  function detalheItem(tr, fnVoltar){
    if(modalBox) modalBox.classList.remove('modal-wide');
    var d=tr.dataset;
    modalBody.textContent='';
    if(typeof fnVoltar === 'function'){
      var backBtn = mk('button', 'btn', '← Voltar ao Pregão');
      backBtn.style.cssText = 'margin-bottom: 12px;';
      backBtn.onclick = fnVoltar;
      modalBody.appendChild(backBtn);
    }
    var h=mk('h3',null,'Item '+(tr.cells[2].textContent.trim()||'—')); h.id='modalTit';
    modalBody.appendChild(h);
    modalBody.appendChild(mk('p','m-sub',
      (d.catmat||'sem CATMAT')+(d.cod?(' · código '+d.cod):'')));
    var meta = PREGOES_META[d.key] || null;
    var om=OMNOMES[tr.cells[1].textContent.trim()];
    var gerNome=om?om.n:(meta&&meta.ger_nome?meta.ger_nome:'');
    var ger=tr.cells[1].textContent.trim()+(gerNome?(' · '+gerNome):'');
    var g=mk('div','m-grid');
    g.appendChild(campo('Descrição', d.desc, true));
    g.appendChild(campo('Pregão', tr.cells[0].textContent.trim()));
    g.appendChild(campo('UASG gerenciadora', ger));
    g.appendChild(campo('Papel / Origem', ((meta&&meta.papel_label)||d.tipouasg||'—')+(d.origem?(' · '+d.origem):'')));
    g.appendChild(campo('Categoria', d.cat));
    g.appendChild(campo('Material ou serviço', d.tipo));
    g.appendChild(campo('ND sugerida', d.nd));
    g.appendChild(campo('Subitem sugerido', d.sub));
    g.appendChild(campo('Confiança da ND', d.conf));
    var campoForn = campo('Fornecedor', d.forn, true);
    var matchCnpj = (d.forn || '').match(/\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/);
    if (matchCnpj) {
      var cnpjStr = matchCnpj[0].replace(/\D/g, '');
      var btnRaiox = mk('button', 'btn-raiox', '🔍 Raio-X do Fornecedor');
      btnRaiox.style.cssText = 'margin-top: 8px; background: color-mix(in srgb, var(--primary) 10%, transparent); color: var(--primary); border: 1px solid var(--primary); border-radius: 6px; padding: 6px 12px; cursor: pointer; font-size: 13px; font-weight: 600; display: inline-block; transition: all 0.2s;';
      btnRaiox.onmouseover = function() { this.style.background = 'var(--primary)'; this.style.color = '#fff'; };
      btnRaiox.onmouseout = function() { this.style.background = 'color-mix(in srgb, var(--primary) 10%, transparent)'; this.style.color = 'var(--primary)'; };
      btnRaiox.onclick = function() { abrirRaioXNoModal(cnpjStr, function(){ detalheItem(tr, fnVoltar); }); };
      campoForn.appendChild(btnRaiox);
    }
    g.appendChild(campoForn);
    modalBody.appendChild(g);
    modalBody.appendChild(mk('div','m-sec','Ata e vigência'));
    var g2=mk('div','m-grid');
    g2.appendChild(campo('Nº da ata', d.nrata));
    g2.appendChild(campo('Situação', d.stlabel));
    g2.appendChild(campo('Início da vigência', d.ini));
    g2.appendChild(campo('Fim da vigência', d.fim));
    modalBody.appendChild(g2);
    modalBody.appendChild(mk('div','m-sec','Quantidades e valores'));
    var g3=mk('div','m-grid');
    g3.appendChild(campo('Qtd. homologada', qtd(d.qhom)));
    g3.appendChild(campo('Qtd. autorizada', qtd(d.qaut)));
    g3.appendChild(campo('Saldo', qtd(d.saldo)));
    g3.appendChild(campo('Valor unitário', money(d.vu)));
    g3.appendChild(campo('Valor total homologado', money(d.vtot)));
    g3.appendChild(campo('Capacidade (saldo × unit.)', money(d.cap)));
    modalBody.appendChild(g3);
    if((d.link||'').indexOf('http')===0){
      var a=mk('a','m-link','Abrir item no Compras.gov.br ↗');
      a.href=d.link; a.target='_blank'; a.rel='noopener';
      modalBody.appendChild(a);
    }
  }

  function detalhePregao(trOrKey){
    var key = (typeof trOrKey === 'string') ? trOrKey : (trOrKey && trOrKey.dataset ? trOrKey.dataset.key : '');
    if(!key) return;
    if(modalBox) modalBox.classList.add('modal-wide');
    modalBody.textContent='';

    var meta = PREGOES_META[key] || null;
    var itensPg = [].slice.call(document.querySelectorAll('#tb tbody tr')).filter(function(r){
      return r.dataset.key === key;
    });

    var pg = meta ? meta.pregao : (key.indexOf(' · ')>-1 ? key.split(' · ').slice(1).join(' · ') : key);
    var gerCod = meta ? meta.ger : (key.indexOf(' · ')>-1 ? key.split(' · ')[0] : '');
    var om = OMNOMES[gerCod];
    var gerSigla = (meta && meta.ger_sigla) ? meta.ger_sigla : (om ? om.s : '');
    var gerNome = (meta && meta.ger_nome) ? meta.ger_nome : (om ? om.n : '');
    var papel = meta ? meta.papel : ((trOrKey && trOrKey.dataset && trOrKey.dataset.papel) || 'part');
    var papelLabel = meta ? meta.papel_label : (papel==='ger'?'Gerenciador':papel==='carona'?'Adesão / Carona':'Participante');

    var h=mk('h3',null,'Pregão '+pg); h.id='modalTit'; modalBody.appendChild(h);
    var sub=mk('p','m-sub');
    sub.style.display='flex'; sub.style.flexWrap='wrap'; sub.style.alignItems='center'; sub.style.gap='6px';
    sub.appendChild(document.createTextNode('Gerenciadora: UASG '+gerCod+(gerSigla?(' ('+gerSigla+')'):'')+(gerNome&&gerNome!==gerSigla?(' · '+gerNome):'')));
    sub.appendChild(mk('span','m-badge '+(papel==='ger'?'p-ger':papel==='carona'?'p-carona':'p-part'),
      (papel==='ger'?'👑 ':papel==='carona'?'🚗 ':'🤝 ')+papelLabel));
    if(meta && meta.st){
      sub.appendChild(mk('span','tag tag-'+meta.st, meta.st_label || meta.st));
    }
    modalBody.appendChild(sub);

    var acts=mk('div','m-actions');
    if(meta){
      var btCop=mk('button','btn','📋 Copiar linha SAG'); btCop.type='button';
      btCop.onclick=function(){
        var gerTxt=gerSigla?(gerCod+' '+gerSigla):gerCod;
        var tsv=[pg,papelLabel,gerTxt,meta.objeto_curto||meta.objeto_completo||'',String(meta.n_itens),(meta.valor_sag||0).toFixed(2),meta.fim||'—',meta.st_label||''].join('\t');
        if(navigator.clipboard && navigator.clipboard.writeText){
          navigator.clipboard.writeText(tsv).then(function(){
            btCop.textContent='✓ Copiado!'; setTimeout(function(){btCop.textContent='📋 Copiar linha SAG';},1600);
          });
        } else { prompt('Copie para o SAG:', tsv); }
      };
      acts.appendChild(btCop);
    }
    if(itensPg.length){
      var btExp=mk('button','btn','⬇ Exportar itens (.xlsx)'); btExp.type='button';
      btExp.onclick=function(){
        var cab=['Pregao','UASG_Gerenciadora','Papel','Item','Descricao','CATMAT_Nome','CATMAT_Codigo','Categoria','ND_Sugerida','Subitem','Fornecedor','Nr_Ata','Inicio_Vigencia','Fim_Vigencia','Situacao','Qtd_Homologada','Qtd_Autorizada','Saldo','Valor_Unitario','Valor_Total_Homologado','Capacidade_saldoxunit','Link'];
        var rows=itensPg.map(function(r){
          var x=r.dataset;
          return [r.cells[0].textContent.trim(), r.cells[1].textContent.trim(), papelLabel, r.cells[2].textContent.trim(),
                  x.desc||'', x.catmat||'', x.cod||'', x.cat||'', x.nd||'', x.sub||'', x.forn||'', x.nrata||'',
                  x.ini||'', x.fim||'', x.stlabel||'', x.qhom||'', x.qaut||'', x.saldo||'', x.vu||'', x.vtot||'', x.cap||'', x.link||''];
        });
        baixarExcel('pregao_'+pg.replace('/','_')+'_'+gerCod, cab, rows, [15,16,17,18,19,20]);
      };
      acts.appendChild(btExp);
    }
    if(fPg && [].some.call(fPg.options, function(o){ return o.value===key; })){
      var btCap=mk('button','btn','🔎 Ver na Capacidade'); btCap.type='button';
      btCap.onclick=function(){ fecharModal(); trocaAba('cap'); aplicaFiltro('pg', key); };
      acts.appendChild(btCap);
    }
    var linkExt=(meta && meta.pncp && (meta.pncp.link_pncp || meta.pncp.link_origem)) || (meta && meta.link_item_exemplo) || '';
    if(linkExt && linkExt.indexOf('http')===0){
      var aExt=mk('a','btn', (meta && meta.pncp && meta.pncp.link_pncp)?'🏛️ Abrir no PNCP / Compras.gov ↗':'🔗 Abrir no Compras.gov ↗');
      aExt.href=linkExt; aExt.target='_blank'; aExt.rel='noopener';
      acts.appendChild(aExt);
    }
    if(acts.children.length) modalBody.appendChild(acts);

    if(meta){
      var kpis=mk('div','m-kpis');
      function addKpi(lbl,val,subTxt){
        var c=mk('div','m-kpi');
        c.appendChild(mk('span','k',lbl)); c.appendChild(mk('span','v',val));
        if(subTxt) c.appendChild(mk('span','s',subTxt));
        kpis.appendChild(c);
      }
      var lblSag=papel==='ger'?'Valor SAG (Homologado)':(papel==='carona'?'Valor SAG (Adesão OM)':'Valor SAG (Cota OM)');
      addKpi(lblSag, money(meta.valor_sag), papel==='ger'?('Cota própria OM: '+money(meta.cota_om)):('Global homologado itens: '+money(meta.valor_homologado)));
      addKpi('Capacidade Disponível', money(meta.cap_ativa), meta.cota_om>0?(Math.min(100,Math.round((meta.cap_ativa/meta.cota_om)*100))+'% da cota com saldo'):'sem saldo vigente');
      addKpi('Itens Mapeados', String(meta.n_itens), meta.n_itens_ativos+' c/ saldo · '+meta.n_itens_zerados+' zerados'+(meta.n_itens_vencidos?(' · '+meta.n_itens_vencidos+' venc.'):''));
      var diasInfo='';
      if(meta.fim_ts){
        var dRest=diasDe(meta.fim_ts);
        diasInfo=dRest<0?('venceu há '+(-dRest)+'d'):(dRest===0?'vence hoje':('faltam '+dRest+' dias'));
      }
      addKpi('Vigência da Ata', meta.fim||'—', (meta.ini&&meta.ini!=='—'?('Início '+meta.ini+(diasInfo?' · '+diasInfo:'')):diasInfo));
      modalBody.appendChild(kpis);

      var g=mk('div','m-grid');
      g.appendChild(campo('Objeto do Pregão', meta.objeto_completo || meta.objeto_curto, true));
      g.appendChild(campo('Nº(s) da(s) Ata(s)', (meta.atas&&meta.atas.length)?meta.atas.join(', '):'—'));
      g.appendChild(campo('Tipo / Origem dos dados', ((meta.tipos&&meta.tipos.length)?meta.tipos.join(' · '):'—')+((meta.origens&&meta.origens.length)?(' ('+meta.origens.join(', ')+')'):'')));
      g.appendChild(campo('Categorias', (meta.categorias&&meta.categorias.length)?meta.categorias.join(' · '):'—', true));
      g.appendChild(campo('Naturezas de Despesa (sugeridas)', (meta.nds&&meta.nds.length)?meta.nds.join(' · '):'—'));
      var rede=meta.rede||{}, redeParts=[];
      if(rede.n_part) redeParts.push(rede.n_part+' participante(s)');
      if(rede.n_carona) redeParts.push(rede.n_carona+' carona(s)');
      if(rede.omds_part && rede.omds_part.length) redeParts.push('OMDS part.: '+rede.omds_part.join(', '));
      if(rede.omds_carona && rede.omds_carona.length) redeParts.push('OMDS carona: '+rede.omds_carona.join(', '));
      g.appendChild(campo('Abrangência na Rede / Consolidado', redeParts.length?redeParts.join(' · '):'Somente esta unidade'));
      modalBody.appendChild(g);

      if(meta.pncp){
        var pn=meta.pncp;
        modalBody.appendChild(mk('div','m-sec','Dados Oficiais do PNCP / Compras.gov'));
        var gp=mk('div','m-grid');
        gp.appendChild(campo('Processo Administrativo (NUP)', pn.processo));
        gp.appendChild(campo('Situação PNCP', (pn.situacao||'—')+(pn.srp?' · SRP (Registro de Preços)':'')));
        gp.appendChild(campo('Valor Estimado (PNCP)', money(pn.valor_estimado)));
        gp.appendChild(campo('Valor Homologado (PNCP)', money(pn.valor_homologado)+(pn.desagio_pct!=null?(' (deságio '+pn.desagio_pct.toFixed(2).replace('.',',')+'%)'):'')));
        gp.appendChild(campo('Publicação / Abertura', (pn.data_publicacao||'—')+(pn.data_abertura?(' · Abertura: '+pn.data_abertura):'')));
        gp.appendChild(campo('Encerramento', pn.data_encerramento||'—'));
        modalBody.appendChild(gp);
      }

      if(meta.fornecedores && meta.fornecedores.length){
        modalBody.appendChild(mk('div','m-sec','Fornecedores no Pregão ('+meta.fornecedores.length+')'));
        var flist=mk('div','m-forn-list');
        meta.fornecedores.forEach(function(fn){
          var rowF=mk('div','m-forn-item');
          var inf=mk('div','m-forn-info');
          inf.appendChild(mk('div','m-forn-nome',fn.nome));
          inf.appendChild(mk('div','m-forn-meta',fn.n+' item(ns) · Cota OM: '+money(fn.cota)+' · Saldo disponível: '+money(fn.saldo)));
          rowF.appendChild(inf);
          var mCnpj=(fn.nome||'').match(/\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/);
          if(mCnpj){
            var cnpjClean=mCnpj[0].replace(/\D/g,'');
            var btRx=mk('button','btn','🔍 Raio-X'); btRx.type='button';
            btRx.onclick=function(){ abrirRaioXNoModal(cnpjClean, function(){ detalhePregao(key); }); };
            rowF.appendChild(btRx);
          }
          flist.appendChild(rowF);
        });
        modalBody.appendChild(flist);
      }
    }

    itensPg.sort(function(a,b){
      var na=parseInt((a.cells[2]&&a.cells[2].textContent)||'0',10)||0;
      var nb=parseInt((b.cells[2]&&b.cells[2].textContent)||'0',10)||0;
      return na-nb;
    });
    modalBody.appendChild(mk('div','m-sec','Todos os Itens deste Pregão ('+itensPg.length+')'));
    if(itensPg.length){
      var toolbar=mk('div','m-items-toolbar'), segMod=mk('div','seg'), filtroMod='all';
      var btsMod=[
        {k:'all', l:'Todos ('+itensPg.length+')'},
        {k:'saldo', l:'Com saldo ('+itensPg.filter(function(r){return (parseFloat(r.dataset.saldo)||0)>0&&r.dataset.st!=='venc';}).length+')'},
        {k:'zero', l:'Saldo zero ('+itensPg.filter(function(r){return (parseFloat(r.dataset.saldo)||0)<=0&&r.dataset.st!=='venc';}).length+')'},
        {k:'venc', l:'Vencidos ('+itensPg.filter(function(r){return r.dataset.st==='venc';}).length+')'}
      ];
      var inpMod=mk('input','m-items-busca'); inpMod.type='search';
      inpMod.placeholder='Filtrar itens por nº, descrição, CATMAT, ND ou fornecedor…';

      var wrap=mk('div','tblwrap'), t=mk('table','m-modal-tb'), thead=mk('thead'), htr=mk('tr');
      ['Item','Descrição / CATMAT','Ata','ND','Qtd. Aut.','Saldo','Vlr. unit.','Cota OM','Saldo (R$)','Situação']
        .forEach(function(x,ix){var th=mk('th',(ix===0||(ix>=4&&ix<=8))?'num':null,x); htr.appendChild(th);});
      thead.appendChild(htr); t.appendChild(thead);
      var tbM=mk('tbody'), linhasMod=[];
      itensPg.forEach(function(r){
        var dx=r.dataset, qautV=parseFloat(dx.qaut)||0, vuV=parseFloat(dx.vu)||0, saldoV=parseFloat(dx.saldo)||0;
        var row=mk('tr'); row.tabIndex=0; row.title='Clique para ver detalhes do item';
        row.appendChild(mk('td','num', r.cells[2].textContent.trim()));
        var tdDesc=mk('td',null); tdDesc.style.minWidth='200px';
        tdDesc.appendChild(mk('div',null,(dx.desc||r.cells[3].textContent.trim()).slice(0,140)));
        row.appendChild(tdDesc);
        row.appendChild(mk('td',null, dx.nrata||'—'));
        row.appendChild(mk('td','nd', dx.nd||'—'));
        row.appendChild(mk('td','num', qtd(dx.qaut)));
        row.appendChild(mk('td','num', qtd(dx.saldo)));
        row.appendChild(mk('td','num', money(dx.vu)));
        row.appendChild(mk('td','num', money(qautV*vuV)));
        row.appendChild(mk('td','num', money(dx.cap)));
        var tdSt=mk('td',null);
        tdSt.appendChild(mk('span','tag tag-'+(dx.st||'semdados'), dx.stlabel||dx.st||'—'));
        row.appendChild(tdSt);
        row.addEventListener('click',function(){ detalheItem(r, function(){ detalhePregao(key); }); });
        row.addEventListener('keydown',function(e){ if(e.key==='Enter'||e.key===' '){ e.preventDefault(); detalheItem(r, function(){ detalhePregao(key); }); }});
        tbM.appendChild(row);
        linhasMod.push({row:row, st:dx.st, saldo:saldoV, txt:(r.cells[2].textContent+' '+(dx.desc||'')+' '+(dx.catmat||'')+' '+(dx.nd||'')+' '+(dx.forn||'')+' '+(dx.nrata||'')).toLowerCase()});
      });
      function filtrarItensModal(){
        var q=inpMod.value.trim().toLowerCase();
        linhasMod.forEach(function(it){
          var okMod=(filtroMod==='all')||(filtroMod==='saldo'&&it.saldo>0&&it.st!=='venc')||(filtroMod==='zero'&&it.saldo<=0&&it.st!=='venc')||(filtroMod==='venc'&&it.st==='venc');
          var okQ=!q||it.txt.indexOf(q)!==-1;
          it.row.style.display=(okMod&&okQ)?'':'none';
        });
      }
      btsMod.forEach(function(bInfo,idx){
        var b=mk('button',null,bInfo.l); b.type='button'; b.setAttribute('aria-pressed',idx===0?'true':'false');
        b.onclick=function(){
          [].forEach.call(segMod.children,function(x){x.setAttribute('aria-pressed','false');});
          b.setAttribute('aria-pressed','true'); filtroMod=bInfo.k; filtrarItensModal();
        };
        segMod.appendChild(b);
      });
      inpMod.oninput=filtrarItensModal;
      toolbar.appendChild(segMod); toolbar.appendChild(inpMod);
      modalBody.appendChild(toolbar);
      t.appendChild(tbM); wrap.appendChild(t); modalBody.appendChild(wrap);
    } else {
      modalBody.appendChild(mk('p','cap','Nenhum item detalhado encontrado para este pregão.'));
    }
  }

  function ligarDetalhe(sel, fn){
    var corpoT=document.querySelector(sel);
    if(!corpoT) return;
    corpoT.addEventListener('click',function(e){
      if(e.target.closest('a') || e.target.closest('button')) return;
      var tr=e.target.closest('tr'); if(!tr||!tr.dataset.key) return;
      fn(tr); abrirModal();
    });
    corpoT.addEventListener('keydown',function(e){
      if(e.key!=='Enter' && e.key!==' ') return;
      var tr=e.target.closest('tr'); if(!tr||!tr.dataset.key) return;
      e.preventDefault(); fn(tr); abrirModal();
    });
  }
  ligarDetalhe('#tb tbody', detalheItem);
  ligarDetalhe('#tbPlan tbody', detalhePregao);
  ligarDetalhe('#tbSagGer tbody', detalhePregao);
  ligarDetalhe('#tbSagPart tbody', detalhePregao);
  ligarDetalhe('#tbSagCarona tbody', detalhePregao);
  ligarDetalhe('#tbVenc', detalhePregao);
})();
</script>
</body>
</html>
"""


def _max_data_coleta(linhas: list[dict]):
    datas = [d for d in (data_br(r.get("Data_Coleta")) for r in linhas) if d]
    return max(datas) if datas else None


def _ultima_posicao_historico():
    caminho = os.path.join(DATA, "history.json")
    if not os.path.exists(caminho):
        return None
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            hist = json.load(f)
        datas = [d for d in (data_br(h.get("posicao")) for h in hist) if d]
        return max(datas) if datas else None
    except (json.JSONDecodeError, OSError, TypeError):
        return None


def carregar_dados() -> tuple[list[dict], bool]:
    """Carrega a planilha consolidada (local via SOURCE_XLSX ou Drive) uma única vez."""
    local = os.environ.get("SOURCE_XLSX", "").strip()
    if local:
        print(f"[INFO] Usando arquivo local: {local}")
        with open(local, "rb") as f:
            fobj = io.BytesIO(f.read())
    else:
        fid = os.environ.get("DRIVE_FILE_ID", "").strip() or DRIVE_FILE_ID_PADRAO
        if "COLOQUE_AQUI" in fid:
            raise RuntimeError(
                "Defina DRIVE_FILE_ID (secret/variável) ou edite DRIVE_FILE_ID_PADRAO no script."
            )
        fobj = baixar_do_drive(fid)

    linhas = carregar_linhas(fobj)
    # Compras gravadas pelo robô sob a gerenciadora errada (ex.: 160274 · 90001/2025,
    # cópia de 160321): fora antes de tudo, para não contar capacidade, cota e
    # homologado em dobro nem consultar a API por um pregão que não é aquele.
    linhas = remover_clones(linhas)
    return linhas, bool(local)


def gerar(unidades: list[dict], destino: str, modo: str,
          linhas: list[dict], ctx_global,
          resultados_cache: dict[str, dict] | None = None,
          hist_bcms: list[dict] | None = None) -> list[str]:
    """Gera as páginas HTML na pasta `destino` a partir dos dados já coletados.

    - modo="baaplog": gera `index.html` consolidado das 6 OMDS + `<slug>.html` por unidade
      (incluindo `bcms.html`, `ba-ap-log.html`, `1o-d-sup.html`, `bmsa.html`, `d-c-mun.html`, `ect.html`).
    - modo="bcms": gera exclusivamente `index.html` do BCMS (UASG 160329), sem seletor de OMDS
      e sem dados ou links de outras unidades.
    """
    global UASG_ALVO, NOME_UNIDADE, NOME_CURTO
    os.makedirs(destino, exist_ok=True)
    gerados: list[str] = []

    if modo == "bcms":
        u_bcms = next((u for u in unidades if u["uasg"] == "160329"), unidades[0])
        UASG_ALVO, NOME_UNIDADE, NOME_CURTO = u_bcms["uasg"], u_bcms["nome"], u_bcms["sigla"]
        mu_bcms = etl(linhas, ctx_global, uasgs={u_bcms["uasg"]}, incluir_rede_omds=False)
        if not mu_bcms["itens"]:
            print(f"[AVISO] {u_bcms['sigla']} (UASG {u_bcms['uasg']}) sem dados — saída bcms/ não gerada.")
            return gerados
        hist = hist_bcms if hist_bcms is not None else atualizar_historico(mu_bcms, "history.json")
        arq = os.path.join(destino, "index.html")
        with open(arq, "w", encoding="utf-8") as f:
            f.write(render(mu_bcms, hist, {}, modo="bcms", ativa=u_bcms))
        gerados.append(arq)
        print(f"[OK] bcms/index.html (BCMS exclusivo): {fmt_brl(mu_bcms['cap_total'])} "
              f"({mu_bcms['n_itens']} itens, {mu_bcms['n_pregoes']} pregões; SAG: {fmt_brl(mu_bcms['tot_sag_geral'])})")
        return gerados

    # Modo Ba Ap Log (site/): consolidado das 6 UASGs em index.html + páginas individuais por OMDS
    resultados = resultados_cache or {}
    com_dados = set(resultados)

    # 1) Página consolidada (site/index.html)
    uasgs_com_dados = {u["uasg"] for u in unidades if u["uasg"] in com_dados}
    UASG_ALVO, NOME_UNIDADE, NOME_CURTO = "ALL", UNIDADE_CONSOLIDADA["nome"], UNIDADE_CONSOLIDADA["sigla"]
    mu_cons = etl(linhas, ctx_global, uasgs=uasgs_com_dados, incluir_rede_omds=True)
    hist_cons = atualizar_historico(mu_cons, "history_baaplog.json")
    arq_cons = os.path.join(destino, "index.html")
    with open(arq_cons, "w", encoding="utf-8") as f:
        f.write(render(mu_cons, hist_cons, resultados, modo="baaplog", ativa=UNIDADE_CONSOLIDADA))
    gerados.append(arq_cons)
    print(f"[OK] index.html (Consolidado Ba Ap Log · {len(uasgs_com_dados)} OM): {fmt_brl(mu_cons['cap_total'])} "
          f"({mu_cons['n_itens']} itens, {mu_cons['n_pregoes']} pregões)")

    # 2) Páginas individuais por OMDS (<slug>.html, incluindo bcms.html)
    for u in unidades:
        if u["uasg"] not in com_dados:
            print(f"[AVISO] {u['sigla']} (UASG {u['uasg']}) sem dados — página não gerada.")
            continue
        UASG_ALVO, NOME_UNIDADE, NOME_CURTO = u["uasg"], u["nome"], u["sigla"]
        mu = resultados[u["uasg"]]
        hist = (hist_bcms if hist_bcms is not None else atualizar_historico(mu, "history.json")) if u["uasg"] == "160329" else []
        arq_nome = pagina_da_unidade(u, "baaplog")
        arq = os.path.join(destino, arq_nome)
        with open(arq, "w", encoding="utf-8") as f:
            f.write(render(mu, hist, resultados, modo="baaplog", ativa=u))
        gerados.append(arq)
        print(f"[OK] {arq_nome}: {fmt_brl(mu['cap_total'])} "
              f"({mu['n_itens']} itens, {mu['n_pregoes']} pregões; adesões: "
              f"{sum(1 for p in mu['sag_caronas'] if p.get('saldo_zerado'))} de {len(mu['sag_caronas'])} "
              f"com saldo p/ empenho zerado, "
              f"{sum(1 for p in mu['sag_caronas'] if p.get('limite_50_atingido'))} no limite 50% aderido, "
              f"{sum(1 for p in mu['sag_caronas'] if p.get('hom_diverge'))} com atas ≠ PNCP)")

    return gerados


# ---------------------------------------------------------------- main
def main() -> int:
    global UASG_ALVO, NOME_UNIDADE, NOME_CURTO, UASG_PRIMARIO, _HOMOLOGADO_ARP
    try:
        linhas, eh_local = carregar_dados()
    except RuntimeError as exc:
        print(f"[ERRO] {exc}")
        return 2

    if (not eh_local
            and os.path.exists(os.path.join(SITE, "index.html"))
            and os.path.exists(os.path.join(SITE, "bcms", "index.html"))):
        data_xlsx = _max_data_coleta(linhas)
        data_hist = _ultima_posicao_historico()
        if data_xlsx and data_hist and data_xlsx < data_hist:
            print(
                f"[AVISO] Planilha do Drive ({data_xlsx:%d/%m/%Y}) é mais antiga que a posição "
                f"já publicada ({data_hist:%d/%m/%Y}). Preservando site/ atual para evitar regressão."
            )
            try:
                import build_pregoes_dashboard
                build_pregoes_dashboard.main()
            except Exception as e:
                print(f"[INFO] build_pregoes_dashboard: {e}")
            return 0

    # 0) Homologado do pregão inteiro das adesões (API do Compras.gov.br, com cache).
    _HOMOLOGADO_ARP = homologado_arp.atualizar(
        _pregoes_carona(linhas), os.path.join(DATA, "arp_homologado.json"))

    # 1) Coleta / ETL de cada OMDS (mesmas linhas, filtro por UASG). Guarda as que têm dados.
    ctx_global = _extrair_contexto_global(linhas)
    resultados: dict = {}
    for u in UNIDADES:
        UASG_ALVO, NOME_UNIDADE, NOME_CURTO = u["uasg"], u["nome"], u["sigla"]
        mu = etl(linhas, ctx_global, uasgs={u["uasg"]}, incluir_rede_omds=True)
        if mu["itens"]:
            resultados[u["uasg"]] = mu
    if not resultados:
        print("[ERRO] Nenhuma OMDS com dados no consolidado — abortando.")
        return 3

    hist_bcms = atualizar_historico(resultados["160329"], "history.json") if "160329" in resultados else []

    # 2) Geração das duas saídas a partir da mesma coleta:
    #    - site/       → Base de Apoio Logístico (Consolidado 6 OMDS + páginas individuais)
    #    - site/bcms/  → BCMS exclusivo (UASG 160329)
    gerar(UNIDADES, SITE, "baaplog", linhas, ctx_global, resultados_cache=resultados, hist_bcms=hist_bcms)
    unidades_bcms = [u for u in UNIDADES if u["uasg"] == "160329"]
    gerar(unidades_bcms, os.path.join(SITE, "bcms"), "bcms", linhas, ctx_global, hist_bcms=hist_bcms)

    # 3) Pós-processamento e compilação dos portais de pregões PNCP (site/ e site/bcms/)
    try:
        import build_pregoes_dashboard
        build_pregoes_dashboard.main()
    except Exception as e:
        print(f"[INFO] build_pregoes_dashboard: {e}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
