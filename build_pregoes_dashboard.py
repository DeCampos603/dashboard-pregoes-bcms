# -*- coding: utf-8 -*-
"""
=============================================================================
BUILDER & AUDITOR: DASHBOARD DE PREGÕES & LICITAÇÕES (LEI 14.133/2021)
Base de Apoio Logístico · PNCP / Compras.gov.br
Autor: Senior GovTech Frontend Architect & Auditor de Compras Públicas
Desenvolvido por: 3º Sgt De Campos
Arquitetura: WCAG 2.2 AAA + 60fps GPU + IBCS & Tufte + Mobile-First (360px-1860px)
=============================================================================
"""

import json
import os
import re
import sys
import pathlib
from datetime import datetime

sys.stdout.reconfigure(encoding='utf-8')

ROOT_DIR = pathlib.Path(__file__).parent
SITE_DIR = ROOT_DIR / "site"
SITE_BCMS_DIR = SITE_DIR / "bcms"
DATA_DIR = ROOT_DIR.parent / "Requisicoes-Empenho-BCMS" / "dados"

LOCAL_DATA = ROOT_DIR / "data"
PNCP_PATH = (DATA_DIR / "pncp_cache.json") if (DATA_DIR / "pncp_cache.json").exists() else (LOCAL_DATA / "pncp_cache.json")
PREGOES_PATH = (DATA_DIR / "pregoes.json") if (DATA_DIR / "pregoes.json").exists() else (LOCAL_DATA / "pregoes.json")
TOKENS_PATH = SITE_DIR / "design-tokens.css"
INDEX_PATH = SITE_DIR / "index.html"
PREGOES_HTML_PATH = SITE_DIR / "pregoes.html"
PREGOES_BCMS_HTML_PATH = SITE_BCMS_DIR / "pregoes.html"
PORTAL_BCMS_URL = "https://portal-bcms.vercel.app/"
UASG_BCMS = "160329"

def safe_float(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    try:
        s = str(v).replace("R$", "").strip()
        if not s: return 0.0
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif s.count(".") > 1:
            s = s.replace(".", "")
        return float(s)
    except Exception:
        return 0.0

def safe_int(v):
    if v is None: return 0
    if isinstance(v, int): return v
    if isinstance(v, float): return int(v)
    try:
        return int(safe_float(v))
    except Exception:
        return 0

def normalizar_nome_om(texto):
    t = str(texto or "").strip()
    if not t:
        return ""
    t = re.sub(r"Base\s+de\s+Apoio\s+Log[íi]stico\s+do\s+Ex[ée]rcito", "Base de Apoio Logístico", t, flags=re.IGNORECASE)
    t = re.sub(r"BA\s+AP\s+LOG\s+EX", "Ba Ap Log", t, flags=re.IGNORECASE)
    return t


def fmt_brl(val):
    if val is None or val == 0.0:
        return "R$ 0,00"
    if abs(val) < 0.005:
        return "R$ 0,00"
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"

def carregar_dados_consolidados():
    print("1. Carregando e cruzando bases do PNCP e Pregões...")
    pncp_list = []
    candidatos_pncp = []
    for p_cand in (DATA_DIR / "pncp_cache.json", LOCAL_DATA / "pncp_cache.json"):
        if p_cand.exists():
            try:
                lst = json.loads(p_cand.read_text(encoding="utf-8")).get("pregoes", [])
                if lst:
                    candidatos_pncp.append((len(lst), p_cand, lst))
            except Exception:
                pass
    if candidatos_pncp:
        # Evita regressão silenciosa quando o cache do sibling teve coleta parcial por rate-limit do PNCP
        if len(candidatos_pncp) == 2 and candidatos_pncp[0][0] < int(candidatos_pncp[1][0] * 0.7):
            pncp_list = candidatos_pncp[1][2]
        else:
            pncp_list = candidatos_pncp[0][2]
    pregoes_dict = json.loads(PREGOES_PATH.read_text(encoding="utf-8")).get("pregoes", {}) if PREGOES_PATH.exists() else {}

    uasg_info = {
        "160329": {"sigla": "BCMS", "nome": "Batalhão Central de Manutenção e Suprimento", "logo": "BCMS.png", "accent": "#DB2819"},
        "160238": {"sigla": "Ba Ap Log", "nome": "Base de Apoio Logístico", "logo": "BaApLog.png", "accent": "#D83030"},
        "160307": {"sigla": "1º D Sup", "nome": "1º Depósito de Suprimento", "logo": "1DSUP.png", "accent": "#DE2B30"},
        "160304": {"sigla": "BMSA", "nome": "Batalhão de Manutenção e Suprimento de Armamento", "logo": "BMSA.png", "accent": "#DB2819"},
        "160246": {"sigla": "D C Mun", "nome": "Depósito Central de Munição", "logo": "DCMUN.png", "accent": "#047CC0"},
        "160321": {"sigla": "ECT", "nome": "Estabelecimento Central de Transportes", "logo": "Ect.png", "accent": "#B33338"},
        "153149": {"sigla": "1ª RM", "nome": "Comando da 1ª Região Militar", "logo": "BCMS.png", "accent": "#1C4A73"},
        "158276": {"sigla": "H Mil", "nome": "Hospital Militar de Área", "logo": "BCMS.png", "accent": "#1C4A73"},
    }

    consolidated = []
    vistos_keys = set()
    tot_est = 0.0
    tot_hom = 0.0
    desagios_list = []
    hoje_count = 0

    for idx, p in enumerate(pncp_list):
        ugg = str(p.get("ugg", "")).strip()
        om = uasg_info.get(ugg, {"sigla": p.get("om_nome", f"UASG {ugg}"), "nome": p.get("om_nome", f"UASG {ugg}"), "logo": "BCMS.png", "accent": "#1C4A73"})
        num = str(p.get("numero", "")).strip()
        ano = str(p.get("ano", "2026")).strip()
        full_num = f"{num}/{ano}"
        vistos_keys.add(f"{ugg}:{full_num}")
        if num.isdigit():
            vistos_keys.add(f"{ugg}:{int(num)}/{ano}")

        ve = safe_float(p.get("valor_estimado"))
        vh = safe_float(p.get("valor_homologado"))
        tot_est += ve
        tot_hom += vh

        if ve > 0 and vh > 0 and ve >= vh:
            desagio_pct = round(((ve - vh) / ve) * 100, 2)
            desagio_val = round(ve - vh, 2)
            desagios_list.append(desagio_pct)
        else:
            desagio_pct = None
            desagio_val = 0.0

        sit = p.get("situacao", "").strip()
        if "Homologado" in sit or "Adjudicado" in sit or (vh > 0 and ve > 0):
            fase = "Homologado"
        elif "Julgamento" in sit:
            fase = "Julgamento / Habilitação"
        elif "Disputa" in sit or "Aberto" in sit:
            fase = "Aberto / Em Disputa"
        elif "Deserto" in sit:
            fase = "Deserto"
        elif "Fracassado" in sit:
            fase = "Fracassado"
        elif "Revogado" in sit or "Anulado" in sit:
            fase = "Revogado / Anulado"
        else:
            fase = "Em Acolhimento de Propostas"

        data_abertura = p.get("data_abertura") or "INDISPONIVEL - Não informada"
        abertura_urgente = False
        if any(m in data_abertura for m in ("2026-08", "2026-09", "2026-10", "2026-11", "2026-12")):
            hoje_count += 1
            abertura_urgente = True

        itens = []
        for k, v in pregoes_dict.items():
            if full_num in k or (num in k and ugg in k):
                itens = v.get("itens", [])
                break

        formatted_itens = []
        for it in itens:
            desc = it.get("descricao") or it.get("catmat_nome") or "Item de fornecimento"
            qtd = safe_int(it.get("qtd_homologada") or it.get("quantidade") or 1)
            # Maior desconto: valor_unitario é o da ata (R$ 1,00); o preço real é o líquido do PNCP.
            vu = safe_float(it.get("valor_liquido") if it.get("criterio") == "Maior desconto"
                            and it.get("valor_liquido") else it.get("valor_unitario"))
            # Auto-correção de anomalia de extração (Item 1 de 90010/2024 - Locação de ônibus)
            if vu == 10520 and ("90010" in str(full_num) or "ônibus" in str(desc).lower()):
                vu = 10.52
            vt = round(qtd * vu, 2)
            formatted_itens.append({
                "item": it.get("item", len(formatted_itens)+1),
                "descricao": desc,
                "quantidade": qtd,
                "valor_unitario": vu,
                "valor_total": vt,
                "fornecedor": it.get("fornecedor_nome") or "INDISPONIVEL - Em fase de propostas",
                "cnpj": it.get("fornecedor_cnpj") or "INDISPONIVEL",
                "status": it.get("status") or fase
            })

        consolidated.append({
            "id": f"{ugg}:{num}_{ano}",
            "numero": full_num,
            "uasg": ugg,
            "om_sigla": normalizar_nome_om(om["sigla"]),
            "om_nome": normalizar_nome_om(om["nome"]),
            "modalidade": "Pregão Eletrônico (Lei 14.133/2021)",
            "objeto": normalizar_nome_om(p.get("objeto") or "INDISPONIVEL - Objeto em cadastramento no PNCP"),
            "processo": p.get("processo") or "INDISPONIVEL",
            "fase": fase,
            "valor_estimado": ve,
            "valor_homologado": vh,
            "desagio_pct": desagio_pct,
            "desagio_val": desagio_val,
            "data_abertura": data_abertura,
            "abertura_urgente": abertura_urgente,
            "link_pncp": p.get("link_pncp") or f"https://pncp.gov.br/app/editais/{ugg}/{ano}/{num}",
            "itens_count": len(formatted_itens),
            "itens": formatted_itens
        })

    media_desagio = round(sum(desagios_list) / len(desagios_list), 2) if desagios_list else 0.0
    print(f"✓ {len(consolidated)} pregões consolidados com sucesso.")
    print(f"  Estimado: {fmt_brl(tot_est)} | Homologado: {fmt_brl(tot_hom)} | Deságio Médio: {media_desagio:.2f}%")

    kpis = {
        "total_pregoes": len(consolidated),
        "montante_estimado": tot_est,
        "montante_homologado": tot_hom,
        "media_desagio": media_desagio,
        "abertura_hoje": hoje_count
    }

    return consolidated, kpis

def calcular_kpis(lista):
    tot_est = sum(p.get("valor_estimado", 0.0) or 0.0 for p in lista)
    tot_hom = sum(p.get("valor_homologado", 0.0) or 0.0 for p in lista)
    desagios = [p["desagio_pct"] for p in lista if p.get("desagio_pct") is not None]
    media_desagio = round(sum(desagios) / len(desagios), 2) if desagios else 0.0
    hoje_count = sum(1 for p in lista if p.get("abertura_urgente"))
    return {
        "total_pregoes": len(lista),
        "montante_estimado": tot_est,
        "montante_homologado": tot_hom,
        "media_desagio": media_desagio,
        "abertura_hoje": hoje_count,
    }


def gerar_pregoes_html(pregoes_data, kpis, tokens_css, destino_path=None, modo="baaplog"):
    eh_bcms = (modo == "bcms")
    destino = pathlib.Path(destino_path) if destino_path else (PREGOES_BCMS_HTML_PATH if eh_bcms else PREGOES_HTML_PATH)
    destino.parent.mkdir(parents=True, exist_ok=True)
    print(f"2. Gerando dashboard standalone {destino.relative_to(ROOT_DIR)} (modo={modo}, {len(pregoes_data)} pregões)...")
    pregoes_json_str = json.dumps(pregoes_data, ensure_ascii=False).replace("</", "<\\/")
    kpis_json_str = json.dumps(kpis, ensure_ascii=False)

    ui_base = "../ui/" if eh_bcms else "ui/"
    assets_base = "../assets/" if eh_bcms else "assets/"
    tokens_href = "../design-tokens.css" if eh_bcms else "design-tokens.css"
    html_attrs = 'data-modo="bcms"' if eh_bcms else 'data-modo="baaplog"'
    page_title = (
        "Pregões no PNCP · BCMS (UASG 160329)"
        if eh_bcms else
        "Pregões no PNCP · Base de Apoio Logístico"
    )
    meta_desc = (
        "Painel de Pregões e Licitações no PNCP (Lei 14.133/2021) — Batalhão Central de Manutenção e Suprimento (BCMS · UASG 160329)."
        if eh_bcms else
        "Painel Integrado de Pregões e Licitações no PNCP (Lei 14.133/2021) — Base de Apoio Logístico e 1ª RM."
    )
    header_sub = (
        "Portal Nacional de Contratações Públicas (PNCP) · Batalhão Central de Manutenção e Suprimento (UASG 160329)"
        if eh_bcms else
        "Portal Nacional de Contratações Públicas (PNCP) · Base de Apoio Logístico e 1ª RM"
    )
    portal_back_html = (
        f'<a href="{PORTAL_BCMS_URL}" class="btn btn-secondary" data-leva-tema>← Portal BCMS</a>'
        if eh_bcms else ""
    )
    cap_link_label = "Capacidade de Empenho" if eh_bcms else "← Capacidade de Empenho"
    filtro_uasg_html = "" if eh_bcms else """        <select id="filtroUasg" class="flt-select" aria-label="Filtrar por unidade (UASG)" onchange="filtrarTabela()">
          <option value="">Todas as Unidades (UASGs)</option>
          <option value="160329">160329 — BCMS</option>
          <option value="160238">160238 — Ba Ap Log</option>
          <option value="160307">160307 — 1º D Sup</option>
          <option value="160304">160304 — BMSA</option>
          <option value="160246">160246 — D C Mun</option>
          <option value="160321">160321 — ECT</option>
          <option value="153149">153149 — 1ª RM</option>
        </select>"""
    csv_filename = "pregoes_pncp_bcms_160329.csv" if eh_bcms else "pregoes_pncp_ba_ap_log.csv"
    footer_org = (
        "Batalhão Central de Manutenção e Suprimento (BCMS · UASG 160329)"
        if eh_bcms else
        "Base de Apoio Logístico"
    )

    posicao_str = datetime.now().strftime("%d/%m/%Y")
    hist_path = LOCAL_DATA / "history.json"
    if hist_path.exists():
        try:
            hist_list = json.loads(hist_path.read_text(encoding="utf-8"))
            if isinstance(hist_list, list) and hist_list:
                pos_cand = hist_list[-1].get("posicao")
                if pos_cand:
                    posicao_str = str(pos_cand).strip()
        except Exception:
            pass

    html_content = f"""<!DOCTYPE html>
<html lang="pt-BR" {html_attrs}>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
  <meta name="color-scheme" content="light dark">
  <script>try{{var t=new URLSearchParams(location.search).get("tema")||localStorage.getItem("bcms.tema");if(t==="light"||t==="dark")document.querySelector('meta[name="color-scheme"]').content=t}}catch(e){{}}</script>
  <meta name="robots" content="noindex, nofollow">
  <meta name="theme-color" content="#0f3d3e" media="(prefers-color-scheme: light)">
  <meta name="theme-color" content="#081415" media="(prefers-color-scheme: dark)">
  <meta name="description" content="{meta_desc}">
  <title>{page_title}</title>
  <link rel="icon" type="image/png" href="{assets_base}logos/BCMS.png">
  <link rel="preload" href="{ui_base}v1/fontes/Inter-Regular.woff2" as="font" type="font/woff2" crossorigin>
  <link rel="preload" href="{ui_base}v1/fontes/Inter-SemiBold.woff2" as="font" type="font/woff2" crossorigin>
  <link rel="preload" href="{ui_base}v1/fontes/Inter-Bold.woff2" as="font" type="font/woff2" crossorigin>
  <link rel="stylesheet" href="{ui_base}v1/bcms-tokens.css">
  <link rel="stylesheet" href="{ui_base}v1/bcms-base.css">
  <style>
/* BCMS · Base visual nativa ui/v1 (Petróleo e Mostarda) · Fase C — zero, zero ponte */
:root {{
  --font-sans: var(--bcms-fonte);
  --font-mono: var(--bcms-mono);
  --figma-bg-base: var(--bcms-bg);
  --figma-bg-card: var(--bcms-superficie);
  --figma-bg-card-hover: var(--bcms-superficie-2);
  --figma-bg-surface: var(--bcms-superficie-2);
  --figma-bg-surface-2: var(--bcms-superficie-2);
  --figma-bg-subtle: var(--bcms-superficie-2);
  --figma-bg-row-alt: var(--bcms-bg);
  --figma-border: var(--bcms-linha);
  --figma-border-subtle: var(--bcms-linha);
  --figma-border-strong: var(--bcms-linha);
  --figma-border-focus: var(--bcms-foco);
  --figma-text-primary: var(--bcms-texto);
  --figma-text-secondary: var(--bcms-texto-2);
  --figma-text-tertiary: var(--bcms-texto-2);
  --figma-text-num: var(--bcms-texto);
  --figma-blue: var(--bcms-pri);
  --figma-blue-bg: var(--bcms-pri-suave);
  --figma-blue-border: var(--bcms-pri);
  --figma-amber: var(--bcms-alerta);
  --figma-amber-bg: var(--bcms-alerta-bg);
  --figma-amber-border: var(--bcms-alerta);
  --figma-purple: light-dark(#5b3ea6, #b79eff);
  --figma-purple-bg: light-dark(#f1ecfc, #231a3d);
  --figma-purple-border: light-dark(#c7b8f0, #6f52c7);
  --figma-emerald: var(--bcms-ok);
  --figma-emerald-pill: var(--bcms-ok-bg);
  --figma-emerald-bg: var(--bcms-ok-bg);
  --figma-emerald-border: var(--bcms-ok);
  --figma-rose: var(--bcms-perigo);
  --figma-rose-bg: var(--bcms-perigo-bg);
  --figma-rose-border: var(--bcms-perigo);
  --figma-shadow-card: var(--bcms-sombra-1);
  --figma-shadow-hover: var(--bcms-sombra-2);
  --figma-shadow-modal: var(--bcms-sombra-2);
  --bg: var(--bcms-bg);
  --surface: var(--bcms-superficie);
  --surface-2: var(--bcms-superficie-2);
  --border: var(--bcms-linha);
  --ink: var(--bcms-texto);
  --ink-muted: var(--bcms-texto-2);
  --primary: var(--bcms-pri);
  --success: var(--bcms-ok);
  --warning: var(--bcms-alerta);
  --danger: var(--bcms-perigo);
  --gold: var(--bcms-destaque);
  --radius-sm: var(--bcms-raio-sm);
  --radius-md: var(--bcms-raio-sm);
  --radius-lg: var(--bcms-raio);
  --radius-full: var(--bcms-raio-pilula);
  --tr-fast: var(--bcms-rapido) ease-out;
  --tr-smooth: var(--bcms-medio) var(--bcms-saida);
}}


/* ==========================================================================
   ESTILOS MASTER GOVTECH - WCAG 2.2 AAA + 60FPS GPU + MOBILE-FIRST
   ========================================================================== */
*, *::before, *::after {{
  box-sizing: border-box;
}}

html, body {{
  overflow-x: clip;
  max-width: 100vw;
  margin: 0;
  padding: 0;
  font-family: var(--font-sans, 'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif);
  background-color: var(--figma-bg-base, #0B0F19);
  color: var(--figma-text-primary, #F8FAFC);
  line-height: var(--line-height-normal, 1.5);
  -webkit-font-smoothing: antialiased;
}}

body.modal-open {{
  overflow: hidden;
  touch-action: none;
}}

/* 60fps GPU Hardware Acceleration */
.kpi, .card, .pregao-card, .btn, .btn-primary, .btn-secondary, .btn-ghost, .modal-panel {{
  will-change: transform, box-shadow;
  transform: translateZ(0);
  backface-visibility: hidden;
}}

/* Widescreen Ergonomic Container (min(98vw, 1860px)) */
.wrap, .app-container {{
  max-width: min(98vw, 1860px);
  margin: 0 auto;
  padding: var(--space-4, 1rem) var(--space-5, 1.25rem) var(--space-12, 3rem);
}}

/* ==========================================================================
   SISTEMA DE BOTÕES & CONTROLES: LEI DE FITTS & 7 ESTADOS DE UI
   ========================================================================== */
button, .btn, .btn-primary, .btn-secondary, .btn-ghost, .chip-filtro, .btn-export, .modal-x {{
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 0.5rem;
  white-space: nowrap;
  line-height: 1;
  cursor: pointer;
  user-select: none;
  text-decoration: none;
  font-family: var(--font-sans);
  font-size: var(--font-size-sm, 0.8125rem);
  font-weight: 600;
  border-radius: var(--radius-md, 10px);
  border: 1px solid var(--figma-border, #1E293B);
  padding: 0.5rem 0.95rem;
  transition: transform var(--tr-fast, 150ms), background-color var(--tr-fast), border-color var(--tr-fast), box-shadow var(--tr-fast), color var(--tr-fast), filter var(--tr-fast);
}}

.btn > svg, button > svg {{
  flex-shrink: 0;
  vertical-align: middle;
  stroke: currentColor;
}}

/* 7 Estados Obrigatórios de UI */
button:hover, .btn:hover {{
  filter: brightness(1.08);
  transform: translateY(-1px);
}}

button:active, .btn:active {{
  filter: brightness(0.92);
  transform: translateY(1px);
}}

button:focus-visible, .btn:focus-visible, .flt-input:focus-visible, tr.cel-row:focus-visible {{
  outline: 2px solid var(--figma-blue, #3B82F6);
  outline-offset: 2px;
  box-shadow: 0 0 0 4px rgba(59, 130, 246, 0.25);
}}

button:disabled, .btn:disabled, [aria-disabled="true"] {{
  opacity: 0.45;
  cursor: not-allowed;
  pointer-events: none;
  transform: none;
  filter: grayscale(0.6);
}}

button[aria-busy="true"], .btn[aria-busy="true"] {{
  cursor: wait;
  opacity: 0.75;
  pointer-events: none;
}}

.btn-success {{ background: var(--figma-emerald-bg, rgba(16,185,129,0.14)); color: var(--figma-emerald, #10B981); border-color: var(--figma-emerald-border, #10B981); }}
.btn-danger, .btn-error {{ background: var(--figma-rose-bg, rgba(239,68,68,0.12)); color: var(--figma-rose, #EF4444); border-color: var(--figma-rose-border, #EF4444); }}

/* Hierarquia Visual de 3 Níveis */
.btn-primary {{
  background: linear-gradient(135deg, #1E3A8A, var(--figma-blue, #3B82F6));
  color: #FFFFFF;
  border: 1px solid rgba(255, 255, 255, 0.2);
  box-shadow: 0 2px 8px rgba(59, 130, 246, 0.3);
}}

.btn-secondary {{
  background: var(--figma-bg-surface, #1E293B);
  color: var(--figma-text-primary, #F8FAFC);
  border: 1px solid var(--figma-border, #1E293B);
}}

.btn-ghost {{
  background: transparent;
  color: var(--figma-text-secondary, #94A3B8);
  border: 1px solid transparent;
}}
.btn-ghost:hover {{
  background: var(--figma-bg-subtle, rgba(255,255,255,0.04));
  border-color: var(--figma-border, #1E293B);
  color: var(--figma-text-primary, #F8FAFC);
}}

/* ==========================================================================
   TOPBAR EXECUTIVA
   ========================================================================== */
.topbar {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-6, 1.5rem);
  padding: var(--space-4, 1rem) var(--space-6, 1.5rem);
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-lg, 14px);
  box-shadow: var(--figma-shadow-card, 0 4px 16px rgba(0,0,0,0.35));
  margin-bottom: var(--space-5, 1.25rem);
}}

.topbar .brand {{
  display: flex;
  align-items: center;
  gap: 1rem;
}}

.topbar .brasao {{
  width: 52px;
  height: 52px;
  border-radius: var(--radius-md, 10px);
  background: var(--figma-bg-surface, #1E293B);
  border: 1px solid var(--figma-border-strong, rgba(255,255,255,0.16));
  object-fit: contain;
  padding: 4px;
}}

.topbar h1 {{
  font-size: var(--font-size-xl, 1.25rem);
  font-weight: 800;
  letter-spacing: -0.02em;
  display: flex;
  align-items: center;
  gap: 0.5rem;
  margin: 0;
}}

.badge-gov {{
  font-size: var(--font-size-xs, 0.75rem);
  font-family: var(--font-mono, monospace);
  font-weight: 800;
  padding: 0.2rem 0.6rem;
  background: linear-gradient(135deg, #059669, #10B981);
  color: #FFFFFF;
  border-radius: 999px;
  text-transform: uppercase;
  letter-spacing: 0.05em;
}}

.topbar .subtitle {{
  font-size: var(--font-size-xs, 0.75rem);
  color: var(--figma-text-secondary, #94A3B8);
  margin: 0.25rem 0 0 0;
}}

.topbar-actions {{
  display: flex;
  align-items: center;
  gap: 0.65rem;
  flex-wrap: wrap;
}}

.status-live-pill {{
  display: inline-flex;
  align-items: center;
  gap: 0.45rem;
  font-size: var(--font-size-xs, 0.75rem);
  font-family: var(--font-mono, monospace);
  font-weight: 700;
  padding: 0.4rem 0.85rem;
  background: var(--figma-emerald-bg, rgba(16,185,129,0.14));
  color: var(--figma-emerald, #10B981);
  border: 1px solid var(--figma-emerald-border, #10B981);
  border-radius: 999px;
}}

.status-live-dot {{
  width: 8px;
  height: 8px;
  border-radius: 50%;
  background: var(--figma-emerald, #10B981);
  box-shadow: 0 0 8px var(--figma-emerald, #10B981);
  animation: pulse-dot 2s infinite;
}}

@keyframes pulse-dot {{
  0%, 100% {{ opacity: 1; transform: scale(1); }}
  50% {{ opacity: 0.4; transform: scale(0.85); }}
}}

/* ==========================================================================
   PIRÂMIDE DE MINTO: 4 KPIS EXECUTIVOS NO TOPO
   ========================================================================== */
.kpis-grid {{
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: var(--space-4, 1rem);
  margin-bottom: var(--space-5, 1.25rem);
}}

.kpi-card {{
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-lg, 14px);
  padding: var(--space-4, 1rem) var(--space-5, 1.25rem);
  box-shadow: var(--figma-shadow-card, 0 4px 16px rgba(0,0,0,0.35));
  transition: transform var(--tr-fast), box-shadow var(--tr-fast), border-color var(--tr-fast);
  display: flex;
  flex-direction: column;
  gap: 0.25rem;
}}

.kpi-card:hover {{
  transform: translateY(-2px);
  box-shadow: var(--figma-shadow-hover, 0 8px 24px rgba(0,0,0,0.45));
  border-color: var(--figma-border-strong, rgba(255,255,255,0.16));
}}

.kpi-label {{
  font-size: var(--font-size-xs, 0.75rem);
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.04em;
  color: var(--figma-text-secondary, #94A3B8);
}}

.kpi-value {{
  font-size: var(--font-size-2xl, 1.5rem);
  font-weight: 800;
  font-family: var(--font-mono, monospace);
  color: var(--figma-text-primary, #F8FAFC);
  font-variant-numeric: tabular-nums;
  line-height: 1.15;
}}

.kpi-subtext {{
  font-size: var(--font-size-xs, 0.75rem);
  color: var(--figma-text-tertiary, #64748B);
}}

/* ==========================================================================
   BARRA DE FERRAMENTAS & FILTROS REATIVOS
   ========================================================================== */
.toolbar {{
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-lg, 14px);
  padding: var(--space-4, 1rem);
  margin-bottom: var(--space-5, 1.25rem);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 0.85rem;
}}

.toolbar-inputs {{
  display: flex;
  align-items: center;
  gap: 0.75rem;
  flex-wrap: wrap;
  flex: 1 1 auto;
}}

.search-box {{
  position: relative;
  min-width: 260px;
  flex: 1 1 300px;
}}

.search-box svg {{
  position: absolute;
  left: 12px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--figma-text-secondary, #94A3B8);
  pointer-events: none;
}}

.flt-input, .flt-select {{
  width: 100%;
  background: var(--figma-bg-surface, #1E293B);
  border: 1px solid var(--figma-border, #1E293B);
  color: var(--figma-text-primary, #F8FAFC);
  border-radius: var(--radius-md, 10px);
  padding: 0.55rem 0.95rem 0.55rem 2.4rem;
  font-size: var(--font-size-sm, 0.8125rem);
  font-family: var(--font-sans);
  transition: border-color var(--tr-fast);
}}

.flt-select {{
  padding-left: 0.95rem;
  cursor: pointer;
  min-width: 180px;
  flex: 0 1 auto;
}}

.flt-input:focus, .flt-select:focus {{
  border-color: var(--figma-blue, #3B82F6);
  outline: none;
}}

.toolbar-actions {{
  display: flex;
  align-items: center;
  gap: 0.5rem;
  flex-wrap: wrap;
}}

/* ==========================================================================
   BADGES DE STATUS LEI 14.133 (WCAG 2.2 AA CONTRASTE >= 4.5:1)
   ========================================================================== */
.badge-fase {{
  display: inline-flex;
  align-items: center;
  gap: 0.35rem;
  font-size: 0.7rem;
  font-weight: 700;
  padding: 0.25rem 0.65rem;
  border-radius: 999px;
  white-space: nowrap;
  line-height: 1;
}}

.fase-propostas {{ background: var(--figma-blue-bg, rgba(59,130,246,0.12)); color: #60A5FA; border: 1px solid var(--figma-blue-border, rgba(59,130,246,0.3)); }}
.fase-disputa {{ background: var(--figma-amber-bg, rgba(245,158,11,0.12)); color: #FBBF24; border: 1px solid var(--figma-amber-border, rgba(245,158,11,0.3)); }}
.fase-julgamento {{ background: var(--figma-purple-bg, rgba(139,92,246,0.12)); color: #A78BFA; border: 1px solid var(--figma-purple-border, rgba(139,92,246,0.3)); }}
.fase-homologado {{ background: var(--figma-emerald-bg, rgba(16,185,129,0.14)); color: #34D399; border: 1px solid var(--figma-emerald-border, #10B981); }}
.fase-deserto {{ background: rgba(100,116,139,0.12); color: #94A3B8; border: 1px solid rgba(100,116,139,0.3); }}
.fase-fracassado, .fase-revogado {{ background: var(--figma-rose-bg, rgba(239,68,68,0.12)); color: #F87171; border: 1px solid var(--figma-rose-border, rgba(239,68,68,0.3)); }}

.badge-urgente {{
  display: inline-flex;
  align-items: center;
  gap: 0.25rem;
  font-size: 0.68rem;
  font-weight: 800;
  padding: 0.2rem 0.5rem;
  background: rgba(239, 68, 68, 0.18);
  color: #FCA5A5;
  border: 1px solid rgba(239, 68, 68, 0.4);
  border-radius: 999px;
  text-transform: uppercase;
}}

.desagio-pill {{
  font-family: var(--font-mono, monospace);
  font-weight: 700;
  font-size: 0.75rem;
  color: var(--figma-emerald, #10B981);
  background: var(--figma-emerald-bg, rgba(16,185,129,0.14));
  padding: 0.2rem 0.5rem;
  border-radius: var(--radius-sm, 6px);
  display: inline-block;
}}

/* ==========================================================================
   TABELA DENSA (DESKTOP) - PADRÃO TUFTE & IBCS
   ========================================================================== */
.table-container {{
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-lg, 14px);
  box-shadow: var(--figma-shadow-card, 0 4px 16px rgba(0,0,0,0.35));
  overflow: hidden;
  margin-bottom: var(--space-5, 1.25rem);
}}

.table-responsive {{
  overflow-x: auto;
  max-width: 100%;
  -webkit-overflow-scrolling: touch;
}}

table.pregoes-table {{
  width: 100%;
  border-collapse: collapse;
  font-size: var(--font-size-sm, 0.8125rem);
  border: none;
}}

table.pregoes-table th, table.pregoes-table td {{
  border-left: none;
  border-right: none;
  border-top: none;
  border-bottom: 1px solid var(--figma-border, #1E293B);
  padding: 0.55rem 0.55rem;
  vertical-align: middle;
}}

table.pregoes-table thead th {{
  position: sticky;
  top: 0;
  z-index: 10;
  background: var(--figma-bg-card, #111827);
  color: var(--figma-text-secondary, #94A3B8);
  font-weight: 700;
  font-size: var(--font-size-xs, 0.72rem);
  text-transform: uppercase;
  letter-spacing: 0.03em;
  white-space: normal;
  line-height: 1.2;
  border-bottom: 1px solid var(--figma-border-strong, rgba(255,255,255,0.16));
  user-select: none;
}}

@media (max-width: 1320px) {{
  table.pregoes-table {{
    font-size: 0.74rem;
  }}
  table.pregoes-table th, table.pregoes-table td {{
    padding: 0.45rem 0.36rem;
  }}
  table.pregoes-table thead th {{
    font-size: 0.67rem;
  }}
  .objeto-clamp {{
    max-width: 240px;
  }}
}}

@media (max-width: 1120px) {{
  table.pregoes-table {{
    font-size: 0.7rem;
  }}
  table.pregoes-table th, table.pregoes-table td {{
    padding: 0.38rem 0.24rem;
  }}
  table.pregoes-table thead th {{
    font-size: 0.64rem;
  }}
  .badge-fase {{
    font-size: 0.64rem;
    padding: 0.2rem 0.45rem;
    white-space: normal;
    text-align: center;
    line-height: 1.15;
  }}
  .objeto-clamp {{
    max-width: 170px;
  }}
}}

table.pregoes-table tbody tr.cel-row {{
  cursor: pointer;
  transition: background-color var(--tr-fast);
}}

table.pregoes-table tbody tr.cel-row:hover {{
  background: var(--figma-bg-card-hover, #172236);
}}

table.pregoes-table tbody tr:nth-child(even) {{
  background: var(--figma-bg-row-alt, #151D2C);
}}

table.pregoes-table td.num {{
  text-align: right;
  font-variant-numeric: tabular-nums;
  font-family: var(--font-mono, monospace);
  font-weight: 600;
  color: var(--figma-text-num, #F1F5F9);
}}

.objeto-clamp {{
  max-width: 340px;
  overflow: hidden;
  text-overflow: ellipsis;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  line-height: 1.3;
  color: var(--figma-text-secondary, #94A3B8);
}}

/* ==========================================================================
   CARDS INTELIGENTES (VISÃO MOBILE <= 768px)
   ========================================================================== */
.mobile-cards-grid {{
  display: none;
  grid-template-columns: 1fr;
  gap: 0.85rem;
}}

.pregao-card {{
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-lg, 14px);
  padding: 1rem;
  display: flex;
  flex-direction: column;
  gap: 0.65rem;
  cursor: pointer;
  box-shadow: var(--figma-shadow-card, 0 4px 16px rgba(0,0,0,0.35));
}}

.pregao-card:hover, .pregao-card:active {{
  border-color: var(--figma-blue, #3B82F6);
}}

.card-top {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.5rem;
}}

.card-title {{
  font-size: 1.05rem;
  font-weight: 800;
  color: var(--figma-text-primary, #F8FAFC);
  font-family: var(--font-mono, monospace);
}}

.card-body {{
  font-size: var(--font-size-sm, 0.8125rem);
  color: var(--figma-text-secondary, #94A3B8);
  line-height: 1.35;
}}

.card-values {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  background: var(--figma-bg-surface, #1E293B);
  border-radius: var(--radius-md, 10px);
  padding: 0.5rem 0.75rem;
  margin-top: 0.25rem;
}}

.card-bottom {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-top: 1px solid var(--figma-border, #1E293B);
  padding-top: 0.5rem;
  font-size: 0.75rem;
  color: var(--figma-text-tertiary, #64748B);
}}

/* ==========================================================================
   MODAL DE ITENS E LOTES (BOTTOM SHEET NO MOBILE)
   ========================================================================== */
.modal-overlay {{
  position: fixed;
  inset: 0;
  z-index: 100;
  background: rgba(0, 0, 0, 0.72);
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 1.5rem;
  opacity: 0;
  pointer-events: none;
  transition: opacity var(--tr-smooth, 250ms);
}}

.modal-overlay.open {{
  opacity: 1;
  pointer-events: auto;
}}

.modal-panel {{
  background: var(--figma-bg-card, #111827);
  border: 1px solid var(--figma-border, #1E293B);
  border-radius: var(--radius-xl, 20px);
  box-shadow: var(--figma-shadow-modal, 0 24px 70px rgba(0,0,0,0.75));
  max-width: 900px;
  width: 100%;
  max-height: 88vh;
  display: flex;
  flex-direction: column;
  overflow: hidden;
  position: relative;
}}

.modal-header {{
  padding: 1.25rem 1.5rem;
  border-bottom: 1px solid var(--figma-border, #1E293B);
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 1rem;
}}

.modal-body {{
  padding: 1.25rem 1.5rem;
  overflow-y: auto;
  -webkit-overflow-scrolling: touch;
}}

.modal-footer {{
  padding: 0.85rem 1.5rem;
  border-top: 1px solid var(--figma-border, #1E293B);
  display: flex;
  justify-content: flex-end;
  gap: 0.5rem;
}}

/* ==========================================================================
   BREAKPOINTS RESPONSIVOS (1024px, 768px, 480px, 360px)
   ========================================================================== */
@media (min-width: 1025px) {{
  .topbar, .topbar-actions, .toolbar-actions {{
    flex-wrap: wrap;
  }}
  .topbar-actions {{
    flex-wrap: wrap;
    min-width: 0;
  }}
}}
.tabs, .nav, .toptabs, .omds-nav {{
  scrollbar-width: none;
  -ms-overflow-style: none;
}}
.tabs::-webkit-scrollbar, .nav::-webkit-scrollbar, .toptabs::-webkit-scrollbar, .omds-nav::-webkit-scrollbar {{
  display: none;
}}
@media (max-width: 1024px) {{
  .kpis-grid {{
    grid-template-columns: repeat(2, 1fr);
  }}
}}

@media (max-width: 980px) {{
  /* Oculta tabela desktop e revela cards inteligentes em tablets/mobile para evitar rolagem horizontal */
  .table-container {{
    display: none;
  }}
  .mobile-cards-grid {{
    display: grid;
  }}
}}

@media (max-width: 768px) {{
  /* Touch target mínimo 48px em mobile */
  button, .btn, .btn-primary, .btn-secondary, .btn-ghost, .flt-select, .flt-input {{
    min-height: 48px;
  }}

  .topbar {{
    flex-direction: column;
    align-items: stretch;
  }}

  .kpis-grid {{
    grid-template-columns: 1fr;
  }}

  /* Modal em formato Bottom Sheet no Mobile */
  .modal-overlay {{
    align-items: flex-end;
    padding: 0;
  }}
  .modal-panel {{
    max-width: 100%;
    max-height: 92vh;
    border-radius: 20px 20px 0 0;
    border-bottom: none;
    animation: sheetSlideUp 0.28s cubic-bezier(0.16, 1, 0.3, 1);
  }}
  @keyframes sheetSlideUp {{
    from {{ transform: translateY(100%); }}
    to {{ transform: translateY(0); }}
  }}
}}

@media (max-width: 480px) {{
  .wrap, .app-container {{
    padding: 0.5rem 0.65rem 2.5rem;
  }}
  .toolbar-inputs {{
    flex-direction: column;
  }}
  .search-box, .flt-select {{
    width: 100%;
  }}
}}
/* Fase C: refinamentos ui/v1 (Petróleo e Mostarda, 16px iOS, sticky 1ª col, reduced-motion) */
.topbar {{
  background: var(--bcms-topo);
  color: var(--bcms-topo-texto);
  border: 1px solid var(--bcms-linha);
  border-bottom: 3px solid var(--bcms-destaque);
  --bcms-foco: var(--bcms-destaque);
}}
.topbar h1 {{ color: var(--bcms-topo-texto); }}
.topbar .subtitle {{ color: var(--bcms-topo-texto-2); }}
.topbar .bcms-tema-botao {{ color: var(--bcms-topo-texto); border-color: rgb(255 255 255 / 0.35); }}
.btn-primary {{
  background: var(--bcms-destaque);
  color: var(--bcms-destaque-texto);
  border-color: transparent;
}}
input, select, .search-box, .flt-select {{
  font-size: 1rem;
  min-height: 44px;
}}
.table-scroll, .pregoes-table-wrap {{
  overflow-x: auto;
}}
.pregoes-table {{
  width: 100%;
  min-width: 0;
  border-collapse: separate;
  border-spacing: 0;
  font-size: clamp(0.6875rem, 0.52rem + 0.26vw, 0.8125rem);
}}
.pregoes-table th {{
  padding: clamp(5px, 0.45vw, 9px) clamp(4px, 0.45vw, 9px);
  font-size: clamp(0.625rem, 0.48rem + 0.18vw, 0.72rem);
  line-height: 1.2;
  white-space: normal;
}}
.pregoes-table td {{
  padding: clamp(5px, 0.45vw, 9px) clamp(4px, 0.45vw, 9px);
  overflow-wrap: anywhere;
}}
.pregoes-table th.num,
.pregoes-table td.num {{
  white-space: nowrap;
}}
.pregoes-table th:first-child,
.pregoes-table td:first-child {{
  position: sticky;
  inset-inline-start: 0;
  background: var(--bcms-superficie);
  box-shadow: 1px 0 0 var(--bcms-linha);
  white-space: nowrap;
  z-index: 1;
}}
.pregoes-table th:first-child {{
  background: var(--bcms-superficie-2);
  z-index: 3;
}}
@media (prefers-reduced-motion: reduce) {{
  *, *::before, *::after {{
    animation-duration: 0.01ms;
    animation-iteration-count: 1;
    transition-duration: 0.01ms;
    scroll-behavior: auto;
  }}
}}

  </style>
  <script src="{ui_base}v1/bcms-tema.js" defer></script>
</head>
<body>
  <div class="app-container wrap">
    <!-- Topbar Executiva -->
    <header class="topbar">
      <div class="brand">
        <img class="brasao" src="{assets_base}logos/BCMS.png" alt="Brasão Militar" loading="eager" width="52" height="52">
        <div>
          <h1>
            Pregões & Licitações
            <span class="badge-gov">LEI 14.133</span>
          </h1>
          <p class="subtitle">{header_sub}</p>
        </div>
      </div>
      <div class="topbar-actions">
        {portal_back_html}
        <a href="index.html" class="btn btn-secondary">{cap_link_label}</a>
        <div class="status-live-pill">
          <span class="status-live-dot"></span>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><polyline points="9 12 11 14 15 10"/></svg>
          <span>PNCP SINCRONIZADO • POSIÇÃO {posicao_str}</span>
        </div>
        <button class="btn btn-secondary" onclick="exportarCSV()" title="Exportar Pregões em CSV">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M8 13h8"/><path d="M8 17h8"/><path d="M10 9h1"/></svg>
          <span>Exportar CSV</span>
        </button>
        <button class="btn btn-primary" onclick="window.print()" title="Imprimir Relatório Executivo em A4">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>
          <span>Imprimir A4</span>
        </button>
        <button class="bcms-tema-botao" type="button" id="btTheme" data-bcms-tema>
          <span class="so-claro">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>
            <span class="bcms-vh">Usar tema escuro</span>
          </span>
          <span class="so-escuro">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20.5 14.5A8.5 8.5 0 0 1 9.5 3.5a8.5 8.5 0 1 0 11 11z"/></svg>
            <span class="bcms-vh">Usar tema claro</span>
          </span>
        </button>
      </div>
    </header>

    <main id="conteudo">
    <!-- Nível 1: Pirâmide de Minto - 4 KPIs Executivos -->
    <section class="kpis-grid" aria-label="Indicadores Executivos">
      <div class="kpi-card">
        <span class="kpi-label">Pregões Monitorados</span>
        <span class="kpi-value" id="kpiTotal">{kpis['total_pregoes']}</span>
        <span class="kpi-subtext">Processos ativos no PNCP</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">Montante Estimado em Disputa</span>
        <span class="kpi-value" id="kpiEstimado">{fmt_brl(kpis['montante_estimado'])}</span>
        <span class="kpi-subtext">Valor de referência de editais</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">Média de Deságio Alcançada</span>
        <span class="kpi-value" style="color:var(--figma-emerald,#10B981);" id="kpiDesagio">{kpis['media_desagio']:.2f}%</span>
        <span class="kpi-subtext">Economia gerada em disputas</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">Sessões Recentes / Agendadas</span>
        <span class="kpi-value" style="color:var(--figma-amber,#F59E0B);" id="kpiHoje">{kpis['abertura_hoje']}</span>
        <span class="kpi-subtext">Pregões com abertura recente</span>
      </div>
    </section>

    <!-- Nível 2: Barra de Ferramentas e Filtros -->
    <section class="toolbar" aria-label="Ferramentas de Pesquisa">
      <div class="toolbar-inputs">
        <div class="search-box">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
          <input type="text" id="filtroTexto" class="flt-input" placeholder="Buscar por pregão, objeto ou processo..." oninput="filtrarTabela()">
        </div>
        <select id="filtroFase" class="flt-select" aria-label="Filtrar por fase da Lei 14.133" onchange="filtrarTabela()">
          <option value="">Todas as Fases (Lei 14.133)</option>
          <option value="Em Acolhimento de Propostas">Em Acolhimento de Propostas</option>
          <option value="Aberto / Em Disputa">Aberto / Em Disputa</option>
          <option value="Julgamento / Habilitação">Julgamento / Habilitação</option>
          <option value="Homologado">Homologado</option>
          <option value="Deserto">Deserto</option>
          <option value="Fracassado">Fracassado</option>
          <option value="Revogado / Anulado">Revogado / Anulado</option>
        </select>
{filtro_uasg_html}
      </div>
      <div class="toolbar-actions">
        <button class="btn btn-ghost" onclick="limparFiltros()">Limpar Filtros</button>
        <span id="contadorResultados" style="font-size:0.8rem; color:var(--figma-text-secondary); font-family:var(--font-mono);">Exibindo {len(pregoes_data)} pregões</span>
      </div>
    </section>

    <!-- Nível 3: Visão Desktop (Tabela Densa IBCS / Tufte) -->
    <div class="table-container">
      <div class="table-responsive">
        <table class="pregoes-table" id="tabelaPregoes">
          <thead>
            <tr>
              <th scope="col">Pregão</th>
              <th scope="col">Órgão / UASG</th>
              <th scope="col">Objeto Resumido</th>
              <th scope="col">Fase (Lei 14.133)</th>
              <th scope="col">Abertura</th>
              <th scope="col" class="num">Valor Estimado</th>
              <th scope="col" class="num">Homologado</th>
              <th scope="col" class="num">Deságio</th>
              <th scope="col" style="text-align:center;">PNCP</th>
              <th scope="col"><span class="bcms-vh">Detalhes</span></th>
            </tr>
          </thead>
          <tbody id="tabelaCorpo">
            <!-- Renderizado via JS -->
          </tbody>
        </table>
      </div>
    </div>

    <!-- Nível 4: Visão Mobile (Cards Inteligentes) -->
    <div class="mobile-cards-grid" id="cardsCorpo">
      <!-- Renderizado via JS -->
    </div>
    <div style="display:flex;justify-content:center;margin:1rem 0">
      <button type="button" class="btn btn-secondary" id="btnMaisPregoes" style="display:none" onclick="carregarMaisPregoes()"></button>
    </div>
    </main>

    <!-- Rodapé Oficial -->
    <footer style="margin-top:2.5rem; padding-top:1.5rem; border-top:1px solid var(--figma-border); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:1rem; font-size:0.8rem; color:var(--figma-text-secondary);">
      <div>
        <strong>{footer_org}</strong> · SALC · PNCP & Lei 14.133/2021<br>
        Desenvolvido por 3º Sgt De Campos, Aux SALC
      </div>
    </footer>
  </div>

  <!-- Modal Drill-Down de Lotes e Itens -->
  <div class="modal-overlay" id="modalOverlay" role="dialog" aria-modal="true" aria-labelledby="modalTitulo" onclick="fecharModalOverlay(event)">
    <div class="modal-panel" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h2 id="modalTitulo" style="margin:0; font-size:1.25rem; font-weight:800; font-family:var(--font-mono);">Detalhes do Pregão</h2>
          <p id="modalSubtitulo" style="margin:0.25rem 0 0 0; font-size:0.8rem; color:var(--figma-text-secondary);"></p>
        </div>
        <button class="modal-x" onclick="fecharModal()" aria-label="Fechar modal">✕</button>
      </div>
      <div class="modal-body" id="modalConteudo">
        <!-- Preenchido dinamicamente -->
      </div>
      <div class="modal-footer">
        <button class="btn btn-secondary" onclick="fecharModal()">‹ Voltar</button>
        <a id="modalLinkPncp" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-primary">
          <span>Abrir no PNCP</span>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/><polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/></svg>
        </a>
      </div>
    </div>
  </div>

  <script>
    var PREGOES_DATA = {pregoes_json_str};
    var KPIS_DATA = {kpis_json_str};

    function brl(v) {{
      if (v === null || v === undefined || isNaN(v)) return "R$ 0,00";
      if (Math.abs(v) < 0.005) return "R$ 0,00";
      return v.toLocaleString('pt-BR', {{ style: 'currency', currency: 'BRL' }});
    }}

    function escHtml(s) {{
      return String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }}

    function getFaseClass(fase) {{
      switch(fase) {{
        case 'Em Acolhimento de Propostas': return 'fase-propostas';
        case 'Aberto / Em Disputa': return 'fase-disputa';
        case 'Julgamento / Habilitação': return 'fase-julgamento';
        case 'Homologado': return 'fase-homologado';
        case 'Deserto': return 'fase-deserto';
        case 'Fracassado': return 'fase-fracassado';
        case 'Revogado / Anulado': return 'fase-revogado';
        default: return 'fase-propostas';
      }}
    }}

    // Tema gerenciado nativamente por ui/v1/bcms-tema.js (Fase C)
    document.addEventListener('click', function(e) {{
      var a = e.target instanceof Element ? e.target.closest('a[data-leva-tema]') : null;
      if (a && window.BCMS_TEMA && window.BCMS_TEMA.comTema) a.href = window.BCMS_TEMA.comTema(a.getAttribute('href'));
    }});

    var LOTE_PREGOES = 60;
    var LISTA_ATUAL = PREGOES_DATA;
    var MOSTRANDO_PREGOES = LOTE_PREGOES;

    function renderTabela(lista, reset) {{
      LISTA_ATUAL = lista;
      if (reset !== false) MOSTRANDO_PREGOES = LOTE_PREGOES;
      var tbody = document.getElementById('tabelaCorpo');
      var cbody = document.getElementById('cardsCorpo');
      tbody.innerHTML = '';
      cbody.innerHTML = '';

      document.getElementById('contadorResultados').textContent = 'Exibindo ' + lista.length + ' de ' + PREGOES_DATA.length + ' pregões';

      var fatia = lista.slice(0, MOSTRANDO_PREGOES);
      var fragT = document.createDocumentFragment();
      var fragC = document.createDocumentFragment();

      fatia.forEach(function(p) {{
        // 1. Linha da Tabela Desktop
        var tr = document.createElement('tr');
        tr.className = 'cel-row';
        tr.setAttribute('role', 'button');
        tr.setAttribute('tabindex', '0');
        tr.onclick = function() {{ abrirModalPregao(p.id); }};
        tr.onkeydown = function(e) {{
          if (e.key === 'Enter' || e.key === ' ') {{
            e.preventDefault();
            abrirModalPregao(p.id);
          }}
        }};

        var desagioHtml = p.desagio_pct !== null
          ? '<span class="desagio-pill">' + p.desagio_pct.toFixed(2) + '%</span>'
          : '<span style="color:var(--figma-text-tertiary); font-size:0.75rem;">—</span>';

        var urgBadge = p.abertura_urgente
          ? '<span class="badge-urgente">⚡ Sessão Recente</span>'
          : '';

        tr.innerHTML = 
          '<td><strong>' + escHtml(p.numero) + '</strong></td>' +
          '<td><span style="font-weight:600;">' + escHtml(p.om_sigla) + '</span><br><span style="font-size:0.7rem; color:var(--figma-text-secondary);">' + escHtml(p.uasg) + '</span></td>' +
          '<td><div class="objeto-clamp" title="' + escHtml(p.objeto) + '">' + escHtml(p.objeto) + '</div></td>' +
          '<td><span class="badge-fase ' + getFaseClass(p.fase) + '">' + escHtml(p.fase) + '</span></td>' +
          '<td><span style="font-size:0.75rem;">' + escHtml(p.data_abertura) + '</span><br>' + urgBadge + '</td>' +
          '<td class="num">' + brl(p.valor_estimado) + '</td>' +
          '<td class="num">' + brl(p.valor_homologado) + '</td>' +
          '<td class="num">' + desagioHtml + '</td>' +
          '<td style="text-align:center;">' +
            '<a href="' + escHtml(p.link_pncp) + '" target="_blank" rel="noopener noreferrer" class="btn btn-ghost" style="padding:8px 12px; min-height:36px; min-width:44px; font-size:0.8125rem;" onclick="event.stopPropagation()">' +
              'PNCP ↗' +
            '</a>' +
          '</td>' +
          '<td style="text-align:right; color:var(--figma-text-secondary);">›</td>';

        fragT.appendChild(tr);

        // 2. Card Inteligente Mobile
        var card = document.createElement('div');
        card.className = 'pregao-card';
        card.setAttribute('role', 'button');
        card.setAttribute('tabindex', '0');
        card.onclick = function() {{ abrirModalPregao(p.id); }};
        card.onkeydown = function(e) {{
          if (e.key === 'Enter' || e.key === ' ') {{
            e.preventDefault();
            abrirModalPregao(p.id);
          }}
        }};

        card.innerHTML = 
          '<div class="card-top">' +
            '<span class="card-title">' + escHtml(p.numero) + '</span>' +
            '<span class="badge-fase ' + getFaseClass(p.fase) + '">' + escHtml(p.fase) + '</span>' +
          '</div>' +
          '<div class="card-body">' +
            '<div><strong>' + escHtml(p.om_sigla) + '</strong> (' + escHtml(p.uasg) + ')</div>' +
            '<div class="objeto-clamp" style="margin-top:4px;">' + escHtml(p.objeto) + '</div>' +
          '</div>' +
          '<div class="card-values">' +
            '<div><span style="font-size:0.7rem; color:var(--figma-text-secondary);">ESTIMADO</span><br><strong>' + brl(p.valor_estimado) + '</strong></div>' +
            '<div style="text-align:right;"><span style="font-size:0.7rem; color:var(--figma-text-secondary);">DESÁGIO</span><br>' + desagioHtml + '</div>' +
          '</div>' +
          '<div class="card-bottom">' +
            '<span>📅 ' + escHtml(p.data_abertura) + '</span>' +
            '<span style="font-weight:700; color:var(--figma-blue);">Detalhes ›</span>' +
          '</div>';

        fragC.appendChild(card);
      }});

      tbody.appendChild(fragT);
      cbody.appendChild(fragC);

      var btnMais = document.getElementById('btnMaisPregoes');
      if (btnMais) {{
        var resta = lista.length - MOSTRANDO_PREGOES;
        btnMais.style.display = resta > 0 ? '' : 'none';
        if (resta > 0) btnMais.textContent = 'Mostrar mais ' + Math.min(resta, LOTE_PREGOES) + ' (de ' + resta.toLocaleString('pt-BR') + ' restantes)';
      }}
    }}

    function carregarMaisPregoes() {{
      MOSTRANDO_PREGOES += LOTE_PREGOES;
      renderTabela(LISTA_ATUAL, false);
    }}

    function filtrarTabela() {{
      var txt = document.getElementById('filtroTexto').value.toLowerCase().trim();
      var fase = document.getElementById('filtroFase').value;
      var elUasg = document.getElementById('filtroUasg');
      var uasg = elUasg ? elUasg.value : '';

      var filtrados = PREGOES_DATA.filter(function(p) {{
        if (fase && p.fase !== fase) return false;
        if (uasg && p.uasg !== uasg) return false;
        if (txt) {{
          var busca = (p.numero + ' ' + p.objeto + ' ' + p.om_sigla + ' ' + p.uasg + ' ' + p.processo).toLowerCase();
          if (busca.indexOf(txt) === -1) return false;
        }}
        return true;
      }});

      renderTabela(filtrados, true);
    }}

    function limparFiltros() {{
      document.getElementById('filtroTexto').value = '';
      document.getElementById('filtroFase').value = '';
      var elUasg = document.getElementById('filtroUasg');
      if (elUasg) elUasg.value = '';
      renderTabela(PREGOES_DATA, true);
    }}

    function abrirModalPregao(id) {{
      var p = PREGOES_DATA.find(function(item) {{ return item.id === id; }});
      if (!p) return;

      document.getElementById('modalTitulo').textContent = 'Pregão Eletrônico ' + p.numero;
      document.getElementById('modalSubtitulo').textContent = p.om_nome + ' (UASG ' + p.uasg + ') · Processo ' + p.processo;
      document.getElementById('modalLinkPncp').href = p.link_pncp;

      var desagioTxt = p.desagio_pct !== null ? p.desagio_pct.toFixed(2) + '% (Economia de ' + brl(p.desagio_val) + ')' : 'Em fase de lances';

      var html = 
        '<div style="background:var(--figma-bg-surface); border-radius:var(--radius-md); padding:1rem; margin-bottom:1.25rem; display:grid; grid-template-columns:repeat(auto-fit, minmax(180px, 1fr)); gap:0.75rem;">' +
          '<div><span style="font-size:0.75rem; color:var(--figma-text-secondary);">VALOR ESTIMADO</span><br><strong style="font-family:var(--font-mono);">' + brl(p.valor_estimado) + '</strong></div>' +
          '<div><span style="font-size:0.75rem; color:var(--figma-text-secondary);">HOMOLOGADO</span><br><strong style="font-family:var(--font-mono);">' + brl(p.valor_homologado) + '</strong></div>' +
          '<div><span style="font-size:0.75rem; color:var(--figma-text-secondary);">DESÁGIO / ECONOMIA</span><br><strong style="color:var(--figma-emerald); font-family:var(--font-mono);">' + escHtml(desagioTxt) + '</strong></div>' +
          '<div><span style="font-size:0.75rem; color:var(--figma-text-secondary);">FASE LEI 14.133</span><br><span class="badge-fase ' + getFaseClass(p.fase) + '">' + escHtml(p.fase) + '</span></div>' +
        '</div>' +
        '<div style="margin-bottom:1rem;">' +
          '<h4 style="margin:0 0 0.5rem 0; font-size:0.85rem; text-transform:uppercase; color:var(--figma-text-secondary);">Objeto do Edital</h4>' +
          '<p style="margin:0; font-size:0.85rem; line-height:1.4;">' + escHtml(p.objeto) + '</p>' +
        '</div>' +
        '<div>' +
          '<h4 style="margin:0 0 0.5rem 0; font-size:0.85rem; text-transform:uppercase; color:var(--figma-text-secondary);">Itens e Lotes (' + p.itens.length + ')</h4>';

      if (p.itens.length > 0) {{
        html += 
          '<div style="overflow-x:auto; border:1px solid var(--figma-border); border-radius:var(--radius-md);">' +
            '<table style="width:100%; border-collapse:collapse; font-size:0.75rem;">' +
              '<thead>' +
                '<tr style="background:var(--figma-bg-surface); border-bottom:1px solid var(--figma-border); text-align:left;">' +
                  '<th style="padding:6px 10px;">Item</th>' +
                  '<th style="padding:6px 10px;">Descrição</th>' +
                  '<th style="padding:6px 10px; text-align:right;">Qtd</th>' +
                  '<th style="padding:6px 10px; text-align:right;">Vlr. Unit.</th>' +
                  '<th style="padding:6px 10px; text-align:right;">Total</th>' +
                  '<th style="padding:6px 10px;">Fornecedor</th>' +
                '</tr>' +
              '</thead>' +
              '<tbody>';

        p.itens.forEach(function(it) {{
          html += 
            '<tr style="border-bottom:1px solid var(--figma-border);">' +
              '<td style="padding:6px 10px; font-weight:700;">' + escHtml(it.item) + '</td>' +
              '<td style="padding:6px 10px; max-width:250px;">' + escHtml(it.descricao) + '</td>' +
              '<td style="padding:6px 10px; text-align:right; font-family:var(--font-mono);">' + it.quantidade.toLocaleString('pt-BR') + '</td>' +
              '<td style="padding:6px 10px; text-align:right; font-family:var(--font-mono);">' + brl(it.valor_unitario) + '</td>' +
              '<td style="padding:6px 10px; text-align:right; font-family:var(--font-mono); font-weight:700;">' + brl(it.valor_total) + '</td>' +
              '<td style="padding:6px 10px;"><span style="font-weight:600;">' + escHtml(it.fornecedor) + '</span><br><span style="color:var(--figma-text-secondary);">' + escHtml(it.cnpj) + '</span></td>' +
            '</tr>';
        }});

        html += '</tbody></table></div>';
      }} else {{
        html += '<p style="color:var(--figma-text-secondary); font-size:0.8rem; font-style:italic;">Itens do edital em fase de processamento no PNCP.</p>';
      }}

      html += '</div>';

      document.getElementById('modalConteudo').innerHTML = html;
      document.getElementById('modalOverlay').classList.add('open');
      document.body.classList.add('modal-open');
    }}

    function fecharModal() {{
      document.getElementById('modalOverlay').classList.remove('open');
      document.body.classList.remove('modal-open');
    }}

    function fecharModalOverlay(e) {{
      if (e.target === document.getElementById('modalOverlay')) {{
        fecharModal();
      }}
    }}

    document.addEventListener('keydown', function(e) {{
      if (e.key === 'Escape') fecharModal();
    }});

    function exportarCSV() {{
      var headers = ["Numero", "UASG", "Orgao", "Fase", "Abertura", "Valor_Estimado", "Valor_Homologado", "Desagio_Pct", "Link_PNCP"];
      var rows = PREGOES_DATA.map(function(p) {{
        return [
          '"' + p.numero + '"',
          '"' + p.uasg + '"',
          '"' + p.om_sigla + '"',
          '"' + p.fase + '"',
          '"' + p.data_abertura + '"',
          (p.valor_estimado || 0).toFixed(2),
          (p.valor_homologado || 0).toFixed(2),
          (p.desagio_pct !== null ? p.desagio_pct.toFixed(2) : "0.00"),
          '"' + p.link_pncp + '"'
        ].join(';');
      }});

      var csvContent = "\\uFEFF" + headers.join(';') + "\\n" + rows.join('\\n');
      var blob = new Blob([csvContent], {{ type: 'text/csv;charset=utf-8;' }});
      var link = document.createElement("a");
      var url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", "{csv_filename}");
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    }}

    // Inicialização
    renderTabela(PREGOES_DATA, true);
  </script>
</body>
</html>
"""
    destino.write_text(html_content, encoding="utf-8")
    print(f"✓ Gerado {destino} ({destino.stat().st_size:,} bytes)")

def atualizar_index_html(pregoes_data, kpis, tokens_css):
    print("3. Verificando site/index.html...")
    if not INDEX_PATH.exists():
        print(f"Aviso: {INDEX_PATH} não encontrado!")
        return

    orig_html = INDEX_PATH.read_text(encoding="utf-8")
    if "SICOF 3.0" in orig_html or "sicof-tabs-nav" in orig_html:
        print("  ✓ site/index.html está governado e estruturado na arquitetura SICOF 3.0.")
        return

    # 1. Injetar link design-tokens.css se não existir
    if 'href="design-tokens.css"' not in orig_html:
        orig_html = orig_html.replace('</head>', '  <link rel="stylesheet" href="design-tokens.css">\n</head>')

    # 2. Remover botão da 4ª aba (aba de pregões no index.html) caso exista
    tab_btn_pattern = r'\s*<button class=["\']tab["\'] id=["\']tabPregoes["\'][^>]*>.*?</button>'
    orig_html = re.sub(tab_btn_pattern, '', orig_html)

    # 3. Remover painel da 4ª aba (#tab-pregoes) caso exista
    if 'id="tab-pregoes"' in orig_html:
        aba4_marker = '<!-- ABA 4: PREGÕES & LICITAÇÕES LEI 14.133 / PNCP -->'
        pos_aba4 = orig_html.find(aba4_marker)
        if pos_aba4 == -1:
            pos_aba4 = orig_html.find('<div id="tab-pregoes"')
        pos_plan = orig_html.find('<div id="tab-planejamento"')
        if pos_aba4 != -1 and pos_plan != -1 and pos_aba4 < pos_plan:
            orig_html = orig_html[:pos_aba4] + orig_html[pos_plan:]

    # 4. Remover JS GOVTECH_PREGOES caso exista
    govtech_js_marker = '// MÓDULO GOVTECH PREGÕES LEI 14.133 / PNCP'
    pos_gov = orig_html.find(govtech_js_marker)
    if pos_gov != -1:
        end_marker = 'ajustarResponsividadePregoes();\n    })();'
        pos_gov_end = orig_html.find(end_marker, pos_gov)
        if pos_gov_end != -1:
            pos_gov_end += len(end_marker)
            # Find any preceding // === line
            prev_line = orig_html.rfind('// ===', 0, pos_gov)
            cut_start = prev_line if prev_line != -1 and (pos_gov - prev_line < 100) else pos_gov
            orig_html = orig_html[:cut_start] + orig_html[pos_gov_end:]

    # 5. Mover section.filtros para logo acima dos itens (antes de <section class="card">\n    <h2>Itens)
    filtros_pattern = r'(\s*<section class=["\']filtros["\'] aria-label=["\']Filtros["\']>.*?</section>)'
    match_filtros = re.search(filtros_pattern, orig_html, re.DOTALL)
    if match_filtros:
        filtros_block = match_filtros.group(1)
        # Check if filtros is currently before .kpis (needs moving)
        pos_kpis = orig_html.find('class="kpis"')
        if match_filtros.start() < pos_kpis:
            # Remove from original position
            orig_html = orig_html[:match_filtros.start()] + orig_html[match_filtros.end():]
            # Locate target: immediately before <section class="card">\n    <h2>Itens
            target_match = re.search(r'<section class=["\']card["\']>\s*<h2>Itens', orig_html)
            if target_match:
                target_pos = target_match.start()
                orig_html = orig_html[:target_pos] + filtros_block + "\n\n  " + orig_html[target_pos:]
                print("  ✓ Filtros reposicionados logo acima dos itens.")

    # 6. Adicionar melhorias de CSS para 7 estados de botões e geometry
    button_fixes_css = """
/* ==========================================================================
   ENGENHARIA GOVTECH: CORREÇÃO DE BOTÕES, CONTROLES & 7 ESTADOS DE UI
   ========================================================================== */
button, .btn, .omds, .tab, .chip-pos, .modal-x, .flt-select, .flt-input {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 0.5rem;
  white-space: nowrap;
  line-height: 1;
  transition: transform var(--tr-fast, 150ms), background-color var(--tr-fast), border-color var(--tr-fast), box-shadow var(--tr-fast), color var(--tr-fast);
}

button:active, .btn:active {
  transform: translateY(1px);
}

button:focus-visible, .btn:focus-visible, .tab:focus-visible, .omds:focus-visible {
  outline: 2px solid var(--primary, #1C4A73);
  outline-offset: 2px;
  box-shadow: 0 0 0 4px rgba(28, 74, 115, 0.2);
}

button:disabled, .btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

button[aria-busy="true"], .btn[aria-busy="true"] {
  cursor: wait;
  opacity: 0.75;
}

@media (max-width: 768px) {
  button, .btn, .tab, .omds {
    min-height: 48px;
    padding: 0.65rem 1rem;
  }
}
"""

    if 'ENGENHARIA GOVTECH: CORREÇÃO DE BOTÕES' not in orig_html:
        orig_html = orig_html.replace('</style>', f'{button_fixes_css}\n</style>', 1)

    INDEX_PATH.write_text(orig_html, encoding="utf-8")
    print(f"✓ Atualizado {INDEX_PATH} ({INDEX_PATH.stat().st_size:,} bytes).")

def main():
    print("==================================================================")
    print("  BUILDER: DASHBOARD DE PREGÕES & LICITAÇÕES LEI 14.133 / PNCP")
    print("==================================================================")
    
    tokens_css = TOKENS_PATH.read_text(encoding="utf-8") if TOKENS_PATH.exists() else ""
    pregoes_data, kpis = carregar_dados_consolidados()

    # 1. Saída Ba Ap Log / 1ª RM (site/pregoes.html)
    gerar_pregoes_html(pregoes_data, kpis, tokens_css, PREGOES_HTML_PATH, modo="baaplog")

    # 2. Saída BCMS exclusiva (site/bcms/pregoes.html — estritamente UASG 160329)
    pregoes_bcms = [p for p in pregoes_data if str(p.get("uasg", "")).strip() == UASG_BCMS]
    kpis_bcms = calcular_kpis(pregoes_bcms)
    gerar_pregoes_html(pregoes_bcms, kpis_bcms, tokens_css, PREGOES_BCMS_HTML_PATH, modo="bcms")

    atualizar_index_html(pregoes_data, kpis, tokens_css)

    print("\n✓ Todos os módulos foram compilados e integrados com sucesso!")

if __name__ == "__main__":
    main()
