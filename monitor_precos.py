#!/usr/bin/env python3
"""
Monitor de Precos Black Friday — Notebooks 8 GB VRAM no Brasil
Fontes oficiais/publicas (HTTP limpo, sem bypass):
  1. Que Notebook Comprar (API REST WP /wp-json/wp/v2/notebooks)
  2. Avell (/notebooks/gamer e /notebooks/ion)
  3. BenchPromos (/notebooks paginas 1..5)
  4. NAVE (/ - opcional com fallback)

Saidas geradas a cada execucao (30 em 30 min):
  - dados/historico_precos.json      (serie temporal + menor preco da madrugada)
  - dados/historico_precos.csv       (log tabular de todas as coletas)
  - RELATORIO_BLACK_FRIDAY.html      (painel visual pronto para abrir as 6h)
  - RELATORIO_BLACK_FRIDAY.md        (resumo enxuto em Markdown)
  - notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx (atualiza aba ao vivo + precos BF)
  - logs/monitor.log
"""

from __future__ import annotations

import csv
import hashlib
import html
import json
import logging
import math
import os
import re
import shutil
import subprocess
import sys
import time
from dataclasses import dataclass, asdict, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote, urljoin

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import requests
from bs4 import BeautifulSoup

# =============================================================================
# CONFIGURACOES
# =============================================================================
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "dados"
LOG_DIR = BASE_DIR / "logs"
DATA_DIR.mkdir(exist_ok=True)
LOG_DIR.mkdir(exist_ok=True)

HISTORY_JSON = DATA_DIR / "historico_precos.json"
HISTORY_CSV = DATA_DIR / "historico_precos.csv"
REPORT_MD = BASE_DIR / "RELATORIO_BLACK_FRIDAY.md"
REPORT_HTML = BASE_DIR / "RELATORIO_BLACK_FRIDAY.html"
XLSX_PATH = BASE_DIR / "notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx"
XLSX_FALLBACK = BASE_DIR / "notebooks_8gb_vram_rtx_radeon_brasil_2026_ATUALIZADO.xlsx"
LOG_FILE = LOG_DIR / "monitor.log"

UPGRADE_8GB_DDR5_COST = 350.0  # R$ estimado para +8 GB DDR5 em 2026
TARGET_GPUS = ["RTX 5060", "RTX 5050", "RTX 4060", "RTX 4070", "RTX 5070"]

# Faixas alvo de preco efetivo (16GB+) para classificar boas promocoes
DEAL_THRESHOLDS = {
    # gpu: (alvo_bom_fullpower, alvo_imperdivel_fullpower, alvo_bom_baixo_tgp, alvo_imperdivel_baixo_tgp)
    "RTX 5060": (7800, 7200, 7000, 6500),
    "RTX 5050": (6500, 6000, 5600, 5200),
    "RTX 4060": (6400, 5800, 5500, 5000),
    "RTX 4070": (8600, 7900, 7800, 7200),
    "RTX 5070": (9800, 9000, 9000, 8400),
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("monitor_precos")


@dataclass
class Offer:
    uid: str
    source: str
    brand: str
    title: str
    sku: str
    gpu: str
    vram_gb: int
    vram_type: str
    cpu: str
    ram_gb: Optional[int]
    ram_soldered: bool
    ssd_gb: Optional[int]
    screen: str
    os_name: str
    tgp_w: Optional[int]
    tgp_note: str
    adapter_w: Optional[int]
    in_stock: bool
    price_pix: Optional[float]
    price_no_coupon: Optional[float]
    coupon_code: str
    coupon_info: str
    store_name: str
    url: str
    qnc_url: str = ""
    hist_min: Optional[float] = None
    hist_avg: Optional[float] = None
    qnc_diff_pct: Optional[float] = None
    all_stores_summary: str = ""
    is_promo_badge: bool = False
    is_refurbished: bool = False
    updated_at: str = ""
    ram_free_slots: Optional[int] = None
    ram_layout: str = ""
    ram_max_gb: Optional[int] = None
    # Calculados
    effective_16gb: Optional[float] = None
    overnight_min: Optional[float] = None
    overnight_delta: Optional[float] = None
    score: int = 0
    verdict: str = ""
    flags: List[str] = field(default_factory=list)


# =============================================================================
# UTILITARIOS DE PARSING E CLASSIFICACAO
# =============================================================================
def parse_brl(val: Any) -> Optional[float]:
    if val is None or val == "" or val is False:
        return None
    if isinstance(val, (int, float)):
        return float(val) if val > 0 else None
    s = str(val).strip()
    m = re.search(r"(\d{1,3}(?:\.\d{3})+(?:,\d{2})?|\d+(?:[.,]\d{1,2})?)", s)
    if not m:
        return None
    num = m.group(1)
    if "," in num and "." in num:
        num = num.replace(".", "").replace(",", ".")
    elif "," in num:
        num = num.replace(",", ".")
    elif "." in num:
        parts = num.split(".")
        if len(parts[-1]) == 3:
            num = num.replace(".", "")
    try:
        v = float(num)
        return v if v >= 1500 else None  # evita capturar valor de parcela
    except ValueError:
        return None


def fmt_brl(v: Optional[float]) -> str:
    if v is None:
        return "—"
    s = f"{v:,.0f}".replace(",", ".")
    return f"R$ {s}"


def normalize_gpu(text: str) -> Optional[str]:
    if not text:
        return None
    t = text.upper()
    for g in ["RTX 5070 TI", "RTX 5070", "RTX 5060", "RTX 5050", "RTX 4070", "RTX 4060", "RX 7600M XT", "RX 7700S", "RX 7600S"]:
        pat = g.replace(" ", r"\s*")
        if re.search(rf"\b{pat}\b", t):
            if g == "RTX 5070 TI":
                return None  # 12 GB VRAM, fora do escopo 8 GB
            return g
    return None


def estimate_tgp(title: str, gpu: str, adapter_w: Optional[int]) -> Tuple[Optional[int], str]:
    t = title.lower()
    if "cyborg" in t:
        return 55, "Capado 55 W (chassi fino / 1 fan)"
    if "loq-e" in t or "essential" in t or "15irx11" in t or "15iax9e" in t:
        return 65, "Capado 65 W (linha LOQ Essential)"
    if "storm 560" in t or "storm 550" in t or "storm 570" in t or "ion a70" in t or "ion a65" in t or "ion a52" in t:
        return 115, "Full Power 115 W (oficial Avell)"
    if "tuf" in t and ("f16" in t or "fx608" in t or "a16" in t):
        return 115, "Full Power 115 W (100+15 W)"
    if "tuf" in t and ("f15" in t or "a15" in t or "fx507" in t):
        return 140 if gpu == "RTX 4060" else 115, "Full Power TUF"
    if "rog strix" in t or "g615" in t or "g614" in t:
        return 115 if "50" in gpu else 140, "Full Power ROG Boost"
    if "legion" in t:
        return 115 if "50" in gpu else 140, "Full Power Legion"
    if "predator" in t or "helios" in t:
        return 115 if "50" in gpu else 140, "Full Power Predator"
    if "loq" in t and "15irx10" in t:
        return 100, "100 W oficial (PSREF)"
    if "loq" in t and ("15irx9" in t or "15arp9" in t or "15ahp9" in t):
        return 115, "115 W (LOQ tradicional)"
    if "loq" in t:
        return 100, "Est. 100 W (confirmar se não é LOQ-e 65 W)"
    if "v16" in t and "asus" in t or "v3607" in t:
        return 75, "Limitado até 75 W (50–65 W sustentado)"
    if "nitro v16" in t or "anv16" in t:
        return 75, "75 W (até 85 W Boost; fonte 135 W)"
    if "nitro v15" in t or "anv15" in t:
        return 75, "Capado 75 W (fonte 135 W)"
    if "nitro 16" in t or "an16" in t:
        return 115 if "50" in gpu else 140, "Full Power Nitro 16"
    if "aero x16" in t or ("gigabyte" in t and "a16" in t):
        return 85, "85 W (chassi fino Gigabyte)"
    if "alienware 16x" in t:
        return 115, "Full Power 115 W+ (16X)"
    if "alienware 16 aurora" in t or "ac16250" in t:
        return 80, "Limitado 80 W (16 Aurora)"
    if "dell g16" in t or "g16 7630" in t:
        return 140, "Full Power 140 W"
    if "book6 ultra" in t or "np960ujh" in t:
        return 90, "Até 90 W (ultrafino; ruim p/ Linux)"
    if "katana" in t:
        return 105, "105 W (MSI Katana)"
    if "estelar" in t or "gm6ix0x" in t or "nave" in t:
        return 115, "115 W (NAVE)"
    if "victus 15" in t:
        return 75, "75 W (HP Victus 15)"
    if "victus 16" in t:
        return 120, "120 W (HP Victus 16)"
    if "omen 16" in t:
        return 140 if "40" in gpu else 115, "Alto TGP (HP Omen 16)"
    if "zephyrus" in t:
        return 95, "Chassi fino (~90–105 W)"
    if adapter_w:
        if adapter_w <= 135:
            return 75, f"Est. ~75 W (fonte {adapter_w} W)"
        if adapter_w <= 150:
            return 80, f"Est. ~75–85 W (fonte {adapter_w} W)"
        if adapter_w >= 200:
            return 115, f"Est. 100–115 W (fonte {adapter_w} W)"
    return None, "TGP não confirmado (verificar)"


def normalize_key(brand: str, title: str, sku: str) -> str:
    if sku and len(sku) >= 5:
        return re.sub(r"[^a-z0-9]", "", sku.lower())
    base = f"{brand} {title}".lower()
    base = re.sub(r"\b(notebook|gamer|intel|core|amd|ryzen|nvidia|geforce|windows|linux|home|gb|ram|ssd)\b", "", base)
    return re.sub(r"[^a-z0-9]", "", base)[:42]


# =============================================================================
# COLETOR 1: QUE NOTEBOOK COMPRAR (WP REST API)
# =============================================================================
def fetch_qnc(session: requests.Session) -> List[Offer]:
    offers: List[Offer] = []
    seen_ids = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for gpu_query in TARGET_GPUS:
        page = 1
        while page <= 3:
            url = (
                "https://quenotebookcomprar.com.br/wp-json/wp/v2/notebooks"
                f"?search={quote(gpu_query)}&per_page=100&page={page}"
            )
            try:
                r = session.get(url, timeout=20)
                if r.status_code == 400:  # past last page
                    break
                r.raise_for_status()
                items = r.json()
                if not isinstance(items, list) or not items:
                    break
            except Exception as e:
                log.warning("QNC erro em query '%s' pag %d: %s", gpu_query, page, e)
                break

            total_pages = int(r.headers.get("X-WP-TotalPages", "1") or 1)
            for it in items:
                nid = it.get("id")
                if nid in seen_ids:
                    continue
                acf = it.get("acf")
                if not isinstance(acf, dict):
                    continue

                raw_gpu = f"{acf.get('spec_gpu_model', '')}"
                gpu = normalize_gpu(raw_gpu)
                if not gpu or gpu not in TARGET_GPUS:
                    continue

                # Garante 8 GB VRAM
                try:
                    vram_gb = int(float(acf.get("spec_gpu_memory_capacity") or 8))
                except (ValueError, TypeError):
                    vram_gb = 8
                if vram_gb != 8:
                    continue

                seen_ids.add(nid)
                title = html.unescape(it.get("title", {}).get("rendered", "")).strip()
                brand = str(acf.get("spec_laptop_manufacturer") or "").strip()
                sku = str(acf.get("spec_laptop_model") or "").strip()
                vram_type = str(acf.get("spec_gpu_memory_type") or ("GDDR7" if "50" in gpu else "GDDR6")).strip()

                cpu = f"{acf.get('spec_cpu_family', '')} {acf.get('spec_cpu_model', '')}".strip()
                try:
                    ram_gb = int(float(acf.get("spec_ram_installed_capacity") or 0)) or None
                except (ValueError, TypeError):
                    ram_gb = None
                onboard = str(acf.get("spec_ram_onboard_installed_capacity") or "").strip()
                s1_raw = str(acf.get("spec_ram_slot_1_installed_capacity") or "").strip()
                s2_raw = str(acf.get("spec_ram_slot_2_installed_capacity") or "").strip()
                try:
                    ram_max_gb = int(float(acf.get("spec_ram_max_capacity") or 0)) or None
                except (ValueError, TypeError):
                    ram_max_gb = None

                def _slot_state(val: str) -> Tuple[str, int]:
                    lo = val.lower()
                    if not lo or lo in ("false", "none") or "não existe" in lo or "nao existe" in lo or "não possui" in lo:
                        return ("none", 0)
                    if "vazio" in lo or lo == "0":
                        return ("free", 0)
                    m_num = re.search(r"(\d+)", lo)
                    return ("used", int(m_num.group(1))) if m_num else ("none", 0)

                has_onb = bool(onboard) and ("não possui" not in onboard.lower()) and ("nao possui" not in onboard.lower()) and onboard.lower() not in ("0", "false", "none")
                m_onb = re.search(r"(\d+)", onboard) if has_onb else None
                onb_gb = int(m_onb.group(1)) if m_onb else 0

                st1, gb1 = _slot_state(s1_raw)
                st2, gb2 = _slot_state(s2_raw)
                ram_free_slots = (1 if st1 == "free" else 0) + (1 if st2 == "free" else 0)
                ram_soldered = has_onb and st1 == "none" and st2 == "none"

                parts_ram = []
                if has_onb and onb_gb:
                    parts_ram.append(f"{onb_gb} GB sold.")
                if st1 == "used" and st2 == "used" and gb1 == gb2:
                    parts_ram.append(f"2x {gb1} GB")
                else:
                    if st1 == "used":
                        parts_ram.append(f"1x {gb1} GB")
                    if st2 == "used":
                        parts_ram.append(f"1x {gb2} GB")
                if ram_free_slots > 0:
                    parts_ram.append(f"{ram_free_slots} slot livre" if ram_free_slots == 1 else f"{ram_free_slots} slots livres")
                elif st1 != "none" or st2 != "none" or has_onb:
                    parts_ram.append("0 livres")
                ram_layout = " + ".join(parts_ram) if parts_ram else ""
                try:
                    ssd_gb = int(float(acf.get("spec_storage_installed_capacity") or 0)) or None
                except (ValueError, TypeError):
                    ssd_gb = None

                disp_sz = str(acf.get("spec_display_size") or "").strip()
                disp_res = str(acf.get("spec_display_resolution") or "").split("(")[0].strip()
                disp_hz = str(acf.get("spec_display_refresh_rate") or "").strip()
                disp_srgb = str(acf.get("spec_display_srgb") or "").strip()
                screen_parts = []
                if disp_sz:
                    screen_parts.append(f'{disp_sz}"')
                if disp_res:
                    screen_parts.append(disp_res)
                if disp_hz:
                    screen_parts.append(f"{disp_hz} Hz")
                if disp_srgb and disp_srgb != "0":
                    screen_parts.append(f"{disp_srgb}% sRGB")
                screen = " ".join(screen_parts)

                os_name = str(acf.get("spec_laptop_operating_system") or "").strip()
                try:
                    adapter_w = int(float(acf.get("spec_ac_adapter_watts") or 0)) or None
                except (ValueError, TypeError):
                    adapter_w = None

                tgp_w, tgp_note = estimate_tgp(f"{brand} {title} {sku}", gpu, adapter_w)

                avail = str(acf.get("sale_product_availability") or "").strip().lower()
                in_stock = (
                    ("estoque" in avail or "dispon" in avail)
                    and "indispon" not in avail
                    and "esgotad" not in avail
                    and "sem estoque" not in avail
                )

                p_low = parse_brl(acf.get("sale_lowest-price"))
                p_nocoup = parse_brl(acf.get("sale_lowest-price_without-discounts"))
                if p_low is not None and p_low >= 90000:
                    p_low = None
                if p_nocoup is not None and p_nocoup >= 90000:
                    p_nocoup = None
                if p_low is None and p_nocoup is not None:
                    p_low = p_nocoup

                has_coupon = str(acf.get("sale_has-coupon") or "").strip().lower() == "sim"
                coupon_code = str(acf.get("sale_coupon-code") or "").strip() if has_coupon else ""
                coupon_val = str(acf.get("sale_coupon-value") or "").strip()
                coupon_type = str(acf.get("sale_coupon-type") or "").strip()
                coupon_info = ""
                if has_coupon and coupon_code:
                    if coupon_type.lower().startswith("porc") and coupon_val:
                        coupon_info = f"{coupon_code} (-{coupon_val}%)"
                    elif coupon_val:
                        coupon_info = f"{coupon_code} (-R$ {coupon_val})"
                    else:
                        coupon_info = coupon_code

                raw_store = acf.get("sale_store-name")
                store_name = str(raw_store or "").strip() if raw_store is not False else ""
                if store_name.lower() in ("false", "none"):
                    store_name = ""
                store_url = str(acf.get("sale_store_url") or it.get("link") or "").strip()
                qnc_url = str(it.get("link") or "").strip()
                if not store_name:
                    in_stock = False

                # Historico do QNC
                hist_min = None
                hist_avg = None
                raw_hist = acf.get("sale_price_history")
                if isinstance(raw_hist, str) and raw_hist.startswith("["):
                    try:
                        pts = [float(p["y"]) for p in json.loads(raw_hist) if p.get("y") is not None and float(p["y"]) >= 1500]
                        if pts:
                            hist_min = min(pts)
                            hist_avg = round(sum(pts) / len(pts), 2)
                    except Exception:
                        pass

                qnc_diff_pct = None
                try:
                    raw_diff = acf.get("price_diff_percent")
                    if raw_diff not in (None, ""):
                        qnc_diff_pct = round(float(raw_diff), 1)
                except (ValueError, TypeError):
                    pass

                # Outras lojas (sale_price_allstores)
                all_stores_txt = []
                raw_all = acf.get("sale_price_allstores")
                if isinstance(raw_all, str) and raw_all.startswith("{"):
                    try:
                        stores_obj = json.loads(raw_all).get("stores", [])
                        parsed_stores = []
                        for st in stores_obj:
                            sp = parse_brl(st.get("lowest_price"))
                            sn = st.get("store_name", "")
                            sc = st.get("coupon_code", "") if str(st.get("has_coupon", "")).lower() == "sim" else ""
                            if sp and sn:
                                parsed_stores.append((sp, sn, sc))
                        parsed_stores.sort(key=lambda x: x[0])
                        for sp, sn, sc in parsed_stores[:4]:
                            lbl = f"{sn}: {fmt_brl(sp)}" + (f" ({sc})" if sc else "")
                            all_stores_txt.append(lbl)
                    except Exception:
                        pass

                updated_qnc = str(acf.get("sale_api_updated_time") or now_str)
                is_refurb = any(w in title.lower() for w in ["recondicionado", "recertificado", "outlet", "usado"])

                offers.append(
                    Offer(
                        uid=f"qnc_{nid}",
                        source="QueNotebookComprar",
                        brand=brand or title.split()[0],
                        title=title,
                        sku=sku,
                        gpu=gpu,
                        vram_gb=vram_gb,
                        vram_type=vram_type,
                        cpu=cpu,
                        ram_gb=ram_gb,
                        ram_soldered=ram_soldered,
                        ssd_gb=ssd_gb,
                        screen=screen,
                        os_name=os_name,
                        tgp_w=tgp_w,
                        tgp_note=tgp_note,
                        adapter_w=adapter_w,
                        in_stock=in_stock and (p_low is not None),
                        price_pix=p_low,
                        price_no_coupon=p_nocoup,
                        coupon_code=coupon_code,
                        coupon_info=coupon_info,
                        store_name=store_name or "QNC",
                        url=store_url,
                        qnc_url=qnc_url,
                        hist_min=hist_min,
                        hist_avg=hist_avg,
                        qnc_diff_pct=qnc_diff_pct,
                        all_stores_summary=" | ".join(all_stores_txt),
                        is_promo_badge=(qnc_diff_pct is not None and qnc_diff_pct <= -5.0),
                        is_refurbished=is_refurb,
                        updated_at=updated_qnc,
                        ram_free_slots=ram_free_slots,
                        ram_layout=ram_layout,
                        ram_max_gb=ram_max_gb,
                    )
                )

            if page >= total_pages:
                break
            page += 1
            time.sleep(0.25)

    log.info("QNC: %d notebooks 8 GB VRAM coletados (%d em estoque).", len(offers), sum(o.in_stock for o in offers))
    return offers


# =============================================================================
# COLETOR 2: AVELL OFICIAL (/notebooks/gamer e /notebooks/ion)
# =============================================================================
def fetch_avell(session: requests.Session) -> List[Offer]:
    offers: List[Offer] = []
    seen = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for path in ["/notebooks/gamer", "/notebooks/ion"]:
        url = f"https://avell.com.br{path}"
        try:
            r = session.get(url, timeout=18)
            r.raise_for_status()
            soup = BeautifulSoup(r.text, "lxml")
        except Exception as e:
            log.warning("Avell erro em %s: %s", url, e)
            continue

        for a in soup.find_all("a", href=True):
            href = a["href"]
            if not re.search(r"/(storm|ion)-[a-z0-9-]+", href, re.I):
                continue
            full_url = urljoin("https://avell.com.br", href)
            if full_url in seen:
                continue
            txt = " ".join(a.get_text(" ", strip=True).split())
            gpu = normalize_gpu(txt)
            if not gpu or gpu not in TARGET_GPUS:
                continue
            prices = [parse_brl(p) for p in re.findall(r"R\$\s*[\d\.]+,\d{2}", txt)]
            prices = [p for p in prices if p is not None and p >= 3500]
            if not prices:
                continue
            seen.add(full_url)
            p_pix = min(prices)

            # Nome limpo
            m_name = re.search(r"(Avell\s+(?:STORM|ION)\s+[A-Z0-9]+)", txt, re.I)
            model_name = m_name.group(1) if m_name else href.strip("/").replace("-", " ").title()

            m_cpu = re.search(
                r"(Intel\s+(?:Core\s+)?(?:Ultra\s+\d|i[579])[\s-]*\d{3,5}[A-Z]*|Amd\s+Ryzen\s+\d\s+\d{3,4}[A-Z]*)",
                txt,
                re.I,
            )
            cpu = m_cpu.group(1) if m_cpu else ""
            m_scr = re.search(r"(\d{2}[.,]\d['\"]?\s*(?:FHD|QHD\+?)\s*\d{2,3}Hz(?:\s*-\s*100%\s*sRGB)?)", txt, re.I)
            screen = m_scr.group(1) if m_scr else ""

            m_coup = re.search(r"CUPOM:\s*([A-Z0-9_]+)", txt, re.I)
            coupon_code = m_coup.group(1) if m_coup else "avell_QNC"
            coupon_info = f"{coupon_code} (testar no carrinho)"
            is_bf = bool(re.search(r"oferta\s*(de\s*)?black", txt, re.I))

            title = f"{model_name} {cpu} {gpu}".strip()
            tgp_w, tgp_note = estimate_tgp(title, gpu, 230)
            vram_type = "GDDR7" if "50" in gpu else "GDDR6"

            offers.append(
                Offer(
                    uid=f"avell_{href.strip('/')}",
                    source="Avell Oficial",
                    brand="Avell",
                    title=title,
                    sku=href.strip("/"),
                    gpu=gpu,
                    vram_gb=8,
                    vram_type=vram_type,
                    cpu=cpu,
                    ram_gb=8,  # configuracao base de entrada na Avell (expansivel; conferir no carrinho)
                    ram_soldered=False,
                    ssd_gb=512,
                    screen=screen,
                    os_name="Sem SO / Linux",
                    tgp_w=tgp_w,
                    tgp_note=tgp_note,
                    adapter_w=None,
                    in_stock=True,
                    price_pix=p_pix,
                    price_no_coupon=p_pix,
                    coupon_code=coupon_code,
                    coupon_info=coupon_info,
                    store_name="Avell Oficial",
                    url=full_url,
                    is_promo_badge=is_bf,
                    updated_at=now_str,
                    ram_free_slots=1,
                    ram_layout="1x 8 GB base + 1 slot livre (customizável 1x 16 GB na Avell)",
                    ram_max_gb=96,
                )
            )

    log.info("Avell: %d notebooks 8 GB VRAM coletados.", len(offers))
    return offers


# =============================================================================
# COLETOR 3: BENCHPROMOS (/notebooks paginas 1..5)
# =============================================================================
def fetch_benchpromos(session: requests.Session, max_pages: int = 5) -> List[Offer]:
    offers: List[Offer] = []
    seen = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for page in range(1, max_pages + 1):
        url = f"https://benchpromos.com.br/notebooks?page={page}"
        try:
            r = session.get(url, timeout=15)
            r.raise_for_status()
            soup = BeautifulSoup(r.text, "lxml")
        except Exception as e:
            log.warning("BenchPromos erro pag %d: %s", page, e)
            break

        for a in soup.find_all("a", href=True):
            href = a["href"]
            if not href.startswith("/notebooks/") or len(href) < 18:
                continue
            full_url = urljoin("https://benchpromos.com.br", href)
            if full_url in seen:
                continue
            txt = " ".join(a.get_text(" ", strip=True).split())
            gpu = normalize_gpu(txt)
            if not gpu or gpu not in TARGET_GPUS:
                continue
            prices = [parse_brl(p) for p in re.findall(r"R\$\s*[\d\.]+,\d{2}", txt)]
            prices = [p for p in prices if p is not None and p >= 3000]
            if not prices:
                continue
            seen.add(full_url)
            p_pix = min(prices)

            # Extrai loja ("Menor preço via Loja")
            m_store = re.search(r"Menor\s+preço\s+via\s+([A-Za-zÀ-ÿ0-9 !]+?)(?:\s+R\$|$)", txt, re.I)
            store_name = m_store.group(1).strip() if m_store else "BenchPromos"

            # Limpa titulo
            clean = re.sub(r"^(?:EM\s+PROMOÇÃO|TESTADO\s+NO\s+CANAL|\s)+", "", txt, flags=re.I)
            clean = re.split(r"Menor\s+preço|TESTADO\s+NO\s+CANAL", clean, maxsplit=1, flags=re.I)[0].strip()
            # BenchPromos frequentemente duplica o titulo no card
            half = len(clean) // 2
            if half > 20 and clean[:half].strip() == clean[half:].strip():
                clean = clean[:half].strip()

            m_ram = re.search(r"(\d{1,2})\s*GB\s*RAM", clean, re.I)
            ram_gb = int(m_ram.group(1)) if m_ram else None
            m_ssd = re.search(r"(512\s*GB|1\s*TB|2\s*TB)\s*SSD", clean, re.I)
            ssd_gb = None
            if m_ssd:
                sval = m_ssd.group(1).upper()
                ssd_gb = 1000 if "1" in sval and "TB" in sval else (2000 if "2" in sval and "TB" in sval else 512)

            os_name = "Linux" if "linux" in clean.lower() else ("Windows 11" if "windows" in clean.lower() else "")
            brand = ""
            for b in ["Acer", "ASUS", "Avell", "Lenovo", "Dell", "Alienware", "Gigabyte", "MSI", "Samsung", "HP", "Predator"]:
                if b.lower() in clean.lower():
                    brand = "Acer" if b == "Predator" else ("Dell" if b == "Alienware" else b)
                    break

            tgp_w, tgp_note = estimate_tgp(clean, gpu, None)
            is_promo = "EM PROMOÇÃO" in txt.upper()
            vram_type = "GDDR7" if "50" in gpu else "GDDR6"

            # Extrai SKU conhecido do titulo para deduplicar com QNC
            m_sku = re.search(
                r"\b([A-Z]{2,5}\d{2,4}-[A-Z0-9]{2,5}-[A-Z0-9]{2,5}|FX\d{3}[A-Z]{2,3}-[A-Z0-9]{4,6}|V3607[A-Z]{2}-[A-Z0-9]{4,6}|NP\d{3}[A-Z]{3}-[A-Z0-9]{4,6}|GM\d[A-Z0-9]{4,6}|83[A-Z0-9]{8})\b",
                clean,
                re.I,
            )
            extracted_sku = m_sku.group(1).upper() if m_sku else ""
            slug_hash = hashlib.md5(href.encode("utf-8")).hexdigest()[:12]

            offers.append(
                Offer(
                    uid=f"bench_{slug_hash}",
                    source="BenchPromos",
                    brand=brand or "Outro",
                    title=clean[:140],
                    sku=extracted_sku,
                    gpu=gpu,
                    vram_gb=8,
                    vram_type=vram_type,
                    cpu="",
                    ram_gb=ram_gb,
                    ram_soldered=("book6" in clean.lower()),
                    ssd_gb=ssd_gb,
                    screen="",
                    os_name=os_name,
                    tgp_w=tgp_w,
                    tgp_note=tgp_note,
                    adapter_w=None,
                    in_stock=True,
                    price_pix=p_pix,
                    price_no_coupon=p_pix,
                    coupon_code="",
                    coupon_info="",
                    store_name=store_name,
                    url=full_url,
                    is_promo_badge=is_promo,
                    is_refurbished=("recondicionado" in clean.lower() or "recertificado" in clean.lower()),
                    updated_at=now_str,
                )
            )
        time.sleep(0.2)

    log.info("BenchPromos: %d notebooks 8 GB VRAM coletados.", len(offers))
    return offers


# =============================================================================
# AVALIACAO DE PROMOCOES + MERGE COM HISTORICO DA MADRUGADA
# =============================================================================
def load_history() -> Dict[str, Any]:
    if HISTORY_JSON.exists():
        try:
            return json.loads(HISTORY_JSON.read_text(encoding="utf-8"))
        except Exception as e:
            log.warning("Erro ao ler historico anterior: %s", e)
    return {"runs": [], "items": {}}


def score_and_enrich(offers: List[Offer], hist: Dict[str, Any], run_ts: str) -> List[Offer]:
    hist_items = hist.setdefault("items", {})

    for o in offers:
        # Custo efetivo com 16 GB+
        if o.price_pix is not None:
            upg = UPGRADE_8GB_DDR5_COST if (o.ram_gb is not None and o.ram_gb < 16 and not o.ram_soldered) else 0.0
            o.effective_16gb = round(o.price_pix + upg, 2)
        else:
            o.effective_16gb = None

        # Atualiza historico da madrugada por UID
        rec = hist_items.get(o.uid)
        if rec is None:
            rec = {
                "uid": o.uid,
                "source": o.source,
                "title": o.title,
                "gpu": o.gpu,
                "first_seen": run_ts,
                "first_price": o.price_pix,
                "min_price": o.price_pix,
                "min_price_ts": run_ts if o.price_pix else None,
                "min_store": o.store_name,
                "min_url": o.url,
                "min_coupon": o.coupon_info,
                "last_price": o.price_pix,
                "last_seen": run_ts,
                "history": [],
            }
            hist_items[o.uid] = rec

        prev_price = rec.get("last_price")
        if o.in_stock and o.price_pix is not None:
            if rec.get("min_price") is None or o.price_pix < rec["min_price"]:
                rec["min_price"] = o.price_pix
                rec["min_price_ts"] = run_ts
                rec["min_store"] = o.store_name
                rec["min_url"] = o.url
                rec["min_coupon"] = o.coupon_info
            if prev_price is not None and o.price_pix < prev_price - 1:
                o.overnight_delta = round(o.price_pix - prev_price, 2)
            elif rec.get("first_price") is not None and o.price_pix < rec["first_price"] - 1:
                o.overnight_delta = round(o.price_pix - rec["first_price"], 2)
            rec["last_price"] = o.price_pix
            rec["last_seen"] = run_ts
            rec["title"] = o.title
            rec["history"].append({"ts": run_ts, "price": o.price_pix, "store": o.store_name, "coupon": o.coupon_code})
            # Mantem ultimas 96 amostras (~48h)
            rec["history"] = rec["history"][-96:]
        o.overnight_min = rec.get("min_price")

        # Classificacao / Score (0 a 100)
        flags: List[str] = []
        if not o.in_stock or o.effective_16gb is None:
            o.score = 0
            o.verdict = "Sem estoque"
            o.flags = ["SEM ESTOQUE"]
            continue

        score = 40
        p_eff = o.effective_16gb
        is_full_power = (o.tgp_w is not None and o.tgp_w >= 100)
        is_trapped = False

        if o.is_refurbished:
            flags.append("RECONDICIONADO")
            score -= 30
            is_trapped = True
        if o.tgp_w is not None and o.tgp_w <= 65:
            flags.append(f"TGP CAPADO ({o.tgp_w} W)")
            score -= 22
            if o.tgp_w <= 55:
                is_trapped = True
        elif is_full_power:
            flags.append(f"FULL POWER {o.tgp_w} W")
            score += 12

        if o.vram_type.upper() == "GDDR7":
            score += 10
        if "linux" in o.os_name.lower() or "sem so" in o.os_name.lower():
            flags.append("LINUX/SEM SO")
            score += 3
        if o.ram_gb is not None and o.ram_gb < 16:
            flags.append("8 GB RAM (+R$350)")
        if o.ram_gb == 16 and o.ram_free_slots == 1:
            flags.append("16 GB + 1 SLOT LIVRE")
        elif o.ram_free_slots and o.ram_free_slots >= 1:
            flags.append(f"{o.ram_free_slots} SLOT RAM LIVRE")

        # Compara com faixas alvo
        th = DEAL_THRESHOLDS.get(o.gpu)
        if th:
            bom_fp, imp_fp, bom_lo, imp_lo = th
            bom = bom_fp if is_full_power else bom_lo
            imp = imp_fp if is_full_power else imp_lo
            if p_eff <= imp:
                score += 32
                flags.append("PREÇO IMPERDÍVEL")
            elif p_eff <= bom:
                score += 20
                flags.append("BOA FAIXA BF")
            elif p_eff <= bom + 600:
                score += 8
            else:
                score -= 12

        # Compara com historico QNC
        if o.hist_min is not None and o.price_pix is not None and o.price_pix <= o.hist_min * 1.01:
            score += 14
            flags.append("MENOR HISTÓRICO QNC")
        if o.qnc_diff_pct is not None and o.qnc_diff_pct <= -8.0:
            score += 12
            flags.append(f"{o.qnc_diff_pct:+.1f}% vs MÉDIA")
        elif o.qnc_diff_pct is not None and o.qnc_diff_pct <= -4.0:
            score += 6
            flags.append(f"{o.qnc_diff_pct:+.1f}% vs MÉDIA")

        if o.overnight_delta is not None and o.overnight_delta < -50:
            score += 12
            flags.append(f"CAIU {fmt_brl(abs(o.overnight_delta))} NA MADRUGADA")

        if o.is_promo_badge and "EM PROMOÇÃO" not in " ".join(flags):
            score += 5
            flags.append("EM PROMOÇÃO")

        if o.coupon_code:
            flags.append(f"CUPOM: {o.coupon_code}")

        o.score = max(0, min(100, score))
        o.flags = flags

        if is_trapped:
            o.verdict = "Evitar / Armadilha"
        elif o.score >= 78:
            o.verdict = "IMPERDÍVEL"
        elif o.score >= 62:
            o.verdict = "BOA PROMOÇÃO"
        elif o.score >= 48:
            o.verdict = "ACOMPANHAR"
        else:
            o.verdict = "Preço Normal / Caro"

    return offers


def deduplicate_offers(offers: List[Offer]) -> List[Offer]:
    """Deduplica ofertas entre QNC, Avell e BenchPromos mantendo ficha rica e menor preco."""
    by_key: Dict[str, Offer] = {}
    for o in offers:
        # Chave unificada: URL direta Avell ou SKU extraido + GPU; fallback por fonte+titulo
        if o.brand.lower() == "avell" and "avell.com.br/" in o.url.lower():
            slug = o.url.lower().rstrip("/").split("avell.com.br/")[-1]
            k = f"avell_url:{slug}"
        elif o.sku and len(o.sku) >= 6:
            k = f"sku:{re.sub(r'[^a-z0-9]', '', o.sku.lower())}:{o.gpu}"
        elif "storm 550" in o.title.lower() and o.gpu == "RTX 5050":
            k = "avell_url:storm-550-intel-i5-14450hx-rtx5050"
        else:
            k = f"{o.source}:{normalize_key(o.brand, o.title, o.sku)}:{o.gpu}"

        cur = by_key.get(k)
        if cur is None:
            by_key[k] = o
            continue

        # Mescla: prioriza ficha completa do QNC, mas adota o menor preco e preserva promo badge
        prefer_o = (o.source == "QueNotebookComprar" and cur.source != "QueNotebookComprar")
        primary, secondary = (o, cur) if prefer_o else (cur, o)
        if secondary.in_stock and secondary.price_pix is not None:
            if not primary.in_stock or primary.price_pix is None or secondary.price_pix < primary.price_pix:
                primary.price_pix = secondary.price_pix
                primary.store_name = secondary.store_name
                primary.url = secondary.url
                if secondary.coupon_info:
                    primary.coupon_code = secondary.coupon_code
                    primary.coupon_info = secondary.coupon_info
                primary.in_stock = True
        if secondary.is_promo_badge:
            primary.is_promo_badge = True
        by_key[k] = primary
    return list(by_key.values())


# =============================================================================
# PERSISTENCIA (JSON + CSV)
# =============================================================================
def save_history(hist: Dict[str, Any], offers: List[Offer], run_ts: str, duration_s: float) -> None:
    in_stock = [o for o in offers if o.in_stock and o.price_pix]
    top_deals = [o for o in in_stock if o.verdict in ("IMPERDÍVEL", "BOA PROMOÇÃO")]
    hist.setdefault("runs", []).append(
        {
            "ts": run_ts,
            "total_collected": len(offers),
            "in_stock": len(in_stock),
            "good_deals": len(top_deals),
            "duration_s": round(duration_s, 1),
        }
    )
    hist["runs"] = hist["runs"][-200:]
    hist["last_run"] = run_ts
    HISTORY_JSON.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding="utf-8")

    # Append CSV
    write_header = not HISTORY_CSV.exists()
    with HISTORY_CSV.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        if write_header:
            w.writerow([
                "timestamp", "source", "gpu", "brand", "title", "sku", "ram_gb",
                "tgp_w", "in_stock", "price_pix", "effective_16gb", "hist_min",
                "qnc_diff_pct", "overnight_min", "coupon", "store", "score", "verdict", "url"
            ])
        for o in in_stock:
            w.writerow([
                run_ts, o.source, o.gpu, o.brand, o.title, o.sku, o.ram_gb or "",
                o.tgp_w or "", "Sim", o.price_pix, o.effective_16gb, o.hist_min or "",
                o.qnc_diff_pct if o.qnc_diff_pct is not None else "", o.overnight_min or "",
                o.coupon_info, o.store_name, o.score, o.verdict, o.url
            ])


# =============================================================================
# RELATORIOS PARA AS 6H DA MANHA (MARKDOWN + HTML INTERATIVO)
# =============================================================================
def generate_reports(offers: List[Offer], hist: Dict[str, Any], run_ts: str) -> None:
    in_stock = [o for o in offers if o.in_stock and o.price_pix is not None]
    in_stock.sort(key=lambda o: (-o.score, o.effective_16gb or 999999))

    imperdiveis = [o for o in in_stock if o.verdict == "IMPERDÍVEL"]
    boas = [o for o in in_stock if o.verdict == "BOA PROMOÇÃO"]
    abaixo_8k = sorted([o for o in in_stock if (o.price_pix or 999999) <= 8000], key=lambda o: (o.effective_16gb or 999999))
    ram16_free = sorted(
        [o for o in in_stock if o.ram_gb == 16 and (o.ram_free_slots or 0) >= 1],
        key=lambda o: (o.price_pix or 999999),
    )
    quedas = [o for o in in_stock if o.overnight_delta is not None and o.overnight_delta < -50]
    quedas.sort(key=lambda o: o.overnight_delta or 0)

    # Melhores oportunidades da madrugada inteira (mesmo se acabou estoque depois)
    overnight_best = []
    for rec in hist.get("items", {}).values():
        mp = rec.get("min_price")
        if mp is not None and mp <= 8500:
            overnight_best.append(rec)
    overnight_best.sort(key=lambda r: r["min_price"])

    runs = hist.get("runs", [])
    n_runs = len(runs)
    first_run = runs[0]["ts"] if runs else run_ts

    # --- MARKDOWN ---
    md: List[str] = [
        f"# Monitor Black Friday — Notebooks 8 GB VRAM",
        f"",
        f"- **Última atualização:** `{run_ts}`",
        f"- **Rodadas registradas:** `{n_runs}` (desde `{first_run}`)",
        f"- **Em estoque agora:** `{len(in_stock)}` ofertas | **Imperdíveis:** `{len(imperdiveis)}` | **Boas promoções:** `{len(boas)}` | **Abaixo de R$ 8.000:** `{len(abaixo_8k)}` | **16 GB + 1 slot livre:** `{len(ram16_free)}`",
        f"",
    ]

    def md_table(items: List[Offer], limit: int = 20) -> List[str]:
        if not items:
            return ["*Nenhum item nesta categoria no momento.*", ""]
        lines = [
            "| Score | Status | GPU | Modelo | RAM & Slots | TGP | Preço Pix | Efetivo 16GB+ | Menor Hist. / Madrugada | Loja & Cupom |",
            "|---:|---|---|---|---|---:|---:|---:|---|---|",
        ]
        for o in items[:limit]:
            ram_s = o.ram_layout if o.ram_layout else (f"{o.ram_gb} GB" if o.ram_gb else "?")
            tgp_s = f"{o.tgp_w} W" if o.tgp_w else "?"
            h_s = f"QNC: {fmt_brl(o.hist_min)} / Noite: {fmt_brl(o.overnight_min)}"
            coup = f" (`{o.coupon_info}`)" if o.coupon_info else ""
            link = f"[{o.store_name}]({o.url})" if o.url else o.store_name
            lines.append(
                f"| **{o.score}** | {o.verdict} | **{o.gpu}** | {o.title} | {ram_s} | {tgp_s} | "
                f"**{fmt_brl(o.price_pix)}** | {fmt_brl(o.effective_16gb)} | "
                f"{h_s} | {link}{coup} |"
            )
        lines.append("")
        return lines

    md.append("## 1. Destaques Imperdíveis & Boas Promoções (Ordenado por Score)")
    md.extend(md_table(imperdiveis + boas, limit=20))

    md.append("## 2. Notebooks com 16 GB de RAM e 1 Slot Livre (Fácil Upgrade p/ 32 GB)")
    md.extend(md_table(ram16_free, limit=30))

    if quedas:
        md.append("## 3. Quedas de Preço Detectadas Durante a Madrugada")
        md.extend(md_table(quedas, limit=15))

    md.append("## 4. Todos os Notebooks em Estoque Abaixo de R$ 8.000 (por Preço Efetivo 16 GB+)")
    md.extend(md_table(abaixo_8k, limit=40))

    md.append("## 5. Menores Preços Registrados na Madrugada (≤ R$ 8.500 — inclui ofertas relâmpago)")
    if overnight_best:
        md.append("| Menor Preço | Quando | GPU | Modelo | Loja | Cupom | Preço Atual |")
        md.append("|---:|---|---|---|---|---|---:|")
        for rec in overnight_best[:20]:
            link = f"[{rec.get('min_store', '')}]({rec.get('min_url', '')})" if rec.get("min_url") else rec.get("min_store", "")
            md.append(
                f"| **{fmt_brl(rec['min_price'])}** | {rec.get('min_price_ts', '')} | "
                f"{rec.get('gpu', '')} | {rec.get('title', '')[:70]} | {link} | {rec.get('min_coupon', '')} | "
                f"{fmt_brl(rec.get('last_price'))} |"
            )
        md.append("")
    else:
        md.append("*Aguardando mais execuções.*\n")

    REPORT_MD.write_text("\n".join(md), encoding="utf-8")

    # --- HTML DASHBOARD (ordenavel por qualquer coluna + filtro 16 GB + 1 slot livre!) ---
    def badge_cls(verdict: str) -> str:
        v = verdict.upper()
        if "IMPERD" in v:
            return "b-green"
        if "BOA" in v:
            return "b-blue"
        if "EVITAR" in v or "ARMADILHA" in v:
            return "b-red"
        return "b-amber"

    def gpu_cls(gpu: str) -> str:
        if "5060" in gpu:
            return "g-5060"
        if "5050" in gpu:
            return "g-5050"
        if "5070" in gpu or "4070" in gpu:
            return "g-70"
        return "g-4060"

    def render_rows(items: List[Offer]) -> str:
        out = []
        for o in items:
            flags_html = " ".join(f'<span class="tag">{html.escape(fl)}</span>' for fl in o.flags[:6])
            tgp_cls = "tgp-hi" if (o.tgp_w or 0) >= 100 else ("tgp-mid" if (o.tgp_w or 0) >= 75 else "tgp-lo")
            tgp_lbl = f"{o.tgp_w} W" if o.tgp_w else "?"
            ram_lbl = f"{o.ram_gb} GB" if o.ram_gb else "?"
            ram_sub = html.escape(o.ram_layout) if o.ram_layout else "—"
            slot_badge = ""
            if o.ram_gb == 16 and (o.ram_free_slots or 0) >= 1:
                slot_badge = '<div style="margin-top:3px"><span class="badge b-green">1 slot livre</span></div>'
            elif (o.ram_free_slots or 0) >= 1:
                slot_badge = f'<div style="margin-top:3px"><span class="badge b-blue">{o.ram_free_slots} livre</span></div>'
            elif o.ram_free_slots == 0:
                slot_badge = '<div class="sub">0 livres</div>'
            diff_lbl = f"{o.qnc_diff_pct:+.1f}%" if o.qnc_diff_pct is not None else "—"
            diff_sort = o.qnc_diff_pct if o.qnc_diff_pct is not None else 999
            coup_html = f'<div class="coup">Cupom: <b>{html.escape(o.coupon_info)}</b></div>' if o.coupon_info else ""
            all_st = f'<div class="sub">{html.escape(o.all_stores_summary)}</div>' if o.all_stores_summary else ""
            search_blob = f"{o.title} {o.brand} {o.cpu} {o.gpu} {o.os_name} {o.store_name} {o.coupon_info} {o.ram_layout}".lower()
            free_num = o.ram_free_slots if o.ram_free_slots is not None else -1
            out.append(
                f"""<tr data-gpu="{html.escape(o.gpu)}" data-price="{int(o.effective_16gb or 999999)}" data-pix="{int(o.price_pix or 999999)}" data-ram="{o.ram_gb or 0}" data-free="{free_num}" data-tgp="{o.tgp_w or 0}" data-score="{o.score}" data-diff="{diff_sort}" data-verdict="{html.escape(o.verdict)}" data-search="{html.escape(search_blob)}">
                <td class="num" data-sort="{o.score}"><b>{o.score}</b></td>
                <td data-sort="{html.escape(o.verdict)}"><span class="badge {badge_cls(o.verdict)}">{html.escape(o.verdict)}</span></td>
                <td data-sort="{html.escape(o.gpu)}"><span class="badge {gpu_cls(o.gpu)}">{html.escape(o.gpu)}</span><div class="sub">{html.escape(o.vram_type)}</div></td>
                <td data-sort="{html.escape(o.title.lower())}">
                    <div class="title">{html.escape(o.title)}</div>
                    <div class="sub">{html.escape(o.cpu)} • {html.escape(o.screen)} • {html.escape(o.os_name)}</div>
                    <div class="tags">{flags_html}</div>
                </td>
                <td class="c" data-sort="{(o.ram_gb or 0) * 10 + max(0, free_num)}"><b>{ram_lbl}</b><div class="sub">{ram_sub}</div>{slot_badge}</td>
                <td class="c" data-sort="{o.tgp_w or 0}"><span class="badge {tgp_cls}" title="{html.escape(o.tgp_note)}">{tgp_lbl}</span></td>
                <td class="num price" data-sort="{int(o.price_pix or 999999)}">{fmt_brl(o.price_pix)}</td>
                <td class="num" data-sort="{int(o.effective_16gb or 999999)}"><b>{fmt_brl(o.effective_16gb)}</b></td>
                <td class="c" data-sort="{diff_sort}">
                    <div>Hist: {fmt_brl(o.hist_min)} ({diff_lbl})</div>
                    <div class="sub">Noite: {fmt_brl(o.overnight_min)}</div>
                </td>
                <td data-sort="{html.escape(o.store_name.lower())}">
                    <a class="btn" href="{html.escape(o.url)}" target="_blank" rel="noopener">{html.escape(o.store_name)} ↗</a>
                    <div class="sub">Fonte: {html.escape(o.source)}</div>
                    {coup_html}{all_st}
                </td>
            </tr>"""
            )
        return "\n".join(out)

    top_rows_html = render_rows((imperdiveis + boas)[:25])
    ram16_rows_html = render_rows(ram16_free)
    all_rows_html = render_rows(sorted(in_stock, key=lambda o: (o.effective_16gb or 999999)))

    overnight_rows = []
    for rec in overnight_best[:25]:
        mp_val = int(rec["min_price"] or 999999)
        lp_val = int(rec.get("last_price") or 999999)
        overnight_rows.append(
            f"""<tr>
            <td class="num price" data-sort="{mp_val}">{fmt_brl(rec['min_price'])}</td>
            <td class="c" data-sort="{html.escape(str(rec.get('min_price_ts', '')))}">{html.escape(str(rec.get('min_price_ts', '')))}</td>
            <td data-sort="{html.escape(str(rec.get('gpu', '')))}"><span class="badge {gpu_cls(rec.get('gpu', ''))}">{html.escape(str(rec.get('gpu', '')))}</span></td>
            <td data-sort="{html.escape(str(rec.get('title', '')).lower())}">{html.escape(str(rec.get('title', '')))}</td>
            <td class="num" data-sort="{lp_val}">{fmt_brl(rec.get('last_price'))}</td>
            <td data-sort="{html.escape(str(rec.get('min_store', '')).lower())}"><a class="btn" href="{html.escape(str(rec.get('min_url', '#')))}" target="_blank" rel="noopener">{html.escape(str(rec.get('min_store', 'Ver')))} ↗</a>
            <div class="sub">{html.escape(str(rec.get('min_coupon', '')))}</div></td>
        </tr>"""
        )

    std_thead = """<thead><tr>
      <th class="sortable" data-type="num">Score</th>
      <th class="sortable" data-type="text">Status</th>
      <th class="sortable" data-type="text">GPU</th>
      <th class="sortable" data-type="text">Notebook &amp; Alertas</th>
      <th class="sortable" data-type="num">RAM &amp; Slots</th>
      <th class="sortable" data-type="num">TGP</th>
      <th class="sortable" data-type="num">Pix</th>
      <th class="sortable" data-type="num">Efetivo 16GB+</th>
      <th class="sortable" data-type="num">Histórico / Noite</th>
      <th class="sortable" data-type="text">Loja &amp; Cupom</th>
    </tr></thead>"""

    html_doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Monitor Black Friday — Notebooks 8 GB VRAM</title>
<style>
  body {{ font-family: 'Segoe UI', system-ui, sans-serif; background:#0f172a; color:#e2e8f0; margin:0; padding:20px; }}
  .wrap {{ max-width: 1480px; margin: 0 auto; }}
  h1 {{ margin:0 0 6px; font-size:24px; color:#fff; }}
  h2 {{ margin:26px 0 10px; font-size:18px; color:#93c5fd; border-bottom:1px solid #334155; padding-bottom:6px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; }}
  .hint {{ font-size:12px; font-weight:400; color:#94a3b8; }}
  .meta {{ color:#94a3b8; font-size:13px; margin-bottom:16px; }}
  .nav {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:16px; }}
  .nav a {{ background:#1e293b; color:#93c5fd; text-decoration:none; border:1px solid #334155; border-radius:8px; padding:6px 12px; font-size:13px; font-weight:600; }}
  .nav a:hover {{ background:#2563eb; color:#fff; border-color:#3b82f6; }}
  .nav a.dl {{ background:#065f46; color:#a7f3d0; border-color:#047857; }}
  .nav a.dl:hover {{ background:#047857; color:#fff; }}
  .tbl-wrap {{ overflow-x:auto; border-radius:10px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(175px,1fr)); gap:12px; margin-bottom:20px; }}
  .kpi {{ background:#1e293b; border:1px solid #334155; border-radius:10px; padding:14px; }}
  .kpi .v {{ font-size:24px; font-weight:700; color:#fff; }}
  .kpi .l {{ font-size:12px; color:#94a3b8; margin-top:2px; }}
  .filters {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px; align-items:center; background:#1e293b; padding:12px; border-radius:10px; border:1px solid #334155; }}
  .filters button, .filters input, .filters select {{ background:#0f172a; color:#e2e8f0; border:1px solid #475569; border-radius:8px; padding:7px 11px; font-size:13px; }}
  .filters button, .filters select {{ cursor:pointer; }}
  .filters button.active {{ background:#2563eb; border-color:#3b82f6; color:#fff; font-weight:600; }}
  .filters label {{ display:inline-flex; align-items:center; gap:5px; font-size:13px; cursor:pointer; background:#0f172a; padding:7px 11px; border-radius:8px; border:1px solid #475569; }}
  .count-pill {{ margin-left:auto; font-size:12px; color:#93c5fd; font-weight:600; }}
  table {{ width:100%; border-collapse:collapse; background:#1e293b; border-radius:10px; overflow:hidden; font-size:13px; }}
  th {{ background:#0b1220; color:#cbd5e1; text-align:left; padding:10px 8px; position:sticky; top:0; user-select:none; }}
  th.sortable {{ cursor:pointer; transition:background .15s; }}
  th.sortable:hover {{ background:#1e3a8a; color:#fff; }}
  th.sortable::after {{ content:' ⇅'; font-size:11px; color:#64748b; }}
  th.sort-asc::after {{ content:' ▲'; color:#60a5fa; }}
  th.sort-desc::after {{ content:' ▼'; color:#60a5fa; }}
  td {{ padding:9px 8px; border-top:1px solid #334155; vertical-align:top; }}
  tr:hover td {{ background:#273549; }}
  .num {{ text-align:right; white-space:nowrap; }}
  .c {{ text-align:center; white-space:nowrap; }}
  .price {{ font-size:15px; font-weight:700; color:#4ade80; }}
  .title {{ font-weight:600; color:#f8fafc; }}
  .sub {{ font-size:11px; color:#94a3b8; margin-top:2px; white-space:normal; }}
  .coup {{ font-size:11px; color:#fde047; margin-top:3px; }}
  .badge {{ display:inline-block; padding:2px 7px; border-radius:999px; font-size:11px; font-weight:700; white-space:nowrap; }}
  .b-green {{ background:#065f46; color:#a7f3d0; }}
  .b-blue {{ background:#1e40af; color:#bfdbfe; }}
  .b-amber {{ background:#78350f; color:#fde68a; }}
  .b-red {{ background:#7f1d1d; color:#fecaca; }}
  .g-5060 {{ background:#064e3b; color:#6ee7b7; }}
  .g-5050 {{ background:#1e3a8a; color:#93c5fd; }}
  .g-4060 {{ background:#713f12; color:#fcd34d; }}
  .g-70 {{ background:#581c87; color:#e9d5ff; }}
  .tgp-hi {{ background:#14532d; color:#86efac; }}
  .tgp-mid {{ background:#713f12; color:#fde047; }}
  .tgp-lo {{ background:#7f1d1d; color:#fca5a5; }}
  .tags {{ margin-top:4px; display:flex; flex-wrap:wrap; gap:4px; }}
  .tag {{ background:#334155; color:#cbd5e1; font-size:10px; padding:1px 6px; border-radius:4px; }}
  .btn {{ display:inline-block; background:#2563eb; color:#fff; text-decoration:none; padding:4px 9px; border-radius:6px; font-weight:600; font-size:12px; }}
  .btn:hover {{ background:#1d4ed8; }}
</style>
</head>
<body>
<div class="wrap">
  <h1>Monitor Black Friday — Notebooks 8 GB VRAM (Brasil)</h1>
  <div class="meta">Última atualização: <b>{run_ts}</b> • Rodadas registradas: <b>{n_runs}</b> (desde {first_run}) • Clique em qualquer cabeçalho de coluna para ordenar ▲/▼</div>

  <div class="nav">
    <a href="#destaques">1. Destaques ({len(imperdiveis) + len(boas)})</a>
    <a href="#ram16">2. 16 GB RAM + 1 Slot Livre ({len(ram16_free)})</a>
    <a href="#madrugada">3. Menores da Madrugada</a>
    <a href="#catalogo">4. Catálogo Completo ({len(in_stock)})</a>
    <a class="dl" href="notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx" download>⬇ Planilha Excel (.xlsx)</a>
    <a class="dl" href="historico_precos.csv" download>⬇ Histórico (.csv)</a>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="v">{len(imperdiveis)}</div><div class="l">Ofertas IMPERDÍVEIS agora</div></div>
    <div class="kpi"><div class="v">{len(boas)}</div><div class="l">BOAS PROMOÇÕES agora</div></div>
    <div class="kpi"><div class="v">{len(ram16_free)}</div><div class="l">16 GB RAM + 1 slot livre</div></div>
    <div class="kpi"><div class="v">{len(abaixo_8k)}</div><div class="l">Em estoque ≤ R$ 8.000</div></div>
    <div class="kpi"><div class="v">{len(quedas)}</div><div class="l">Quedas na madrugada</div></div>
    <div class="kpi"><div class="v">{len(in_stock)}</div><div class="l">Total real em estoque</div></div>
  </div>

  <h2 id="destaques">1. Destaques que Valem a Pena AGORA <span class="hint">Clique em qualquer coluna para ordenar</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    {std_thead}
    <tbody>{top_rows_html or '<tr><td colspan="10" class="c">Nenhuma oferta com score >= 62 nesta rodada.</td></tr>'}</tbody>
  </table></div>

  <h2 id="ram16">2. Notebooks com 16 GB de RAM e 1 Slot Livre (Fácil Upgrade p/ 32 GB) <span class="hint">Apenas modelos com 1x 16 GB + slot vazio em estoque</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    {std_thead}
    <tbody>{ram16_rows_html or '<tr><td colspan="10" class="c">Nenhum modelo 16 GB com 1 slot livre em estoque nesta rodada.</td></tr>'}</tbody>
  </table></div>

  <h2 id="madrugada">3. Menores Preços Registrados na Madrugada (≤ R$ 8.500 — inclui ofertas relâmpago) <span class="hint">Clique nas colunas para ordenar</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    <thead><tr>
      <th class="sortable" data-type="num">Menor Preço</th>
      <th class="sortable" data-type="text">Horário</th>
      <th class="sortable" data-type="text">GPU</th>
      <th class="sortable" data-type="text">Modelo</th>
      <th class="sortable" data-type="num">Último Preço</th>
      <th class="sortable" data-type="text">Loja / Cupom</th>
    </tr></thead>
    <tbody>{"".join(overnight_rows) or '<tr><td colspan="6" class="c">Sem registros ainda.</td></tr>'}</tbody>
  </table></div>

  <h2 id="catalogo">4. Catálogo Completo em Estoque (Filtros + Ordenação Rápida)</h2>
  <div class="filters">
    <button class="gpu-btn active" onclick="setGpu('ALL', this)">Todas GPUs</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5060', this)">RTX 5060</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5050', this)">RTX 5050</button>
    <button class="gpu-btn" onclick="setGpu('RTX 4060', this)">RTX 4060</button>
    <button class="gpu-btn" onclick="setGpu('RTX 4070', this)">RTX 4070</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5070', this)">RTX 5070</button>

    <select id="ramFilter" onchange="applyFilters()" title="Filtrar por RAM e slots livres">
      <option value="ALL">RAM: Todas</option>
      <option value="16FREE">16 GB + 1 slot livre</option>
      <option value="ANYFREE">Qualquer com slot livre (8 ou 16 GB)</option>
      <option value="16PLUS">16 GB ou mais (todos)</option>
    </select>

    <label><input type="checkbox" id="onlyFullPower" onchange="applyFilters()"> Só Full Power (≥100 W)</label>

    <input id="maxPrice" type="number" placeholder="Teto R$" value="8000" oninput="applyFilters()" style="width:105px">
    <button onclick="document.getElementById('maxPrice').value=''; applyFilters();">Sem teto</button>
    <input id="searchBox" type="text" placeholder="Buscar (TUF, Nitro, Linux...)" oninput="applyFilters()" style="width:190px">

    <select id="quickSort" onchange="applyQuickSort()">
      <option value="eff:asc">Ordenar: Menor Efetivo 16GB+ ↑</option>
      <option value="pix:asc">Ordenar: Menor Pix ↑</option>
      <option value="score:desc">Ordenar: Maior Score ↓</option>
      <option value="tgp:desc">Ordenar: Maior TGP ↓</option>
      <option value="ram:desc">Ordenar: Maior RAM ↓</option>
      <option value="diff:asc">Ordenar: Maior Desconto QNC ↑</option>
    </select>
    <span id="visibleCount" class="count-pill"></span>
  </div>
  <div class="tbl-wrap"><table id="allTable" class="sortable-table">
    {std_thead}
    <tbody>{all_rows_html}</tbody>
  </table></div>
</div>
<script>
// Ordenacao generica clicando em qualquer cabecalho de qualquer tabela
document.querySelectorAll('table.sortable-table').forEach(table => {{
  const headers = table.querySelectorAll('thead th.sortable');
  headers.forEach((th, colIdx) => {{
    th.addEventListener('click', () => {{
      const tbody = table.querySelector('tbody');
      const rows = Array.from(tbody.querySelectorAll('tr')).filter(r => r.children.length > 1);
      const isAsc = !th.classList.contains('sort-asc');
      headers.forEach(h => h.classList.remove('sort-asc', 'sort-desc'));
      th.classList.add(isAsc ? 'sort-asc' : 'sort-desc');
      const type = th.dataset.type || 'text';
      rows.sort((a, b) => {{
        const av = a.children[colIdx]?.dataset.sort ?? a.children[colIdx]?.innerText ?? '';
        const bv = b.children[colIdx]?.dataset.sort ?? b.children[colIdx]?.innerText ?? '';
        if (type === 'num') {{
          const na = parseFloat(av); const nb = parseFloat(bv);
          const va = isNaN(na) ? (isAsc ? 1e12 : -1e12) : na;
          const vb = isNaN(nb) ? (isAsc ? 1e12 : -1e12) : nb;
          return isAsc ? va - vb : vb - va;
        }}
        return isAsc ? String(av).localeCompare(String(bv), 'pt-BR') : String(bv).localeCompare(String(av), 'pt-BR');
      }});
      rows.forEach(r => tbody.appendChild(r));
    }});
  }});
}});

// Ordenacao rapida no Catalogo Completo
function applyQuickSort() {{
  const [key, dir] = document.getElementById('quickSort').value.split(':');
  const tbody = document.querySelector('#allTable tbody');
  const rows = Array.from(tbody.querySelectorAll('tr'));
  const mult = (dir === 'asc') ? 1 : -1;
  const mapKey = {{ eff: 'price', pix: 'pix', score: 'score', tgp: 'tgp', ram: 'ram', diff: 'diff' }}[key];
  rows.sort((a, b) => ((parseFloat(a.dataset[mapKey]) || 0) - (parseFloat(b.dataset[mapKey]) || 0)) * mult);
  rows.forEach(r => tbody.appendChild(r));
  document.querySelectorAll('#allTable thead th').forEach(h => h.classList.remove('sort-asc', 'sort-desc'));
}}

let curGpu = 'ALL';
function setGpu(g, btn) {{
  curGpu = g;
  document.querySelectorAll('.gpu-btn').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  applyFilters();
}}
function applyFilters() {{
  const maxP = parseFloat(document.getElementById('maxPrice').value) || Infinity;
  const ramF = document.getElementById('ramFilter').value;
  const onlyFP = document.getElementById('onlyFullPower').checked;
  const q = (document.getElementById('searchBox').value || '').trim().toLowerCase();
  let shown = 0, total = 0;
  document.querySelectorAll('#allTable tbody tr').forEach(tr => {{
    total++;
    const g = tr.dataset.gpu;
    const p = parseFloat(tr.dataset.price);
    const ram = parseInt(tr.dataset.ram || '0', 10);
    const free = parseInt(tr.dataset.free || '-1', 10);
    const tgp = parseInt(tr.dataset.tgp || '0', 10);
    const blob = tr.dataset.search || '';
    const okG = (curGpu === 'ALL' || g === curGpu);
    const okP = (p <= maxP);
    const okFP = (!onlyFP || tgp >= 100);
    const okQ = (!q || blob.includes(q));
    let okR = true;
    if (ramF === '16FREE') okR = (ram === 16 && free >= 1);
    else if (ramF === 'ANYFREE') okR = (free >= 1);
    else if (ramF === '16PLUS') okR = (ram >= 16);
    const vis = (okG && okP && okFP && okQ && okR);
    tr.style.display = vis ? '' : 'none';
    if (vis) shown++;
  }});
  document.getElementById('visibleCount').textContent = `Exibindo ${{shown}} de ${{total}} ofertas`;
}}
applyFilters();
</script>
</body>
</html>
"""
    REPORT_HTML.write_text(html_doc, encoding="utf-8")
    log.info("Relatorios atualizados: %s e %s", REPORT_MD.name, REPORT_HTML.name)


# =============================================================================
# ATUALIZACAO DA PLANILHA EXCEL (COM ABA AO VIVO + PROTECAO CONTRA FILE LOCK)
# =============================================================================
def update_excel(offers: List[Offer], run_ts: str) -> None:
    if not XLSX_PATH.exists():
        log.warning("Planilha base nao encontrada em %s — pulando atualizacao Excel.", XLSX_PATH)
        return

    wb = openpyxl.load_workbook(XLSX_PATH)

    # 1. Cria/recria aba "Ofertas Ao Vivo (Monitor)"
    live_name = "Ofertas Ao Vivo (Monitor)"
    if live_name in wb.sheetnames:
        del wb[live_name]
    ws = wb.create_sheet(title=live_name, index=0)  # primeira aba para abrir direto as 6h!
    ws.views.sheetView[0].showGridLines = True

    in_stock = sorted(
        [o for o in offers if o.in_stock and o.price_pix is not None],
        key=lambda o: (-o.score, o.effective_16gb or 999999),
    )

    headers = [
        "Score", "Status BF", "GPU", "VRAM", "Marca", "Modelo", "CPU",
        "RAM (GB)", "Slots Livres", "Layout RAM", "SSD (GB)", "TGP Est. (W)", "Sistema",
        "Preço Pix (R$)", "Efetivo 16GB+", "Menor Hist. QNC", "Var. QNC (%)",
        "Menor da Madrugada", "Loja", "Cupom", "Fonte", "Link / Outras Lojas"
    ]
    widths = [8, 18, 12, 10, 12, 34, 24, 10, 12, 24, 10, 12, 13, 15, 15, 15, 12, 16, 16, 20, 18, 42]

    navy_dark = PatternFill("solid", fgColor="1B365D")
    navy_hdr = PatternFill("solid", fgColor="243B53")
    slate_sub = PatternFill("solid", fgColor="E2E8F0")
    zebra = PatternFill("solid", fgColor="F8FAFC")
    white = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    med = Side(border_style="medium", color="1B365D")
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_hdr = Border(left=thin, right=thin, top=med, bottom=med)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    c1 = ws.cell(1, 1, f"Monitor Black Friday Ao Vivo — Atualizado em {run_ts} ({len(in_stock)} ofertas em estoque)")
    c1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    c1.fill = navy_dark
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    c2 = ws.cell(2, 1, "Ordenado por Score de Oportunidade (IMPERDÍVEL -> BOA PROMOÇÃO). Fontes: QueNotebookComprar (API), Avell Oficial e BenchPromos.")
    c2.font = Font(name="Calibri", size=10, italic=True, color="334155")
    c2.fill = slate_sub
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 8

    ws.row_dimensions[4].height = 30
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(4, idx, h)
        c.fill = navy_hdr
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = b_hdr
        ws.column_dimensions[get_column_letter(idx)].width = w

    for i, o in enumerate(in_stock):
        r = 5 + i
        bg = white if i % 2 == 0 else zebra
        row_vals = [
            o.score, o.verdict, o.gpu, o.vram_type, o.brand, o.title, o.cpu,
            o.ram_gb, o.ram_free_slots, o.ram_layout, o.ssd_gb, o.tgp_w, o.os_name,
            o.price_pix, o.effective_16gb, o.hist_min,
            (o.qnc_diff_pct / 100.0) if o.qnc_diff_pct is not None else None,
            o.overnight_min, o.store_name, o.coupon_info, o.source,
            o.all_stores_summary or o.url,
        ]
        for ci, val in enumerate(row_vals, start=1):
            c = ws.cell(r, ci, val)
            c.fill = bg
            c.border = b_cell
            c.font = Font(name="Calibri", size=10, color="0F172A")
            if ci == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.font = Font(name="Calibri", size=10, bold=True)
            elif ci == 2:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if o.verdict == "IMPERDÍVEL":
                    c.fill = PatternFill("solid", fgColor="DCFCE7")
                    c.font = Font(name="Calibri", size=10, bold=True, color="166534")
                elif o.verdict == "BOA PROMOÇÃO":
                    c.fill = PatternFill("solid", fgColor="DBEAFE")
                    c.font = Font(name="Calibri", size=10, bold=True, color="1E40AF")
                elif "Evitar" in o.verdict:
                    c.fill = PatternFill("solid", fgColor="FEE2E2")
                    c.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
                else:
                    c.fill = PatternFill("solid", fgColor="FEF9C3")
                    c.font = Font(name="Calibri", size=10, bold=True, color="854D0E")
            elif ci in (3, 4, 5, 13, 19, 21):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if ci == 3:
                    c.font = Font(name="Calibri", size=10, bold=True, color="065F46" if "5060" in o.gpu else "1E3A8A")
            elif ci in (8, 11):
                c.number_format = '0" GB"'
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 9:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if o.ram_free_slots is not None and o.ram_free_slots >= 1:
                    c.fill = PatternFill("solid", fgColor="DCFCE7" if o.ram_gb == 16 else "DBEAFE")
                    c.font = Font(name="Calibri", size=10, bold=True, color="166534" if o.ram_gb == 16 else "1E40AF")
            elif ci == 12:
                c.number_format = '0" W"'
                c.alignment = Alignment(horizontal="center", vertical="center")
                if o.tgp_w is not None:
                    if o.tgp_w >= 100:
                        c.fill = PatternFill("solid", fgColor="DCFCE7")
                        c.font = Font(name="Calibri", size=10, bold=True, color="166534")
                    elif o.tgp_w <= 65:
                        c.fill = PatternFill("solid", fgColor="FEE2E2")
                        c.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
                    else:
                        c.fill = PatternFill("solid", fgColor="FEF9C3")
                        c.font = Font(name="Calibri", size=10, bold=True, color="854D0E")
            elif ci in (14, 15, 16, 18):
                c.number_format = '"R$ "#,##0'
                c.alignment = Alignment(horizontal="right", vertical="center")
                if ci in (14, 15):
                    c.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif ci == 17:
                c.number_format = "+0.0%;-0.0%;0.0%"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 22 and o.url:
                c.hyperlink = o.url
                c.font = Font(name="Calibri", size=9.5, color="1D4ED8", underline="single")
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 28

    ws.freeze_panes = "G5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{max(5, 4 + len(in_stock))}"

    # 2. Tambem tenta atualizar precos correspondentes na aba "Notebooks" (coluna R e T)
    if "Notebooks" in wb.sheetnames:
        ws_nb = wb["Notebooks"]
        # Mapeia por palavras-chave de SKU/modelo
        match_rules = [
            ("anv16-i31-791t", lambda o: "791t" in (o.sku + o.title).lower()),
            ("anv16-i31-541m", lambda o: "anv16" in (o.sku + o.title).lower() and ("core 5" in o.cpu.lower() or "210h" in (o.cpu + o.title).lower())),
            ("storm 560 (ryzen 7)", lambda o: o.brand.lower() == "avell" and "storm 560" in o.title.lower() and "ryzen" in (o.cpu + o.title).lower()),
            ("storm 560 (core i7 / i9)", lambda o: o.brand.lower() == "avell" and "storm 560" in o.title.lower() and ("i9" in (o.cpu + o.title).lower() or "i7" in (o.cpu + o.title).lower())),
            ("storm 550", lambda o: o.brand.lower() == "avell" and "storm 550" in o.title.lower()),
            ("ion a70", lambda o: o.brand.lower() == "avell" and "ion a70" in o.title.lower() and o.gpu == "RTX 5060"),
            ("loq essential (loq-e 15irx11)", lambda o: "loq" in o.title.lower() and ("essential" in o.title.lower() or "loq-e" in o.title.lower() or "15irx11" in (o.sku + o.title).lower())),
            ("v3607vm", lambda o: "v3607vm" in (o.sku + o.title).lower() or ("v16" in o.title.lower() and "asus" in o.brand.lower() and o.gpu == "RTX 5060")),
            ("v3607vh", lambda o: "v3607vh" in (o.sku + o.title).lower() or ("v16" in o.title.lower() and "asus" in o.brand.lower() and o.gpu == "RTX 5050")),
            ("fx608jm", lambda o: "fx608jm" in (o.sku + o.title).lower() and "i5" in (o.cpu + o.title).lower() and o.gpu == "RTX 5060"),
            ("fx608jmr", lambda o: "fx608jmr" in (o.sku + o.title).lower() and o.gpu == "RTX 5060"),
            ("fx608jhr-rv257", lambda o: ("fx608jh" in (o.sku + o.title).lower() or "rv257" in (o.sku + o.title).lower()) and o.gpu == "RTX 5050"),
            ("anv15-52", lambda o: "anv15-52" in (o.sku + o.title).lower() and o.gpu == "RTX 5050"),
            ("anv15-51", lambda o: "anv15" in (o.sku + o.title).lower() and o.gpu == "RTX 4060"),
            ("rog strix g16", lambda o: "strix g16" in o.title.lower() and o.gpu == "RTX 5060"),
            ("legion 5i (gen 10)", lambda o: "legion 5i" in o.title.lower() and o.gpu == "RTX 5060"),
            ("book6 ultra", lambda o: "book6" in o.title.lower() and o.gpu == "RTX 5060"),
        ]
        updated_nb = 0
        for row_idx in range(5, ws_nb.max_row):
            gpu_cell = str(ws_nb.cell(row_idx, 1).value or "")
            mod_cell = str(ws_nb.cell(row_idx, 4).value or "").lower()
            if not mod_cell or gpu_cell == "RESUMO":
                continue
            for key_pat, pred in match_rules:
                if key_pat in mod_cell:
                    matches = [o for o in in_stock if o.gpu == gpu_cell and pred(o)]
                    if matches:
                        best = min(matches, key=lambda x: x.price_pix or 999999)
                        ws_nb.cell(row_idx, 18, best.price_pix)
                        coup_txt = f" | Cupom: {best.coupon_info}" if best.coupon_info else ""
                        ws_nb.cell(row_idx, 20, f"[{run_ts[-5:]}] {best.store_name} ({best.source}){coup_txt}")
                        updated_nb += 1
                    break
        log.info("Aba 'Notebooks': %d linhas sincronizadas com precos ao vivo.", updated_nb)

    # Salva com protecao contra arquivo aberto no Excel
    try:
        wb.save(XLSX_PATH)
        log.info("Planilha salva: %s", XLSX_PATH.name)
    except PermissionError:
        wb.save(XLSX_FALLBACK)
        log.warning("Planilha principal estava aberta no Excel! Salvo em fallback: %s", XLSX_FALLBACK.name)


def trigger_github_pages_deploy() -> None:
    """Quando rodando localmente no Windows, dispara o GitHub Actions para atualizar o Pages sem conflito de git."""
    if os.environ.get("GITHUB_ACTIONS", "").lower() == "true":
        return
    if "--no-remote" in sys.argv:
        return
    gh_exe = shutil.which("gh") or (
        r"C:\Program Files\GitHub CLI\gh.exe" if Path(r"C:\Program Files\GitHub CLI\gh.exe").exists() else None
    )
    if not gh_exe:
        log.info("GitHub CLI (gh) nao encontrado — pulando disparo remoto do GitHub Pages.")
        return
    try:
        kwargs: Dict[str, Any] = {"cwd": str(BASE_DIR), "capture_output": True, "text": True, "timeout": 25}
        if os.name == "nt" and hasattr(subprocess, "CREATE_NO_WINDOW"):
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        res = subprocess.run(
            [gh_exe, "workflow", "run", "update-and-deploy.yml", "--repo", "hcondotta/monitor-notebooks-black-friday"],
            **kwargs,
        )
        if res.returncode == 0:
            log.info("GitHub Actions disparado com sucesso (Pages sera atualizado em ~1 min).")
        else:
            log.warning("Falha ao disparar GitHub Actions (code %d): %s", res.returncode, (res.stderr or res.stdout).strip())
    except Exception as e:
        log.warning("Nao foi possivel disparar GitHub Actions (offline?): %s", e)


# =============================================================================
# MAIN
# =============================================================================
def main() -> int:
    t0 = time.time()
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    log.info("================ INICIO DA COLETA (%s) ================", run_ts)

    session = requests.Session()
    session.headers.update(HEADERS)

    all_offers: List[Offer] = []
    all_offers.extend(fetch_qnc(session))
    all_offers.extend(fetch_avell(session))
    all_offers.extend(fetch_benchpromos(session, max_pages=5))

    deduped = deduplicate_offers(all_offers)
    hist = load_history()
    enriched = score_and_enrich(deduped, hist, run_ts)

    dur = time.time() - t0
    save_history(hist, enriched, run_ts, dur)
    generate_reports(enriched, hist, run_ts)
    update_excel(enriched, run_ts)

    in_stock = [o for o in enriched if o.in_stock and o.price_pix]
    top = sorted(in_stock, key=lambda o: (-o.score, o.effective_16gb or 999999))[:5]
    log.info("Concluido em %.1fs | Em estoque: %d | Top 5 agora:", dur, len(in_stock))
    for o in top:
        log.info(
            "  [Score %d | %s] %s | %s | Pix %s (Efetivo %s) | %s %s",
            o.score, o.verdict, o.gpu, o.title[:48],
            fmt_brl(o.price_pix), fmt_brl(o.effective_16gb),
            o.store_name, o.coupon_info
        )

    trigger_github_pages_deploy()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
