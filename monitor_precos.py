#!/usr/bin/env python3
"""
Monitor de Precos Black Friday v2 — Notebooks 8 GB VRAM no Brasil
9 fontes publicas coletadas em paralelo (HTTP limpo, sem bypass):
  1. Que Notebook Comprar (API REST WP — multi-lojas, cashback, parcelado, slots RAM)
  2. Avell Oficial (/notebooks/gamer e /notebooks/ion)
  3. BenchPromos (/notebooks paginas 1..8)
  4. Acer Store Oficial (VTEX Catalog API)
  5. Loja Oficial ASUS Brasil (Busca SSR)
  6. NAVE Oficial (Shopify products.json)
  7. Pelando (SSR — Radar Comunitario + sync local->GitHub Pages)
  8. Boletando (WP REST API — Curadoria de Ofertas e Cupons)
  9. Forum Adrenaline — FOR SALE! (Feed RSS 2.0 oficial)
"""

from __future__ import annotations

import base64
from concurrent.futures import ThreadPoolExecutor, as_completed
import csv
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
import hashlib
import html
import json
import logging
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote, urljoin
import zlib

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
TARGET_GPUS = [
    "RTX 5060", "RTX 5050", "RTX 4060", "RTX 4070", "RTX 5070",
    "RX 7600S", "RX 7700S", "RX 7600M XT",
]
QNC_QUERIES = ["RTX 5060", "RTX 5050", "RTX 4060", "RTX 4070", "RTX 5070", "RTX5060", "RTX5050", "RTX4060"]

DEAL_THRESHOLDS = {
    # gpu: (bom_fullpower, imperdivel_fullpower, bom_baixo_tgp, imperdivel_baixo_tgp)
    "RTX 5060": (7800, 7200, 7000, 6500),
    "RTX 5050": (6500, 6000, 5600, 5200),
    "RTX 4060": (6400, 5800, 5500, 5000),
    "RTX 4070": (8600, 7900, 7800, 7200),
    "RTX 5070": (9800, 9000, 9000, 8400),
    "RX 7700S": (7200, 6500, 6500, 5900),
    "RX 7600S": (6300, 5700, 5800, 5200),
    "RX 7600M XT": (7500, 6800, 6800, 6200),
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
}

NON_LAPTOP_WORDS = [
    "placa de vídeo", "placa de video", "pc gamer", "computador", "desktop",
    "monitor ", "cadeira", "fonte ", "gabinete", "water cooler", "teclado ", "mouse ",
]
LAPTOP_HINT_WORDS = [
    "notebook", "laptop", "nitro", "predator", "helios", "tuf", "rog ", "strix",
    "zephyrus", "vivobook", "v16", "avell", "storm", "ion ", "legion", "loq",
    "ideapad", "alienware", "dell g15", "dell g16", "victus", "omen", "katana",
    "cyborg", "aero x16", "gaming a16", "galaxy book", "nave estelar", "supernova",
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("monitor_precos")
_RUNTIME_FLAGS: Dict[str, bool] = {"pelando_reachable": False}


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
    alt_stores: List[Dict[str, Any]] = field(default_factory=list)
    cashback_pct: Optional[float] = None
    net_cashback_price: Optional[float] = None
    installment_str: str = ""
    installment_total: Optional[float] = None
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
    is_new_or_dropped: bool = False
    score: int = 0
    verdict: str = ""
    flags: List[str] = field(default_factory=list)


@dataclass
class CommunityDeal:
    uid: str
    source: str          # "Pelando" | "Boletando"
    title: str
    gpu: str
    price: Optional[float]
    store_name: str
    temperature: str     # ex: "779°"
    temp_num: int
    posted_ago: str      # ex: "11 h" ou "27/11 10:15"
    age_hours: float
    coupon_hint: str
    url: str


# =============================================================================
# UTILITARIOS DE PARSING E CLASSIFICACAO
# =============================================================================
def new_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(HEADERS)
    return s


def is_laptop_title(title: str) -> bool:
    lo = title.lower()
    if any(bad in lo for bad in NON_LAPTOP_WORDS):
        # Permite "+ mouse gratis" em bundle de notebook
        if not lo.startswith("notebook") and "notebook gamer" not in lo:
            return False
    return any(good in lo for good in LAPTOP_HINT_WORDS)


def canonical_store(name: str) -> str:
    n = (name or "").strip()
    lo = n.lower()
    if "magazine" in lo or "magalu" in lo:
        return "Magalu"
    if "mercado livre" in lo or "mercadolivre" in lo:
        return "Mercado Livre"
    if "amazon" in lo:
        return "Amazon"
    if "kabum" in lo:
        return "KaBuM!"
    if "shopee" in lo:
        return "Shopee"
    if "acer" in lo:
        return "Acer"
    if "asus" in lo:
        return "ASUS"
    if "avell" in lo:
        return "Avell"
    if "lenovo" in lo:
        return "Lenovo"
    if "dell" in lo or "alienware" in lo:
        return "Dell"
    if "fast" in lo:
        return "Fast Shop"
    if "casas bahia" in lo:
        return "Casas Bahia"
    if "nave" in lo:
        return "NAVE"
    return n or "Loja"


def parse_brl(val: Any) -> Optional[float]:
    if val is None or val == "" or val is False:
        return None
    if isinstance(val, (int, float)):
        v = float(val)
        return v if 1500 <= v < 90000 else None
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
        return v if 1500 <= v < 90000 else None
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
    # Exclui variantes Ti/Super/4080/4090/5080/5090 fora de 8 GB
    for excl in ["RTX 5070 TI", "RTX 5080", "RTX 5090", "RTX 4080", "RTX 4090", "RTX 4050", "RTX 3050"]:
        excl_pat = excl.replace(" ", r"[\s_-]*")
        if re.search(rf"\b{excl_pat}\b", t):
            return None
    for g in ["RTX 5070", "RTX 5060", "RTX 5050", "RTX 4070", "RTX 4060", "RX 7600M XT", "RX 7700S", "RX 7600S"]:
        pat = g.replace(" ", r"[\s_-]*")
        if re.search(rf"\b{pat}\b", t):
            return g
    return None


def extract_sku_from_text(text: str) -> str:
    m = re.search(
        r"\b("
        r"ANV1[56]-[A-Z0-9]{2,4}-[A-Z0-9]{3,5}|"
        r"PHN16-\d{2}-[A-Z0-9]{3,5}|"
        r"FX\d{3}[A-Z]{2,3}-[A-Z0-9]{4,6}|"
        r"FA\d{3}[A-Z]{2,3}-[A-Z0-9]{4,6}|"
        r"G61[45][A-Z]{2,3}-[A-Z0-9]{4,6}|"
        r"V3607[A-Z]{2}-[A-Z0-9]{4,6}|"
        r"NP\d{3}[A-Z]{3}-[A-Z0-9]{4,6}|"
        r"GM\d[A-Z0-9]{4,6}|"
        r"83[A-Z0-9]{8}|"
        r"MN\d{6}"
        r")\b",
        text,
        re.I,
    )
    return m.group(1).upper() if m else ""


def estimate_tgp(title: str, gpu: str, adapter_w: Optional[int]) -> Tuple[Optional[int], str]:
    t = title.lower()
    if "cyborg" in t:
        return 55, "Capado 55 W (chassi fino / 1 fan)"
    if "loq-e" in t or "essential" in t or "15irx11" in t or "15iax9e" in t or "83ux" in t:
        return 65, "Capado 65 W (linha LOQ Essential)"
    if "storm 560" in t or "storm 550" in t or "storm 570" in t or "ion a70" in t or "ion a65" in t or "ion a52" in t:
        return 115, "Full Power 115 W (oficial Avell)"
    if "fa617nt" in t or "rx 7700s" in t:
        return 120, "Até 120 W SmartShift (RX 7700S)"
    if "fa617ns" in t or "rx 7600s" in t:
        return 95, "Até 95 W SmartShift (RX 7600S)"
    if "tuf" in t and ("f16" in t or "fx608" in t or "a16" in t or "fa608" in t):
        return 115, "Full Power 115 W (100+15 W)"
    if "tuf" in t and ("f15" in t or "a15" in t or "fx507" in t):
        return 140 if gpu == "RTX 4060" else 115, "Full Power TUF"
    if "rog strix" in t or "g615" in t or "g614" in t:
        return 115 if "50" in gpu else 140, "Full Power ROG Boost"
    if "legion" in t:
        return 115 if "50" in gpu else 140, "Full Power Legion"
    if "predator" in t or "helios" in t or "phn16" in t:
        return 115 if "50" in gpu else 140, "Full Power Predator"
    if "loq" in t and "15irx10" in t:
        return 100, "100 W oficial (PSREF)"
    if "loq" in t and ("15irx9" in t or "15arp9" in t or "15ahp9" in t):
        return 115, "115 W (LOQ tradicional)"
    if "loq" in t:
        return 100, "Est. 100 W (confirmar se não é LOQ-e 65 W)"
    if ("v16" in t and "asus" in t) or "v3607" in t:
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
    if "estelar" in t or "gm6ix" in t or "supernova" in t or "nave" in t:
        return 115, "115 W+ (NAVE)"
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
# COLETOR 1: QUE NOTEBOOK COMPRAR (WP REST API — MULTI-LOJAS, CASHBACK, PARCELAS)
# =============================================================================
def fetch_qnc() -> List[Offer]:
    session = new_session()
    offers: List[Offer] = []
    seen_ids = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for gpu_query in QNC_QUERIES:
        page = 1
        while page <= 3:
            url = (
                "https://quenotebookcomprar.com.br/wp-json/wp/v2/notebooks"
                f"?search={quote(gpu_query)}&per_page=100&page={page}"
            )
            try:
                r = session.get(url, timeout=20)
                if r.status_code == 400:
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

                try:
                    vram_gb = int(float(acf.get("spec_gpu_memory_capacity") or 8))
                except (ValueError, TypeError):
                    vram_gb = 8
                if vram_gb != 8:
                    continue

                seen_ids.add(nid)
                title = html.unescape(it.get("title", {}).get("rendered", "")).strip()
                brand = str(acf.get("spec_laptop_manufacturer") or "").strip()
                sku = str(acf.get("spec_laptop_model") or "").strip() or extract_sku_from_text(title)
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
                screen_parts = [p for p in [
                    f'{disp_sz}"' if disp_sz else "",
                    disp_res,
                    f"{disp_hz} Hz" if disp_hz else "",
                    f"{disp_srgb}% sRGB" if disp_srgb and disp_srgb != "0" else "",
                ] if p]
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
                raw_store_s = str(raw_store or "").strip() if raw_store is not False else ""
                if raw_store_s.lower() in ("false", "none", ""):
                    in_stock = False
                    store_name = ""
                else:
                    store_name = canonical_store(raw_store_s)

                store_url = str(acf.get("sale_store_url") or it.get("link") or "").strip()
                qnc_url = str(it.get("link") or "").strip()

                # Cashback e parcelamento
                cashback_pct = None
                net_cb = None
                if str(acf.get("sale_has-cashback") or "").strip().lower() == "sim" and p_low:
                    try:
                        cbv = float(str(acf.get("sale_cashback-max-value") or "0").replace(",", "."))
                        if 0 < cbv <= 40:
                            cashback_pct = cbv
                            net_cb = round(p_low * (1.0 - cbv / 100.0), 2)
                        elif cbv > 40:
                            net_cb = round(p_low - cbv, 2)
                    except ValueError:
                        pass

                inst_str = ""
                inst_tot = None
                try:
                    iqty = int(float(acf.get("sale_installments-qty") or 0))
                    ival = float(str(acf.get("sale_installments-value") or 0).replace(",", "."))
                    itot = float(str(acf.get("sale_installments-total-price") or 0).replace(",", "."))
                    if iqty >= 2 and ival >= 150:
                        calc_tot = itot if (p_low and itot >= p_low * 0.75) else (iqty * ival)
                        if calc_tot < 90000:
                            inst_tot = round(calc_tot, 2)
                            inst_str = f"{iqty}x R$ {ival:,.0f}".replace(",", ".") + f" ({fmt_brl(inst_tot)})"
                except (ValueError, TypeError):
                    pass

                # Historico do QNC
                hist_min = None
                hist_avg = None
                raw_hist = acf.get("sale_price_history")
                if isinstance(raw_hist, str) and raw_hist.startswith("["):
                    try:
                        pts = [float(p["y"]) for p in json.loads(raw_hist) if p.get("y") is not None and 1500 <= float(p["y"]) < 90000]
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

                # Multi-lojas estruturadas (sale_price_allstores)
                alt_stores: List[Dict[str, Any]] = []
                all_stores_txt: List[str] = []
                raw_all = acf.get("sale_price_allstores")
                if isinstance(raw_all, str) and raw_all.startswith("{"):
                    try:
                        stores_obj = json.loads(raw_all).get("stores", [])
                        for st in stores_obj:
                            sp = parse_brl(st.get("lowest_price"))
                            sn_raw = str(st.get("store_name") or "").strip()
                            surl = str(st.get("store_url") or "").strip()
                            sc = str(st.get("coupon_code") or "").strip() if str(st.get("has_coupon", "")).lower() == "sim" else ""
                            if sp and sn_raw:
                                sn = canonical_store(sn_raw)
                                alt_stores.append({"store": sn, "price": sp, "url": surl, "coupon": sc})
                        alt_stores.sort(key=lambda x: x["price"])
                        for entry in alt_stores[:4]:
                            lbl = f"{entry['store']}: {fmt_brl(entry['price'])}" + (f" ({entry['coupon']})" if entry["coupon"] else "")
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
                        alt_stores=alt_stores,
                        cashback_pct=cashback_pct,
                        net_cashback_price=net_cb,
                        installment_str=inst_str,
                        installment_total=inst_tot,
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

    log.info("QNC: %d notebooks 8 GB VRAM coletados (%d em estoque).", len(offers), sum(o.in_stock for o in offers))
    return offers


# =============================================================================
# COLETOR 2: AVELL OFICIAL (/notebooks/gamer e /notebooks/ion)
# =============================================================================
def fetch_avell() -> List[Offer]:
    session = new_session()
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
                    ram_gb=8,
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
                    store_name="Avell",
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
# COLETOR 3: BENCHPROMOS (/notebooks paginas 1..8)
# =============================================================================
def fetch_benchpromos(max_pages: int = 8) -> List[Offer]:
    session = new_session()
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

        page_hits = 0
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
            page_hits += 1
            p_pix = min(prices)

            m_store = re.search(r"Menor\s+preço\s+via\s+([A-Za-zÀ-ÿ0-9 !]+?)(?:\s+R\$|$)", txt, re.I)
            store_name = canonical_store(m_store.group(1).strip()) if m_store else "BenchPromos"

            clean = re.sub(r"^(?:EM\s+PROMOÇÃO|TESTADO\s+NO\s+CANAL|\s)+", "", txt, flags=re.I)
            clean = re.split(r"Menor\s+preço|TESTADO\s+NO\s+CANAL", clean, maxsplit=1, flags=re.I)[0].strip()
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
            for b in ["Acer", "ASUS", "Avell", "Lenovo", "Dell", "Alienware", "Gigabyte", "MSI", "Samsung", "HP", "Predator", "NAVE"]:
                if b.lower() in clean.lower():
                    brand = "Acer" if b == "Predator" else ("Dell" if b == "Alienware" else b)
                    break

            tgp_w, tgp_note = estimate_tgp(clean, gpu, None)
            is_promo = "EM PROMOÇÃO" in txt.upper()
            vram_type = "GDDR7" if "50" in gpu else "GDDR6"
            extracted_sku = extract_sku_from_text(clean)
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
        if page >= 4 and page_hits == 0:
            break

    log.info("BenchPromos: %d notebooks 8 GB VRAM coletados.", len(offers))
    return offers


# =============================================================================
# COLETOR 4: ACER STORE OFICIAL (VTEX PUBLIC API)
# =============================================================================
def fetch_acer_vtex() -> List[Offer]:
    session = new_session()
    offers: List[Offer] = []
    seen = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for q in ["RTX 5060", "RTX 5050", "RTX 4060", "RTX 5070", "RTX 4070"]:
        url = f"https://br-store.acer.com/api/catalog_system/pub/products/search/?ft={quote(q)}&_from=0&_to=24"
        try:
            r = session.get(url, timeout=15)
            if r.status_code not in (200, 206):
                continue
            products = r.json()
        except Exception as e:
            log.warning("Acer VTEX erro em '%s': %s", q, e)
            continue

        for p in products:
            pid = str(p.get("productId") or "")
            if not pid or pid in seen:
                continue
            items = p.get("items") or []
            if not items:
                continue
            pname = str(items[0].get("name") or p.get("productTitle") or p.get("productName") or "").strip()
            link = str(p.get("link") or "").strip()
            gpu_spec = " ".join(p.get("Gráfico") or [])
            blob = f"{pname} {gpu_spec} {link}"
            if not is_laptop_title(blob):
                continue
            gpu = normalize_gpu(blob)
            if not gpu or gpu not in TARGET_GPUS:
                continue

            comm = ((items[0].get("sellers") or [{}])[0]).get("commertialOffer") or {}
            avail_qty = int(comm.get("AvailableQuantity") or 0)
            raw_price = parse_brl(comm.get("Price"))
            if avail_qty <= 0 or raw_price is None:
                continue
            seen.add(pid)

            # Na Acer Store BR o Pix padrao tem 12-15% de desconto sobre o preco parcelado VTEX
            pix_est = round(raw_price * 0.85, 2)
            sku = extract_sku_from_text(blob) or str(p.get("productReference") or "").strip()
            m_ram = re.search(r"[-_ ](\d{1,2})gb", link.lower())
            ram_gb = int(m_ram.group(1)) if m_ram and int(m_ram.group(1)) in (8, 16, 24, 32, 64) else None
            os_name = "Linux" if any(x in link.lower() for x in ["linux", "agpos", "gutta"]) else "Windows 11"
            tgp_w, tgp_note = estimate_tgp(blob, gpu, None)

            offers.append(
                Offer(
                    uid=f"acer_{pid}",
                    source="Acer Store API",
                    brand="Acer",
                    title=f"{pname} ({sku})" if sku and sku not in pname else pname,
                    sku=sku,
                    gpu=gpu,
                    vram_gb=8,
                    vram_type="GDDR7" if "50" in gpu else "GDDR6",
                    cpu="",
                    ram_gb=ram_gb,
                    ram_soldered=False,
                    ssd_gb=512,
                    screen="",
                    os_name=os_name,
                    tgp_w=tgp_w,
                    tgp_note=tgp_note,
                    adapter_w=None,
                    in_stock=True,
                    price_pix=pix_est,
                    price_no_coupon=raw_price,
                    coupon_code="BLACKACER12",
                    coupon_info="Testar BLACKACER12 / ACERBF",
                    store_name="Acer",
                    url=link,
                    updated_at=now_str,
                )
            )

    log.info("Acer VTEX API: %d notebooks em estoque coletados.", len(offers))
    return offers


# =============================================================================
# COLETOR 5: LOJA OFICIAL ASUS BRASIL (SSR SEARCH)
# =============================================================================
def fetch_asus_store() -> List[Offer]:
    session = new_session()
    offers: List[Offer] = []
    seen = set()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    for q in ["RTX 5060", "RTX 5050", "RTX 4060", "RTX 5070"]:
        url = f"https://br.store.asus.com/catalogsearch/result/?q={quote(q)}"
        try:
            r = session.get(url, timeout=15)
            if not r.ok:
                continue
            soup = BeautifulSoup(r.text, "lxml")
        except Exception as e:
            log.warning("ASUS Store erro em '%s': %s", q, e)
            continue

        for li in soup.select("li.product-item, div.product-item-info"):
            a = li.select_one("a.product-item-link")
            if not a:
                continue
            href = (a.get("href") or "").strip()
            if not href or href in seen:
                continue
            title = " ".join(a.get_text(" ", strip=True).split())
            blob = f"{title} {href}"
            if not is_laptop_title(blob):
                continue
            gpu = normalize_gpu(blob)
            if not gpu or gpu not in TARGET_GPUS:
                continue
            txt = " ".join(li.get_text(" ", strip=True).split())
            if "esgotado" in txt.lower() or "indispon" in txt.lower():
                continue
            prices = [parse_brl(p) for p in re.findall(r"R\$\s*[\d\.]+,\d{2}", txt)]
            prices = [p for p in prices if p is not None and p >= 3500]
            if not prices:
                continue
            seen.add(href)
            p_pix = min(prices)

            sku = extract_sku_from_text(href.replace(".html", "").upper()) or extract_sku_from_text(title)
            m_ram = re.search(r"\b(8|16|24|32|64)\s*GB\b", title, re.I)
            ram_gb = int(m_ram.group(1)) if m_ram else None
            os_name = "Linux" if ("keepos" in blob.lower() or "linux" in blob.lower()) else "Windows 11"
            tgp_w, tgp_note = estimate_tgp(blob, gpu, None)

            offers.append(
                Offer(
                    uid=f"asus_{hashlib.md5(href.encode()).hexdigest()[:12]}",
                    source="Loja ASUS BR",
                    brand="ASUS",
                    title=f"{title} ({sku})" if sku and sku not in title else title,
                    sku=sku,
                    gpu=gpu,
                    vram_gb=8,
                    vram_type="GDDR7" if "50" in gpu else "GDDR6",
                    cpu="",
                    ram_gb=ram_gb,
                    ram_soldered=False,
                    ssd_gb=512,
                    screen="",
                    os_name=os_name,
                    tgp_w=tgp_w,
                    tgp_note=tgp_note,
                    adapter_w=None,
                    in_stock=True,
                    price_pix=p_pix,
                    price_no_coupon=max(prices),
                    coupon_code="A5US",
                    coupon_info="Testar A5US (-5%)",
                    store_name="ASUS",
                    url=href,
                    updated_at=now_str,
                )
            )

    log.info("Loja ASUS BR: %d notebooks em estoque coletados.", len(offers))
    return offers


# =============================================================================
# COLETOR 6: NAVE OFICIAL (SHOPIFY products.json)
# =============================================================================
def fetch_nave_shopify() -> List[Offer]:
    session = new_session()
    offers: List[Offer] = []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    try:
        r = session.get("https://navegamer.com.br/products.json?limit=50", timeout=15)
        r.raise_for_status()
        products = r.json().get("products", [])
    except Exception as e:
        log.warning("NAVE Shopify erro: %s", e)
        return offers

    for p in products:
        title = str(p.get("title") or "").strip()
        handle = str(p.get("handle") or "").strip()
        if "notebook" not in title.lower():
            continue
        gpu = normalize_gpu(f"{title} {handle}")
        if not gpu or gpu not in TARGET_GPUS:
            continue
        variants = [v for v in (p.get("variants") or []) if v.get("available")]
        if not variants:
            continue
        prices = [parse_brl(v.get("price")) for v in variants]
        prices = [pr for pr in prices if pr is not None]
        if not prices:
            continue
        p_pix = min(prices)
        sku = extract_sku_from_text(f"{title} {handle}")
        tgp_w, tgp_note = estimate_tgp(title, gpu, None)

        offers.append(
            Offer(
                uid=f"nave_{p.get('id')}",
                source="NAVE Oficial",
                brand="NAVE",
                title=title,
                sku=sku,
                gpu=gpu,
                vram_gb=8,
                vram_type="GDDR7" if "50" in gpu else "GDDR6",
                cpu="Intel Core HX" if "hx" in title.lower() else "",
                ram_gb=16,
                ram_soldered=False,
                ssd_gb=512,
                screen='16" QHD+ 240 Hz' if "240hz" in title.lower() else "",
                os_name="Windows 11 / Linux",
                tgp_w=tgp_w,
                tgp_note=tgp_note,
                adapter_w=None,
                in_stock=True,
                price_pix=p_pix,
                price_no_coupon=p_pix,
                coupon_code="",
                coupon_info="",
                store_name="NAVE",
                url=f"https://navegamer.com.br/products/{handle}",
                updated_at=now_str,
            )
        )

    log.info("NAVE Oficial: %d notebooks 8 GB VRAM coletados.", len(offers))
    return offers


# =============================================================================
# COLETOR 7 & 8: RADAR DA COMUNIDADE (PELANDO + BOLETANDO)
# =============================================================================
def _parse_pelando_age_hours(age_str: str) -> float:
    s = age_str.lower().strip()
    m = re.search(r"(\d+)", s)
    n = int(m.group(1)) if m else 99
    if "seg" in s or "agora" in s:
        return 0.05
    if "min" in s:
        return n / 60.0
    if "h" in s:
        return float(n)
    if "dia" in s:
        return n * 24.0
    return 999.0


def fetch_pelando() -> List[CommunityDeal]:
    session = new_session()
    deals: List[CommunityDeal] = []
    seen = set()
    cards_seen = 0

    queries = [
        "notebook rtx 5060",
        "notebook rtx 5050",
        "notebook rtx 4060",
        "notebook rtx 4070",
        "notebook rtx 5070",
        "notebook rx 7600",
        "notebook rx 7700",
    ]
    for q in queries:
        url = f"https://www.pelando.com.br/busca/{quote(q)}"
        try:
            r = session.get(url, timeout=14)
            if not r.ok:
                continue
            raw_html = r.content.decode("utf-8", errors="ignore")
            soup = BeautifulSoup(raw_html, "lxml")
        except Exception as e:
            log.warning("Pelando erro em '%s': %s", q, e)
            continue

        cards = soup.select("div[class*='_deal-card_']")
        cards_seen += len(cards)
        for card in cards:
            d_links = card.select("a[href*='/d/']")
            if not d_links:
                continue
            best_a = max(d_links, key=lambda el: len(el.get_text(" ", strip=True)))
            href = urljoin("https://www.pelando.com.br", best_a.get("href") or d_links[0].get("href", ""))
            if href in seen:
                continue
            parts = [p.strip() for p in card.get_text("\n", strip=True).splitlines() if p.strip()]
            joined = " | ".join(parts)
            if re.search(r"\b(expirada|encerrada|esgotad[ao])\b", joined, re.I):
                continue

            title = best_a.get_text(" ", strip=True)
            if len(title) < 10 and parts:
                title = parts[0]
            if not is_laptop_title(title):
                continue
            gpu = normalize_gpu(title)
            if not gpu:
                continue

            # Idade (ex: "11 h", "35 min", "2 dias")
            m_age = re.search(r"\b(\d+\s*(?:min(?:uto)?s?|h(?:ora)?s?|dias?))\b", joined, re.I)
            age_str = m_age.group(1) if m_age else "recente"
            age_h = _parse_pelando_age_hours(age_str)
            if age_h > 96:  # apenas ultimos 4 dias
                continue

            # Preco apos "R$"
            m_price = re.search(r"R\$\s*\|?\s*([\d\.]+(?:,\d{2})?)", joined)
            price = parse_brl(m_price.group(1)) if m_price else None
            if price is None:
                continue

            # Loja apos "Vendido por"
            m_store = re.search(r"Vendido\s+por\s*\|?\s*([^|]+)", joined, re.I)
            store = canonical_store(m_store.group(1).strip()) if m_store else "Pelando"

            # Temperatura (ex: "779°")
            m_temp = re.search(r"(-?\d+)\s*°", joined)
            temp_num = int(m_temp.group(1)) if m_temp else 0
            temp_str = f"{temp_num}°" if m_temp else "—"
            if temp_num < -20:
                continue

            seen.add(href)
            deals.append(
                CommunityDeal(
                    uid=f"pel_{hashlib.md5(href.encode()).hexdigest()[:12]}",
                    source="Pelando",
                    title=title[:145],
                    gpu=gpu,
                    price=price,
                    store_name=store,
                    temperature=temp_str,
                    temp_num=temp_num,
                    posted_ago=age_str,
                    age_hours=age_h,
                    coupon_hint="Ver cupom/instruções no card Pelando",
                    url=href,
                )
            )

    _RUNTIME_FLAGS["pelando_reachable"] = cards_seen > 0
    log.info("Pelando: %d ofertas ativas recentes coletadas (cards lidos=%d).", len(deals), cards_seen)
    return deals


def fetch_adrenaline_forsale() -> List[CommunityDeal]:
    """Monitora o feed RSS 2.0 oficial da secao FOR SALE! do Forum Adrenaline."""
    session = new_session()
    deals: List[CommunityDeal] = []
    url = "https://forum.adrenaline.com.br/forums/for-sale.221/index.rss"
    try:
        r = session.get(url, timeout=14)
        if not r.ok:
            log.warning("Adrenaline FOR SALE RSS status %d", r.status_code)
            return deals
        soup = BeautifulSoup(r.content, "xml")
    except Exception as e:
        log.warning("Adrenaline FOR SALE RSS erro: %s", e)
        return deals

    items = soup.find_all("item")
    now_utc = datetime.now(timezone.utc)
    for it in items:
        title_el = it.find("title")
        link_el = it.find("link")
        if not title_el or not link_el:
            continue
        title = html.unescape(title_el.get_text(" ", strip=True)).strip()
        href = link_el.get_text(strip=True)
        if not title or not href:
            continue
        if re.search(r"\[(encerrad[ao]|expirad[ao]|esgotad[ao])\]", title, re.I):
            continue
        if not is_laptop_title(title):
            continue

        enc_el = it.find("encoded") or it.find("description")
        raw_body = enc_el.get_text() if enc_el else ""
        body_txt = " ".join(BeautifulSoup(raw_body, "lxml").get_text(" ", strip=True).split()) if raw_body else ""

        gpu = normalize_gpu(f"{title} {body_txt[:500]}")
        if not gpu or gpu not in TARGET_GPUS:
            continue

        age_h = 1.0
        posted_lbl = "recente"
        pub_el = it.find("pubDate")
        if pub_el:
            try:
                dt = parsedate_to_datetime(pub_el.get_text(strip=True))
                age_h = max(0.05, (now_utc - dt.astimezone(timezone.utc)).total_seconds() / 3600.0)
                posted_lbl = dt.astimezone().strftime("%d/%m %H:%M")
            except Exception:
                pass
        if age_h > 96:
            continue

        m_st = re.match(r"^\s*\[([^\]]+)\]", title)
        store = canonical_store(m_st.group(1)) if m_st else "Adrenaline"

        prices_t = [parse_brl(x) for x in re.findall(r"R\$\s*[\d\.]+(?:,\d{2})?", title)]
        prices_t = [x for x in prices_t if x is not None and x >= 3000]
        if not prices_t:
            m_num = re.search(r"-\s*R?\$?\s*(\d[\d\.,]{3,9})", title)
            if m_num and parse_brl(m_num.group(1)):
                prices_t = [parse_brl(m_num.group(1))]
        if not prices_t and body_txt:
            prices_b = [parse_brl(x) for x in re.findall(r"R\$\s*[\d\.]+(?:,\d{2})?", body_txt[:800])]
            prices_t = [x for x in prices_b if x is not None and x >= 3000]
        price = min(prices_t) if prices_t else None

        comm_nums = [int(c.get_text(strip=True)) for c in it.find_all("comments") if c.get_text(strip=True).isdigit()]
        n_rep = comm_nums[0] if comm_nums else 0
        temp_str = f"FOR SALE! ({n_rep} resp.)" if n_rep > 0 else "FOR SALE!"
        temp_num = 220 + min(n_rep * 15, 300)

        m_cp = re.search(r"(?:cupom|código)[:\s]+([A-Z0-9_-]{4,20})", f"{title} {body_txt[:600]}", re.I)
        cp_hint = f"Cupom: {m_cp.group(1)}" if m_cp else "Tópico FOR SALE! Adrenaline"

        deals.append(
            CommunityDeal(
                uid=f"adr_{hashlib.md5(href.encode()).hexdigest()[:12]}",
                source="Adrenaline FOR SALE",
                title=title[:145],
                gpu=gpu,
                price=price,
                store_name=store,
                temperature=temp_str,
                temp_num=temp_num,
                posted_ago=posted_lbl,
                age_hours=round(age_h, 2),
                coupon_hint=cp_hint,
                url=href,
            )
        )

    log.info("Adrenaline FOR SALE!: %d topicos de notebooks 8 GB VRAM nos %d mais recentes.", len(deals), len(items))
    return deals


def merge_and_cache_community_deals(
    live_comm: List[CommunityDeal], hist: Dict[str, Any], run_ts: str
) -> List[CommunityDeal]:
    """Mescla ofertas comunitarias ao vivo + sync do PC local + cache recente p/ GitHub Pages."""
    injected: List[CommunityDeal] = []
    remote_pelando_ok = False
    b64_env = os.environ.get("LOCAL_COMMUNITY_B64", "").strip()
    if b64_env:
        try:
            raw_bytes = zlib.decompress(base64.b64decode(b64_env))
            payload = json.loads(raw_bytes.decode("utf-8"))
            remote_pelando_ok = bool(payload.get("pelando_ok"))
            for item in payload.get("deals", []):
                if isinstance(item, dict) and item.get("url") and item.get("title"):
                    injected.append(CommunityDeal(**item))
            log.info(
                "Sync local->Pages recebido: %d ofertas comunitarias (pelando_ok=%s).",
                len(injected),
                remote_pelando_ok,
            )
        except Exception as e:
            log.warning("Falha ao decodificar LOCAL_COMMUNITY_B64: %s", e)

    fresh_by_url: Dict[str, CommunityDeal] = {}
    for d in injected + live_comm:
        if d.url:
            fresh_by_url[d.url] = d

    pelando_authoritative = _RUNTIME_FLAGS.get("pelando_reachable", False) or remote_pelando_ok
    fresh_pelando_urls = {d.url for d in fresh_by_url.values() if d.source == "Pelando"}

    comm_cache: Dict[str, Dict[str, Any]] = hist.setdefault("community_recent", {})
    for url, d in fresh_by_url.items():
        comm_cache[url] = {"deal": asdict(d), "cached_at": run_ts}

    now_dt = datetime.strptime(run_ts, "%Y-%m-%d %H:%M")
    merged: List[CommunityDeal] = []
    new_cache: Dict[str, Dict[str, Any]] = {}

    for url, entry in comm_cache.items():
        d_dict = entry.get("deal")
        if not isinstance(d_dict, dict):
            continue
        src = str(d_dict.get("source") or "")
        cached_at_str = str(entry.get("cached_at") or run_ts)
        try:
            cached_dt = datetime.strptime(cached_at_str, "%Y-%m-%d %H:%M")
            since_h = max(0.0, (now_dt - cached_dt).total_seconds() / 3600.0)
        except Exception:
            since_h = 0.0

        # Se Pelando foi lido por IP brasileiro nesta rodada, expira na hora o que saiu do ar
        if src == "Pelando":
            if pelando_authoritative and url not in fresh_pelando_urls:
                continue
            max_ttl_h = 12.0
        elif src == "Adrenaline FOR SALE":
            # Mantem por 36h para nao perder topicos postados na madrugada apos novos topicos no RSS
            max_ttl_h = 36.0
        else:
            max_ttl_h = 3.0

        base_age = float(d_dict.get("age_hours") or 1.0)
        eff_age = round(base_age + since_h, 2)
        if since_h > max_ttl_h or eff_age > 96.0:
            continue

        d_copy = dict(d_dict)
        d_copy["age_hours"] = eff_age
        try:
            merged.append(CommunityDeal(**d_copy))
            new_cache[url] = entry
        except Exception:
            continue

    hist["community_recent"] = new_cache
    return merged


def fetch_boletando(cache: Dict[str, Any]) -> List[CommunityDeal]:
    session = new_session()
    deals: List[CommunityDeal] = []
    seen = set()
    cutoff = datetime.now() - timedelta(days=4)

    for q in ["notebook RTX 5060", "notebook RTX 5050", "notebook RTX 4060", "notebook RTX 5070"]:
        url = f"https://boletando.com/wp-json/wp/v2/posts?search={quote(q)}&per_page=8"
        try:
            r = session.get(url, timeout=14)
            if not r.ok:
                continue
            posts = r.json()
        except Exception as e:
            log.warning("Boletando erro em '%s': %s", q, e)
            continue

        for it in posts:
            pid = str(it.get("id") or "")
            if not pid or pid in seen:
                continue
            classes = " ".join(it.get("class_list") or []).lower()
            if "encerrad" in classes or "expirad" in classes:
                continue
            dt_str = str(it.get("date") or "")
            try:
                dt = datetime.fromisoformat(dt_str)
                if dt < cutoff:
                    continue
                age_h = max(0.1, (datetime.now() - dt).total_seconds() / 3600.0)
                posted_lbl = dt.strftime("%d/%m %H:%M")
            except Exception:
                age_h = 24.0
                posted_lbl = dt_str[:16]

            title = html.unescape(it.get("title", {}).get("rendered", "")).strip()
            if not is_laptop_title(title):
                continue
            gpu = normalize_gpu(title)
            if not gpu:
                continue
            link = str(it.get("link") or "").strip()
            if not link:
                continue
            seen.add(pid)

            # Usa cache leve para evitar refetch do HTML do mesmo post a cada 30 min
            cached = cache.get(pid)
            if cached is None:
                try:
                    rp = session.get(link, timeout=10)
                    raw_p = rp.text
                    is_closed = bool(re.search(r"oferta\s+encerrada|promoção\s+encerrada|esgotad[ao]", raw_p[:25000], re.I))
                    found_prices = [parse_brl(x) for x in re.findall(r"R\$\s*[\d\.]+(?:,\d{2})?", raw_p)]
                    found_prices = [x for x in found_prices if x is not None and x >= 3500]
                    p_val = min(found_prices) if found_prices else None
                    m_cp = re.search(r"(?:cupom|código)[:\s]+([A-Z0-9_-]{4,18})", raw_p, re.I)
                    cp_val = m_cp.group(1) if m_cp and m_cp.group(1).lower() not in ("encerrado", "aqui", "link") else ""
                    cached = {"closed": is_closed, "price": p_val, "coupon": cp_val}
                    cache[pid] = cached
                except Exception:
                    continue

            if cached.get("closed") or not cached.get("price"):
                continue

            deals.append(
                CommunityDeal(
                    uid=f"bol_{pid}",
                    source="Boletando",
                    title=title[:145],
                    gpu=gpu,
                    price=float(cached["price"]),
                    store_name="Boletando",
                    temperature="Curadoria",
                    temp_num=150,
                    posted_ago=posted_lbl,
                    age_hours=age_h,
                    coupon_hint=f"Cupom: {cached['coupon']}" if cached.get("coupon") else "",
                    url=link,
                )
            )

    log.info("Boletando: %d ofertas ativas recentes coletadas.", len(deals))
    return deals


# =============================================================================
# AVALIACAO DE PROMOCOES + MERGE COM HISTORICO
# =============================================================================
def load_history() -> Dict[str, Any]:
    if HISTORY_JSON.exists():
        try:
            return json.loads(HISTORY_JSON.read_text(encoding="utf-8"))
        except Exception as e:
            log.warning("Erro ao ler historico anterior: %s", e)
    return {"runs": [], "items": {}, "boletando_cache": {}, "notified": {}}


def deduplicate_offers(offers: List[Offer]) -> List[Offer]:
    """Deduplica ofertas entre todas as 6 fontes de catalogo mantendo ficha rica e menor preco."""
    by_key: Dict[str, Offer] = {}
    for o in offers:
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

        prefer_o = (o.source == "QueNotebookComprar" and cur.source != "QueNotebookComprar")
        primary, secondary = (o, cur) if prefer_o else (cur, o)

        # Registra a fonte secundaria como opcao de loja alternativa se tiver preco valido
        if secondary.in_stock and secondary.price_pix is not None:
            existing_stores = {s["store"] for s in primary.alt_stores}
            if secondary.store_name and secondary.store_name not in existing_stores:
                primary.alt_stores.append({
                    "store": secondary.store_name,
                    "price": secondary.price_pix,
                    "url": secondary.url,
                    "coupon": secondary.coupon_code,
                })
                primary.alt_stores.sort(key=lambda x: x["price"])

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


def score_and_enrich(offers: List[Offer], hist: Dict[str, Any], run_ts: str) -> List[Offer]:
    hist_items = hist.setdefault("items", {})
    has_prior_runs = len(hist.get("runs", [])) >= 1
    now_dt = datetime.now()

    for o in offers:
        base_price = o.net_cashback_price if (o.net_cashback_price and o.price_pix and o.net_cashback_price < o.price_pix) else o.price_pix
        if base_price is not None:
            upg = UPGRADE_8GB_DDR5_COST if (o.ram_gb is not None and o.ram_gb < 16 and not o.ram_soldered) else 0.0
            o.effective_16gb = round(base_price + upg, 2)
        else:
            o.effective_16gb = None

        rec = hist_items.get(o.uid)
        is_brand_new = False
        if rec is None:
            is_brand_new = has_prior_runs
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
                o.is_new_or_dropped = True
            elif rec.get("first_price") is not None and o.price_pix < rec["first_price"] - 1:
                o.overnight_delta = round(o.price_pix - rec["first_price"], 2)
            # Se entrou no sistema nas ultimas 2 horas (apos a 1a rodada)
            try:
                fs_dt = datetime.strptime(rec.get("first_seen", run_ts), "%Y-%m-%d %H:%M")
                if is_brand_new or (has_prior_runs and (now_dt - fs_dt).total_seconds() <= 7200 and rec.get("first_seen") != hist["runs"][0]["ts"]):
                    o.is_new_or_dropped = True
            except Exception:
                pass

            rec["last_price"] = o.price_pix
            rec["last_seen"] = run_ts
            rec["title"] = o.title
            rec["history"].append({"ts": run_ts, "price": o.price_pix, "store": o.store_name, "coupon": o.coupon_code})
            rec["history"] = rec["history"][-96:]
        o.overnight_min = rec.get("min_price")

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

        if o.is_new_or_dropped:
            flags.append("🆕 NOVO / CAIU AGORA")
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
        if o.cashback_pct and o.net_cashback_price:
            flags.append(f"CASHBACK {o.cashback_pct:g}% (Líq. {fmt_brl(o.net_cashback_price)})")
            score += 4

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
            flags.append(f"CAIU {fmt_brl(abs(o.overnight_delta))}")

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


# =============================================================================
# ALERTAS OPCIONAIS (TELEGRAM / DISCORD WEBHOOK)
# =============================================================================
def get_price_tier(price: Optional[float]) -> Tuple[int, str, str]:
    """Categoriza em faixas de R$ 1.000: Ofertas -6000, -7000, -8000, -9000 e assim por diante."""
    if price is None or price <= 0:
        return (999999, "Sem preço", "")
    if price <= 6000:
        return (6000, "Ofertas -6000", "até R$ 6.000")
    ceil_k = int(math.ceil(price / 1000.0)) * 1000
    return (ceil_k, f"Ofertas -{ceil_k}", f"{fmt_brl(ceil_k - 999)} a {fmt_brl(ceil_k)}")


def _format_offer_tg_html(o: Offer, prev_notified: Optional[float] = None) -> str:
    ram_txt = f"{o.ram_gb} GB RAM" if o.ram_gb else "RAM n/d"
    if (o.ram_free_slots or 0) >= 1:
        slot_lbl = "1 slot livre" if o.ram_free_slots == 1 else f"{o.ram_free_slots} slots livres"
        ram_txt = f"{ram_txt} ({slot_lbl})"
    tgp_txt = f"{o.tgp_w} W Full Power" if (o.tgp_w and o.tgp_w >= 100) else (f"{o.tgp_w} W" if o.tgp_w else "TGP n/d")

    price_line = f"💰 <b>{fmt_brl(o.price_pix)}</b> no Pix"
    if o.net_cashback_price and o.cashback_pct:
        price_line += f" • Líq. c/ {o.cashback_pct:g}% CB: <b>{fmt_brl(o.net_cashback_price)}</b>"
    elif o.ram_gb and o.ram_gb < 16 and o.effective_16gb:
        price_line += f" <i>(c/ +8GB: {fmt_brl(o.effective_16gb)})</i>"

    drops: List[str] = []
    if prev_notified and o.price_pix and prev_notified > o.price_pix + 1:
        d_val = prev_notified - o.price_pix
        d_pct = (d_val / prev_notified) * 100.0
        drops.append(f"Caiu <b>{fmt_brl(d_val)} (-{d_pct:.1f}%)</b> desde último aviso ({fmt_brl(prev_notified)})")
    elif o.overnight_delta is not None and o.overnight_delta < -5 and o.price_pix:
        d_val = abs(o.overnight_delta)
        old_p = o.price_pix + d_val
        d_pct = (d_val / old_p) * 100.0
        drops.append(f"Caiu <b>{fmt_brl(d_val)} (-{d_pct:.1f}%)</b> no monitor (era {fmt_brl(old_p)})")

    if o.hist_avg and o.price_pix and o.hist_avg > o.price_pix + 30:
        d_avg = o.hist_avg - o.price_pix
        p_avg = abs(o.qnc_diff_pct) if (o.qnc_diff_pct is not None and o.qnc_diff_pct < 0) else ((d_avg / o.hist_avg) * 100.0)
        drops.append(f"<b>-{fmt_brl(d_avg)} (-{p_avg:.1f}%)</b> vs média 120d ({fmt_brl(o.hist_avg)})")
    elif not drops and o.price_no_coupon and o.price_pix and o.price_no_coupon > o.price_pix + 30:
        d_cp = o.price_no_coupon - o.price_pix
        p_cp = (d_cp / o.price_no_coupon) * 100.0
        drops.append(f"<b>-{fmt_brl(d_cp)} (-{p_cp:.1f}%)</b> s/ preço cheio ({fmt_brl(o.price_no_coupon)})")

    if not drops and o.price_pix:
        th = DEAL_THRESHOLDS.get(o.gpu)
        ref_p = (th[0] if (o.tgp_w or 0) >= 100 else th[2]) if th else None
        if ref_p and ref_p > o.price_pix:
            drops.append(f"<b>-{fmt_brl(ref_p - o.price_pix)}</b> abaixo da meta BF ({fmt_brl(ref_p)})")

    if o.hist_min and o.price_pix and o.price_pix <= o.hist_min * 1.01:
        drops.append("🏆 <b>Menor histórico</b>")

    card = [
        f"💻 <b>{html.escape(o.title)}</b>",
        f"🎮 <b>{html.escape(o.gpu)}</b> • {html.escape(ram_txt)} • {html.escape(tgp_txt)}",
        price_line,
    ]
    if drops:
        card.append("📉 " + " • ".join(drops))
    if o.coupon_code:
        extra_cp = o.coupon_info.replace(o.coupon_code, "").strip()
        extra_s = f" {html.escape(extra_cp)}" if extra_cp else ""
        card.append(f"🎟 Cupom: <code>{html.escape(o.coupon_code)}</code>{extra_s}")
    elif o.coupon_info:
        card.append(f"🎟 Cupom: <b>{html.escape(o.coupon_info)}</b>")

    safe_url = html.escape(o.url, quote=True)
    card.append(f'🏪 <b>{html.escape(o.store_name)}</b> — <a href="{safe_url}">Abrir oferta ↗</a>')
    return "\n".join(card)


def _format_comm_tg_html(d: CommunityDeal) -> str:
    card = [
        f"🗣️ <b>{html.escape(d.title)}</b>",
        f"🎮 <b>{html.escape(d.gpu)}</b> • {html.escape(d.source)} ({html.escape(d.temperature)})",
        f"💰 <b>{fmt_brl(d.price)}</b> na <b>{html.escape(d.store_name)}</b>",
    ]
    th = DEAL_THRESHOLDS.get(d.gpu)
    if th and d.price and th[0] > d.price + 30:
        diff_ref = th[0] - d.price
        card.append(f"📉 <b>-{fmt_brl(diff_ref)}</b> abaixo da referência {html.escape(d.gpu)} ({fmt_brl(th[0])})")
    if d.coupon_hint and "cupom:" in d.coupon_hint.lower():
        card.append(f"🎟 {html.escape(d.coupon_hint)}")
    safe_url = html.escape(d.url, quote=True)
    card.append(f'🔗 <a href="{safe_url}">Ver postagem no {html.escape(d.source)} ↗</a>')
    return "\n".join(card)


def send_optional_alerts(
    offers: List[Offer], comm_deals: List[CommunityDeal], hist: Dict[str, Any], run_ts: str
) -> None:
    raw_tok = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    raw_chat = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    m_tok = re.search(r"(\d{6,16}:[A-Za-z0-9_-]{25,})", raw_tok)
    tg_token = m_tok.group(1) if m_tok else ""
    m_chat = re.search(r"(-?\d{5,16})", raw_chat)
    tg_chat = m_chat.group(1) if m_chat else raw_chat
    if raw_tok and not tg_token:
        log.warning("Telegram: TELEGRAM_BOT_TOKEN nao segue o formato '123456789:AAH...' gerado pelo @BotFather (len=%d).", len(raw_tok))
    discord_url = os.environ.get("DISCORD_WEBHOOK_URL", "").strip()
    force_test = ("--test-telegram" in sys.argv) or (os.environ.get("TEST_TELEGRAM", "").strip().lower() == "true")

    if not ((tg_token and tg_chat) or discord_url):
        if force_test:
            log.warning(
                "Teste solicitado, mas TELEGRAM_BOT_TOKEN/TELEGRAM_CHAT_ID (ou DISCORD_WEBHOOK_URL) nao estao definidos."
            )
        return

    notified = hist.setdefault("notified", {})
    notified_comm = hist.setdefault("notified_comm", {})

    alerts: List[Tuple[Offer, Optional[float]]] = []
    for o in offers:
        if not o.in_stock or o.price_pix is None:
            continue
        if o.score >= 85 or (o.overnight_delta is not None and o.overnight_delta <= -300):
            prev_notified_price = notified.get(o.uid)
            if prev_notified_price is None or o.price_pix < prev_notified_price - 20:
                alerts.append((o, prev_notified_price))

    comm_alerts: List[CommunityDeal] = []
    for d in comm_deals:
        if d.price is None or d.age_hours > 18.0:
            continue
        th = DEAL_THRESHOLDS.get(d.gpu)
        limit_p = (th[0] + 200) if (th and d.source == "Adrenaline FOR SALE") else (th[2] if th else 7000)
        if d.price <= limit_p:
            prev_cp = notified_comm.get(d.url)
            if prev_cp is None or d.price < prev_cp - 20:
                comm_alerts.append(d)

    if not alerts and not comm_alerts and not force_test:
        return

    card_sep = "\n\n──────────────\n"
    grouped_tg: Dict[int, Tuple[str, str, List[Tuple[float, str]]]] = {}

    def _add_tg_item(price_val: Optional[float], card_str: str) -> None:
        t_num, t_lbl, t_sub = get_price_tier(price_val)
        bucket = grouped_tg.setdefault(t_num, (t_lbl, t_sub, []))
        bucket[2].append((price_val or 999999.0, card_str))

    if force_test and not alerts and not comm_alerts:
        in_stock = sorted(
            [o for o in offers if o.in_stock and o.price_pix],
            key=lambda x: (-x.score, x.price_pix or 999999),
        )
        header = (
            f"✅ <b>Monitor Black Friday</b> • {html.escape(run_ts[-11:])}\n"
            f"<i>Ofertas categorizadas por faixa ({len(in_stock)} em estoque | {len(comm_deals)} comunidade)</i>"
        )
        # Seleciona os melhores destaques distribuidos entre -6000, -7000, -8000, -9000, -10000...
        per_tier_count: Dict[int, int] = {}
        picked = 0
        for o in in_stock:
            tn, _, _ = get_price_tier(o.price_pix)
            limit_per_tier = 2 if tn <= 7000 else 1
            if per_tier_count.get(tn, 0) < limit_per_tier and picked < 7:
                _add_tg_item(o.price_pix, _format_offer_tg_html(o, None))
                per_tier_count[tn] = per_tier_count.get(tn, 0) + 1
                picked += 1
        comm_top = sorted([d for d in comm_deals if d.price], key=lambda x: (x.price or 999999, -x.temp_num))
        if comm_top:
            _add_tg_item(comm_top[0].price, _format_comm_tg_html(comm_top[0]))
    else:
        alerts.sort(key=lambda x: (-x[0].score, x[0].price_pix or 999999))
        total_n = len(alerts) + len(comm_alerts)
        header = (
            f"🔥 <b>Monitor Black Friday</b> • {html.escape(run_ts[-11:])}\n"
            f"<i>{total_n} destaque(s) categorizados por faixa de preço</i>"
        )
        for o, prev_p in alerts[:7]:
            _add_tg_item(o.price_pix, _format_offer_tg_html(o, prev_p))
        for d in comm_alerts[:3]:
            _add_tg_item(d.price, _format_comm_tg_html(d))

    footer = '\n\n📊 <a href="https://hcondotta.github.io/monitor-notebooks-black-friday/">Abrir Painel Completo &amp; Faixas ↗</a>'
    msg_html = header
    for t_num in sorted(grouped_tg.keys()):
        t_lbl, t_sub, items_list = grouped_tg[t_num]
        items_list.sort(key=lambda x: x[0])
        sub_txt = f" <i>({html.escape(t_sub)})</i>" if t_sub else ""
        sec_hdr = f"\n\n🏷️ <b>{html.escape(t_lbl.upper())}</b>{sub_txt}\n━━━━━━━━━━━━━━━━━━\n"
        if len(msg_html) + len(sec_hdr) + len(items_list[0][1]) + len(footer) > 4050:
            break
        msg_html += sec_hdr + items_list[0][1]
        for _, c_html in items_list[1:]:
            if len(msg_html) + len(card_sep) + len(c_html) + len(footer) <= 4050:
                msg_html += card_sep + c_html
    msg_html += footer
    msg_plain = BeautifulSoup(msg_html, "lxml").get_text("\n")
    sent_ok = False

    try:
        if tg_token and tg_chat:
            tg_payload = {
                "chat_id": tg_chat,
                "text": msg_html,
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
            }
            resp = requests.post(
                f"https://api.telegram.org/bot{tg_token}/sendMessage",
                json=tg_payload,
                timeout=10,
            )
            if not resp.ok:
                desc = ""
                try:
                    desc = str(resp.json().get("description") or "")
                except Exception:
                    desc = f"HTTP {resp.status_code}"
                log.warning("Telegram recusou envio p/ TELEGRAM_CHAT_ID (%s). Tentando localizar conversa via getUpdates...", desc)
                ru = requests.get(f"https://api.telegram.org/bot{tg_token}/getUpdates?limit=10", timeout=10)
                fallback_chat = None
                if ru.ok:
                    updates = ru.json().get("result") or []
                    for upd in reversed(updates):
                        m_obj = upd.get("message") or upd.get("my_chat_member") or {}
                        ch = m_obj.get("chat") or {}
                        if ch.get("id") and not ch.get("is_bot", False):
                            fallback_chat = ch["id"]
                            break
                    if not updates:
                        log.warning("Telegram getUpdates vazio: nenhuma mensagem /start foi enviada ao bot ainda.")
                if fallback_chat is not None:
                    tg_payload["chat_id"] = fallback_chat
                    resp2 = requests.post(
                        f"https://api.telegram.org/bot{tg_token}/sendMessage",
                        json=tg_payload,
                        timeout=10,
                    )
                    resp2.raise_for_status()
                    sent_ok = True
                    log.info("Telegram enviado via chat localizado no getUpdates (atualize TELEGRAM_CHAT_ID se desejar).")
                else:
                    resp.raise_for_status()
            else:
                sent_ok = True
        if discord_url:
            rd = requests.post(discord_url, json={"content": msg_plain[:1950]}, timeout=10)
            rd.raise_for_status()
            sent_ok = True
        if sent_ok:
            for o, _ in alerts:
                if o.price_pix is not None:
                    notified[o.uid] = o.price_pix
            for d in comm_alerts:
                if d.price is not None:
                    notified_comm[d.url] = d.price
            log.info("Alerta enviado com sucesso (%d catalogo, %d comunidade, test=%s).", len(alerts), len(comm_alerts), force_test)
    except Exception as e:
        log.warning("Erro ao enviar alerta push: %s", e)


# =============================================================================
# PERSISTENCIA (JSON + CSV)
# =============================================================================
def save_history(hist: Dict[str, Any], offers: List[Offer], comm_deals: List[CommunityDeal], run_ts: str, duration_s: float) -> None:
    in_stock = [o for o in offers if o.in_stock and o.price_pix]
    top_deals = [o for o in in_stock if o.verdict in ("IMPERDÍVEL", "BOA PROMOÇÃO")]
    hist.setdefault("runs", []).append(
        {
            "ts": run_ts,
            "total_collected": len(offers),
            "in_stock": len(in_stock),
            "community_deals": len(comm_deals),
            "good_deals": len(top_deals),
            "duration_s": round(duration_s, 1),
        }
    )
    hist["runs"] = hist["runs"][-240:]
    hist["last_run"] = run_ts
    HISTORY_JSON.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding="utf-8")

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
# RELATORIOS (MARKDOWN + HTML INTERATIVO V2)
# =============================================================================
def generate_reports(offers: List[Offer], comm_deals: List[CommunityDeal], hist: Dict[str, Any], run_ts: str) -> None:
    in_stock = [o for o in offers if o.in_stock and o.price_pix is not None]
    in_stock.sort(key=lambda o: (-o.score, o.effective_16gb or 999999))

    imperdiveis = [o for o in in_stock if o.verdict == "IMPERDÍVEL"]
    boas = [o for o in in_stock if o.verdict == "BOA PROMOÇÃO"]
    abaixo_8k = sorted([o for o in in_stock if (o.price_pix or 999999) <= 8000], key=lambda o: (o.effective_16gb or 999999))
    ram16_free = sorted(
        [o for o in in_stock if o.ram_gb == 16 and (o.ram_free_slots or 0) >= 1],
        key=lambda o: (o.price_pix or 999999),
    )
    quedas = sorted([o for o in in_stock if o.overnight_delta is not None and o.overnight_delta < -50], key=lambda o: o.overnight_delta or 0)
    comm_sorted = sorted(comm_deals, key=lambda d: (d.price or 999999, -d.temp_num))

    overnight_best = [
        rec for rec in hist.get("items", {}).values()
        if rec.get("min_price") is not None and rec["min_price"] <= 8500 and rec["min_price"] < 90000
    ]
    overnight_best.sort(key=lambda r: r["min_price"])

    runs = hist.get("runs", [])
    n_runs = len(runs)
    first_run = runs[0]["ts"] if runs else run_ts

    # Agrupamento dinamico por faixa (-6000, -7000, -8000, -9000, -10000...)
    tiers_map: Dict[int, Tuple[str, str, List[Offer]]] = {}
    for o in in_stock:
        tn, tlbl, tsub = get_price_tier(o.price_pix)
        bkt = tiers_map.setdefault(tn, (tlbl, tsub, []))
        bkt[2].append(o)
    sorted_tier_keys = sorted(tiers_map.keys())
    for tn in sorted_tier_keys:
        tiers_map[tn][2].sort(key=lambda o: (-o.score, o.price_pix or 999999))

    # --- MARKDOWN ---
    tier_summary_md = " | ".join(f"**{tiers_map[tn][0]}:** `{len(tiers_map[tn][2])}`" for tn in sorted_tier_keys)
    md: List[str] = [
        "# Monitor Black Friday v2 — Notebooks 8 GB VRAM (9 Fontes)",
        "",
        f"- **Última atualização:** `{run_ts}` | **Rodadas:** `{n_runs}` (desde `{first_run}`)",
        f"- **Catálogo em estoque:** `{len(in_stock)}` | **Imperdíveis:** `{len(imperdiveis)}` | **Boas promoções:** `{len(boas)}` | **16 GB + 1 slot livre:** `{len(ram16_free)}` | **Radar Comunidade:** `{len(comm_sorted)}`",
        f"- **Por faixa Pix:** {tier_summary_md}",
        "",
    ]

    def md_table(items: List[Offer], limit: int = 20) -> List[str]:
        if not items:
            return ["*Nenhum item nesta categoria no momento.*", ""]
        lines = [
            "| Score | Status | GPU | Modelo | RAM & Slots | TGP | Preço Pix | Efetivo 16GB+ | Menor Hist. / Noite | Loja & Cupom |",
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

    md.append("## 1. Ofertas por Faixa de Preço (-6000, -7000, -8000, -9000...)")
    for tn in sorted_tier_keys:
        tlbl, tsub, titems = tiers_map[tn]
        md.append(f"### 🏷️ {tlbl} ({tsub}) — {len(titems)} notebook(s)")
        md.extend(md_table(titems, limit=15))

    md.append("## 2. Radar da Comunidade (Pelando, Adrenaline FOR SALE! & Boletando)")
    if comm_sorted:
        md.append("| Preço | Temp. | Postado | GPU | Oferta | Loja | Fonte |")
        md.append("|---:|---|---|---|---|---|---|")
        for d in comm_sorted[:25]:
            md.append(f"| **{fmt_brl(d.price)}** | {d.temperature} | {d.posted_ago} | **{d.gpu}** | {d.title} | {d.store_name} | [{d.source}]({d.url}) |")
        md.append("")
    else:
        md.append("*Nenhuma oferta recente encontrada na comunidade.*\n")

    md.append("## 3. Notebooks com 16 GB de RAM e 1 Slot Livre")
    md.extend(md_table(ram16_free, limit=25))

    md.append("## 4. Todos os Notebooks em Estoque Abaixo de R$ 8.000")
    md.extend(md_table(abaixo_8k, limit=40))

    REPORT_MD.write_text("\n".join(md), encoding="utf-8")

    # --- HTML DASHBOARD V2 ---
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
        if "RX" in gpu:
            return "b-red"
        return "g-4060"

    all_store_names = sorted({
        st for o in in_stock
        for st in ([o.store_name] + [a["store"] for a in o.alt_stores])
        if st and st != "BenchPromos"
    })

    def render_rows(items: List[Offer]) -> str:
        out = []
        for o in items:
            flags_html = " ".join(
                f'<span class="tag {"tag-new" if "NOVO" in fl else ""}">{html.escape(fl)}</span>'
                for fl in o.flags[:7]
            )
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

            cb_inst_lines = []
            if o.net_cashback_price and o.cashback_pct:
                cb_inst_lines.append(f'<div class="cb">Líq. c/ {o.cashback_pct:g}% CB: <b>{fmt_brl(o.net_cashback_price)}</b></div>')
            if o.installment_str:
                cb_inst_lines.append(f'<div class="sub">Parc.: {html.escape(o.installment_str)}</div>')
            cb_inst_html = "".join(cb_inst_lines)

            # Links clicaveis para lojas secundarias
            alt_links = []
            for alt in o.alt_stores:
                if alt["store"] == o.store_name and abs(alt["price"] - (o.price_pix or 0)) < 5:
                    continue
                cp_s = f" ({alt['coupon']})" if alt.get("coupon") else ""
                u_s = html.escape(alt.get("url") or o.qnc_url or "#")
                alt_links.append(
                    f'<a class="alt-link" href="{u_s}" target="_blank" rel="noopener">'
                    f'{html.escape(alt["store"])}: {fmt_brl(alt["price"])}{html.escape(cp_s)}</a>'
                )
            alt_html = f'<div class="alt-wrap">Outras: {" ".join(alt_links[:3])}</div>' if alt_links else ""

            stores_list = "|".join({o.store_name} | {a["store"] for a in o.alt_stores})
            t_num, t_lbl, _ = get_price_tier(o.price_pix)
            search_blob = f"{o.title} {o.brand} {o.sku} {o.cpu} {o.gpu} {o.os_name} {stores_list} {o.coupon_info} {o.ram_layout} {t_lbl}".lower()
            free_num = o.ram_free_slots if o.ram_free_slots is not None else -1

            out.append(
                f"""<tr data-gpu="{html.escape(o.gpu)}" data-tier="{t_num}" data-price="{int(o.effective_16gb or 999999)}" data-pix="{int(o.price_pix or 999999)}" data-ram="{o.ram_gb or 0}" data-free="{free_num}" data-tgp="{o.tgp_w or 0}" data-score="{o.score}" data-diff="{diff_sort}" data-stores="{html.escape(stores_list)}" data-new="{'1' if o.is_new_or_dropped else '0'}" data-search="{html.escape(search_blob)}">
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
                <td class="num price" data-sort="{int(o.price_pix or 999999)}">{fmt_brl(o.price_pix)}<div class="sub">{html.escape(t_lbl)}</div>{cb_inst_html}</td>
                <td class="num" data-sort="{int(o.effective_16gb or 999999)}"><b>{fmt_brl(o.effective_16gb)}</b></td>
                <td class="c" data-sort="{diff_sort}">
                    <div>Hist: {fmt_brl(o.hist_min)} ({diff_lbl})</div>
                    <div class="sub">Noite: {fmt_brl(o.overnight_min)}</div>
                </td>
                <td data-sort="{html.escape(o.store_name.lower())}">
                    <a class="btn" href="{html.escape(o.url)}" target="_blank" rel="noopener">{html.escape(o.store_name)} ↗</a>
                    <div class="sub">Fonte: {html.escape(o.source)}</div>
                    {coup_html}{alt_html}
                </td>
            </tr>"""
            )
        return "\n".join(out)

    top_rows_html = render_rows((imperdiveis + boas)[:30])
    ram16_rows_html = render_rows(ram16_free)
    all_rows_html = render_rows(sorted(in_stock, key=lambda o: (o.effective_16gb or 999999)))

    comm_rows = []
    for d in comm_sorted[:35]:
        t_cls = "b-green" if d.temp_num >= 300 else ("b-blue" if d.temp_num >= 100 else "b-amber")
        _, d_tlbl, _ = get_price_tier(d.price)
        comm_rows.append(
            f"""<tr>
            <td class="num price" data-sort="{int(d.price or 999999)}">{fmt_brl(d.price)}<div class="sub">{html.escape(d_tlbl)}</div></td>
            <td class="c" data-sort="{d.temp_num}"><span class="badge {t_cls}">{html.escape(d.temperature)}</span></td>
            <td class="c" data-sort="{d.age_hours:.2f}">{html.escape(d.posted_ago)}</td>
            <td data-sort="{html.escape(d.gpu)}"><span class="badge {gpu_cls(d.gpu)}">{html.escape(d.gpu)}</span></td>
            <td data-sort="{html.escape(d.title.lower())}"><div class="title">{html.escape(d.title)}</div><div class="sub">{html.escape(d.coupon_hint)}</div></td>
            <td class="c" data-sort="{html.escape(d.store_name.lower())}"><b>{html.escape(d.store_name)}</b></td>
            <td data-sort="{html.escape(d.source.lower())}"><a class="btn" href="{html.escape(d.url)}" target="_blank" rel="noopener">Abrir no {html.escape(d.source)} ↗</a></td>
        </tr>"""
        )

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

    comm_rows_html = "".join(comm_rows) or '<tr><td colspan="7" class="c">Nenhuma oferta recente encontrada na comunidade.</td></tr>'
    overnight_rows_html = "".join(overnight_rows) or '<tr><td colspan="6" class="c">Sem registros ainda.</td></tr>'
    empty_top_html = '<tr><td colspan="10" class="c">Nenhuma oferta com score >= 62 nesta rodada.</td></tr>'
    empty_ram16_html = '<tr><td colspan="10" class="c">Nenhum modelo 16 GB com 1 slot livre em estoque nesta rodada.</td></tr>'
    store_opts_html = "\n".join(f'<option value="{html.escape(s)}">Loja: {html.escape(s)}</option>' for s in all_store_names)

    std_thead = """<thead><tr>
      <th class="sortable" data-type="num">Score</th>
      <th class="sortable" data-type="text">Status</th>
      <th class="sortable" data-type="text">GPU</th>
      <th class="sortable" data-type="text">Notebook &amp; Alertas</th>
      <th class="sortable" data-type="num">RAM &amp; Slots</th>
      <th class="sortable" data-type="num">TGP</th>
      <th class="sortable" data-type="num">Pix / Faixa</th>
      <th class="sortable" data-type="num">Efetivo 16GB+</th>
      <th class="sortable" data-type="num">Histórico / Noite</th>
      <th class="sortable" data-type="text">Lojas &amp; Cupom</th>
    </tr></thead>"""

    tier_nav_pills = []
    tier_sections = []
    tier_select_opts = []
    for tn in sorted_tier_keys:
        tlbl, tsub, titems = tiers_map[tn]
        n_good = sum(1 for x in titems if x.verdict in ("IMPERDÍVEL", "BOA PROMOÇÃO"))
        good_tag = f" • {n_good} destaque(s)" if n_good else ""
        tier_nav_pills.append(
            f'<a class="tier-pill" href="#faixa-{tn}">🏷️ {html.escape(tlbl)} <span>({len(titems)})</span></a>'
        )
        tier_select_opts.append(
            f'<option value="{tn}">{html.escape(tlbl)} ({html.escape(tsub)}) — {len(titems)}</option>'
        )
        open_attr = " open" if tn <= 10000 else ""
        rows_tier = render_rows(titems)
        tier_sections.append(
            f"""<details class="tier-box" id="faixa-{tn}"{open_attr}>
            <summary>
              <span>🏷️ <b>{html.escape(tlbl)}</b> <span class="tier-sub">({html.escape(tsub)})</span></span>
              <span class="tier-cnt">{len(titems)} modelo(s){good_tag}</span>
            </summary>
            <div class="tbl-wrap"><table class="sortable-table">
              {std_thead}
              <tbody>{rows_tier}</tbody>
            </table></div>
          </details>"""
        )
    tier_nav_html = "\n    ".join(tier_nav_pills)
    tier_sections_html = "\n  ".join(tier_sections) or empty_top_html
    tier_opts_html = "\n      ".join(tier_select_opts)

    html_doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Monitor Black Friday v2 — Notebooks 8 GB VRAM</title>
<style>
  body {{ font-family: 'Segoe UI', system-ui, sans-serif; background:#0f172a; color:#e2e8f0; margin:0; padding:20px; }}
  .wrap {{ max-width: 1500px; margin: 0 auto; }}
  h1 {{ margin:0 0 6px; font-size:24px; color:#fff; }}
  h2 {{ margin:26px 0 10px; font-size:18px; color:#93c5fd; border-bottom:1px solid #334155; padding-bottom:6px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; }}
  .hint {{ font-size:12px; font-weight:400; color:#94a3b8; }}
  .meta {{ color:#94a3b8; font-size:13px; margin-bottom:16px; }}
  .nav {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:16px; }}
  .nav a {{ background:#1e293b; color:#93c5fd; text-decoration:none; border:1px solid #334155; border-radius:8px; padding:6px 12px; font-size:13px; font-weight:600; }}
  .nav a:hover {{ background:#2563eb; color:#fff; border-color:#3b82f6; }}
  .nav a.dl {{ background:#065f46; color:#a7f3d0; border-color:#047857; }}
  .nav a.dl:hover {{ background:#047857; color:#fff; }}
  .nav a.hot {{ background:#7c2d12; color:#fed7aa; border-color:#9a3412; }}
  .nav a.hot:hover {{ background:#c2410c; color:#fff; }}
  .tier-bar {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:18px; align-items:center; background:#172033; padding:10px 12px; border-radius:10px; border:1px solid #334155; }}
  .tier-bar .lbl {{ font-size:12px; color:#94a3b8; font-weight:600; margin-right:4px; }}
  .tier-pill {{ background:#0f172a; color:#6ee7b7; text-decoration:none; border:1px solid #059669; border-radius:999px; padding:5px 11px; font-size:12px; font-weight:700; }}
  .tier-pill span {{ color:#94a3b8; font-weight:500; }}
  .tier-pill:hover {{ background:#065f46; color:#fff; }}
  .tier-box {{ background:#1e293b; border:1px solid #334155; border-radius:10px; margin-bottom:14px; overflow:hidden; }}
  .tier-box summary {{ cursor:pointer; padding:11px 14px; background:#162235; display:flex; justify-content:space-between; align-items:center; font-size:15px; color:#f8fafc; list-style:none; }}
  .tier-box summary:hover {{ background:#1e3a8a; }}
  .tier-sub {{ font-size:12px; color:#94a3b8; font-weight:400; margin-left:6px; }}
  .tier-cnt {{ font-size:12px; color:#93c5fd; font-weight:600; }}
  .tbl-wrap {{ overflow-x:auto; border-radius:10px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(165px,1fr)); gap:12px; margin-bottom:20px; }}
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
  .cb {{ font-size:11px; color:#38bdf8; font-weight:600; margin-top:2px; }}
  .title {{ font-weight:600; color:#f8fafc; }}
  .sub {{ font-size:11px; color:#94a3b8; margin-top:2px; white-space:normal; }}
  .coup {{ font-size:11px; color:#fde047; margin-top:3px; }}
  .alt-wrap {{ margin-top:4px; display:flex; flex-wrap:wrap; gap:4px; align-items:center; font-size:11px; color:#94a3b8; }}
  .alt-link {{ background:#0f172a; color:#93c5fd; text-decoration:none; padding:2px 6px; border-radius:4px; border:1px solid #334155; white-space:nowrap; }}
  .alt-link:hover {{ background:#1e3a8a; color:#fff; }}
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
  .tag-new {{ background:#065f46; color:#6ee7b7; border:1px solid #10b981; font-weight:700; }}
  .btn {{ display:inline-block; background:#2563eb; color:#fff; text-decoration:none; padding:4px 9px; border-radius:6px; font-weight:600; font-size:12px; }}
  .btn:hover {{ background:#1d4ed8; }}
</style>
</head>
<body>
<div class="wrap">
  <h1>Monitor Black Friday v2 — Notebooks 8 GB VRAM (9 Fontes em Paralelo)</h1>
  <div class="meta">Última atualização: <b>{run_ts}</b> • Rodadas: <b>{n_runs}</b> (desde {first_run}) • Fontes: QNC (Multi-lojas), Pelando, Adrenaline FOR SALE!, Boletando, BenchPromos, Acer Store, Loja ASUS, Avell e NAVE</div>

  <div class="nav">
    <a href="#faixas">1. Ofertas por Faixa (-6000, -7000...)</a>
    <a href="#destaques">2. Top Destaques ({len(imperdiveis) + len(boas)})</a>
    <a class="hot" href="#comunidade">🔥 3. Radar Pelando, Adrenaline &amp; Boletando ({len(comm_sorted)})</a>
    <a href="#ram16">4. 16 GB + 1 Slot Livre ({len(ram16_free)})</a>
    <a href="#madrugada">5. Menores da Madrugada</a>
    <a href="#catalogo">6. Catálogo Completo ({len(in_stock)})</a>
    <a class="dl" href="notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx" download>⬇ Planilha Excel (.xlsx)</a>
    <a class="dl" href="historico_precos.csv" download>⬇ Histórico (.csv)</a>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="v">{len(imperdiveis)}</div><div class="l">IMPERDÍVEIS agora</div></div>
    <div class="kpi"><div class="v">{len(boas)}</div><div class="l">BOAS PROMOÇÕES agora</div></div>
    <div class="kpi"><div class="v">{len(comm_sorted)}</div><div class="l">Comunidade (Pelando/Adrena/Bol.)</div></div>
    <div class="kpi"><div class="v">{len(ram16_free)}</div><div class="l">16 GB RAM + 1 slot livre</div></div>
    <div class="kpi"><div class="v">{len(abaixo_8k)}</div><div class="l">Em estoque ≤ R$ 8.000</div></div>
    <div class="kpi"><div class="v">{len(in_stock)}</div><div class="l">Total único em estoque</div></div>
  </div>

  <div class="tier-bar">
    <span class="lbl">Ir direto p/ faixa:</span>
    {tier_nav_html}
  </div>

  <h2 id="faixas">1. Ofertas Categorizadas por Faixa de Preço (-6000, -7000, -8000, -9000...) <span class="hint">Clique na faixa para recolher/expandir ou nas colunas para ordenar ▲/▼</span></h2>
  {tier_sections_html}

  <h2 id="destaques">2. Resumo Geral — Destaques que Valem a Pena AGORA <span class="hint">Clique em qualquer coluna para ordenar ▲/▼</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    {std_thead}
    <tbody>{top_rows_html or empty_top_html}</tbody>
  </table></div>

  <h2 id="comunidade">🔥 3. Radar da Comunidade — Pelando, Adrenaline (FOR SALE!) &amp; Boletando <span class="hint">Ofertas relâmpago, fórum e cupons — clique nas colunas para ordenar por Preço, Temperatura ou Idade</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    <thead><tr>
      <th class="sortable" data-type="num">Preço / Faixa</th>
      <th class="sortable" data-type="num">Temp. (°)</th>
      <th class="sortable" data-type="num">Postado há</th>
      <th class="sortable" data-type="text">GPU</th>
      <th class="sortable" data-type="text">Oferta / Instrução</th>
      <th class="sortable" data-type="text">Loja</th>
      <th class="sortable" data-type="text">Link</th>
    </tr></thead>
    <tbody>{comm_rows_html}</tbody>
  </table></div>

  <h2 id="ram16">4. Notebooks com 16 GB de RAM e 1 Slot Livre (Fácil Upgrade p/ 32 GB) <span class="hint">Apenas modelos com 1x 16 GB + slot vazio em estoque</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    {std_thead}
    <tbody>{ram16_rows_html or empty_ram16_html}</tbody>
  </table></div>

  <h2 id="madrugada">5. Menores Preços Registrados no Monitor (≤ R$ 8.500 — inclui ofertas relâmpago) <span class="hint">Clique nas colunas para ordenar</span></h2>
  <div class="tbl-wrap"><table class="sortable-table">
    <thead><tr>
      <th class="sortable" data-type="num">Menor Preço</th>
      <th class="sortable" data-type="text">Horário</th>
      <th class="sortable" data-type="text">GPU</th>
      <th class="sortable" data-type="text">Modelo</th>
      <th class="sortable" data-type="num">Último Preço</th>
      <th class="sortable" data-type="text">Loja / Cupom</th>
    </tr></thead>
    <tbody>{overnight_rows_html}</tbody>
  </table></div>

  <h2 id="catalogo">6. Catálogo Completo em Estoque (Filtros por Faixa, GPU, Loja, RAM e Ordenação)</h2>
  <div class="filters">
    <select id="tierFilter" onchange="applyFilters()" title="Filtrar por categoria de preço">
      <option value="ALL">Faixa: Todas</option>
      {tier_opts_html}
    </select>

    <button class="gpu-btn active" onclick="setGpu('ALL', this)">Todas GPUs</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5060', this)">RTX 5060</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5050', this)">RTX 5050</button>
    <button class="gpu-btn" onclick="setGpu('RTX 4060', this)">RTX 4060</button>
    <button class="gpu-btn" onclick="setGpu('RTX 4070', this)">RTX 4070</button>
    <button class="gpu-btn" onclick="setGpu('RTX 5070', this)">RTX 5070</button>
    <button class="gpu-btn" onclick="setGpu('RADEON', this)">Radeon RX</button>

    <select id="storeFilter" onchange="applyFilters()" title="Filtrar por loja (inclui lojas alternativas)">
      <option value="ALL">Loja: Todas</option>
      {store_opts_html}
    </select>

    <select id="ramFilter" onchange="applyFilters()" title="Filtrar por RAM e slots livres">
      <option value="ALL">RAM: Todas</option>
      <option value="16FREE">16 GB + 1 slot livre</option>
      <option value="ANYFREE">Qualquer com slot livre (8 ou 16 GB)</option>
      <option value="16PLUS">16 GB ou mais (todos)</option>
    </select>

    <label><input type="checkbox" id="onlyFullPower" onchange="applyFilters()"> Só Full Power (≥100 W)</label>

    <input id="maxPrice" type="number" placeholder="Teto R$ opcional" value="" oninput="applyFilters()" style="width:125px">
    <button onclick="document.getElementById('maxPrice').value=''; applyFilters();">Sem teto</button>
    <input id="searchBox" type="text" placeholder="Buscar (TUF, Nitro, Linux...)" oninput="applyFilters()" style="width:180px">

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
  const tierF = document.getElementById('tierFilter').value;
  const storeF = document.getElementById('storeFilter').value;
  const ramF = document.getElementById('ramFilter').value;
  const onlyFP = document.getElementById('onlyFullPower').checked;
  const q = (document.getElementById('searchBox').value || '').trim().toLowerCase();
  let shown = 0, total = 0;
  document.querySelectorAll('#allTable tbody tr').forEach(tr => {{
    total++;
    const g = tr.dataset.gpu;
    const tier = tr.dataset.tier || '';
    const p = parseFloat(tr.dataset.price);
    const ram = parseInt(tr.dataset.ram || '0', 10);
    const free = parseInt(tr.dataset.free || '-1', 10);
    const tgp = parseInt(tr.dataset.tgp || '0', 10);
    const stores = (tr.dataset.stores || '').split('|');
    const blob = tr.dataset.search || '';
    const okG = (curGpu === 'ALL' || (curGpu === 'RADEON' ? g.startsWith('RX') : g === curGpu));
    const okT = (tierF === 'ALL' || tier === tierF);
    const okP = (p <= maxP);
    const okS = (storeF === 'ALL' || stores.includes(storeF));
    const okFP = (!onlyFP || tgp >= 100);
    const okQ = (!q || blob.includes(q));
    let okR = true;
    if (ramF === '16FREE') okR = (ram === 16 && free >= 1);
    else if (ramF === 'ANYFREE') okR = (free >= 1);
    else if (ramF === '16PLUS') okR = (ram >= 16);
    const vis = (okG && okT && okP && okS && okFP && okQ && okR);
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
# ATUALIZACAO DA PLANILHA EXCEL (COM ABA AO VIVO + ABA RADAR COMUNIDADE)
# =============================================================================
def update_excel(offers: List[Offer], comm_deals: List[CommunityDeal], run_ts: str) -> None:
    if not XLSX_PATH.exists():
        log.warning("Planilha base nao encontrada em %s — pulando atualizacao Excel.", XLSX_PATH)
        return

    wb = openpyxl.load_workbook(XLSX_PATH)

    navy_dark = PatternFill("solid", fgColor="1B365D")
    navy_hdr = PatternFill("solid", fgColor="243B53")
    slate_sub = PatternFill("solid", fgColor="E2E8F0")
    zebra = PatternFill("solid", fgColor="F8FAFC")
    white = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    med = Side(border_style="medium", color="1B365D")
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_hdr = Border(left=thin, right=thin, top=med, bottom=med)

    # 1. Aba "Ofertas Ao Vivo (Monitor)"
    live_name = "Ofertas Ao Vivo (Monitor)"
    if live_name in wb.sheetnames:
        del wb[live_name]
    ws = wb.create_sheet(title=live_name, index=0)
    ws.views.sheetView[0].showGridLines = True

    in_stock = sorted(
        [o for o in offers if o.in_stock and o.price_pix is not None],
        key=lambda o: (-o.score, o.effective_16gb or 999999),
    )

    headers = [
        "Score", "Status BF", "GPU", "VRAM", "Marca", "Modelo", "CPU",
        "RAM (GB)", "Slots Livres", "Layout RAM", "SSD (GB)", "TGP Est. (W)", "Sistema",
        "Preço Pix (R$)", "Líq. c/ Cashback", "Efetivo 16GB+", "Menor Hist. QNC", "Var. QNC (%)",
        "Menor da Madrugada", "Loja", "Cupom", "Fonte", "Faixa Preço", "Link / Outras Lojas"
    ]
    widths = [8, 18, 12, 10, 12, 34, 24, 10, 12, 24, 10, 12, 13, 15, 15, 15, 15, 12, 16, 16, 20, 18, 16, 44]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    c1 = ws.cell(1, 1, f"Monitor Black Friday v2 Ao Vivo — Atualizado em {run_ts} ({len(in_stock)} ofertas em estoque)")
    c1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    c1.fill = navy_dark
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    c2 = ws.cell(2, 1, "9 fontes em paralelo: QueNotebookComprar (Multi-lojas + Cashback), Avell, BenchPromos, Acer Store, Loja ASUS, NAVE, Pelando, Adrenaline FOR SALE! e Boletando.")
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
        _, o_tlbl, _ = get_price_tier(o.price_pix)
        row_vals = [
            o.score, o.verdict, o.gpu, o.vram_type, o.brand, o.title, o.cpu,
            o.ram_gb, o.ram_free_slots, o.ram_layout, o.ssd_gb, o.tgp_w, o.os_name,
            o.price_pix, o.net_cashback_price, o.effective_16gb, o.hist_min,
            (o.qnc_diff_pct / 100.0) if o.qnc_diff_pct is not None else None,
            o.overnight_min, o.store_name, o.coupon_info, o.source,
            o_tlbl, o.all_stores_summary or o.url,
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
            elif ci in (3, 4, 5, 13, 20, 22, 23):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if ci == 3:
                    c.font = Font(name="Calibri", size=10, bold=True, color="065F46" if "5060" in o.gpu else "1E3A8A")
                elif ci == 23:
                    c.font = Font(name="Calibri", size=10, bold=True, color="1E3A8A")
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
            elif ci in (14, 15, 16, 17, 19):
                c.number_format = '"R$ "#,##0'
                c.alignment = Alignment(horizontal="right", vertical="center")
                if ci in (14, 16):
                    c.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            elif ci == 18:
                c.number_format = "+0.0%;-0.0%;0.0%"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 24 and o.url:
                c.hyperlink = o.url
                c.font = Font(name="Calibri", size=9.5, color="1D4ED8", underline="single")
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 28

    ws.freeze_panes = "G5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{max(5, 4 + len(in_stock))}"

    # 2. Aba "Radar Comunidade" (Pelando + Boletando)
    comm_name = "Radar Comunidade"
    if comm_name in wb.sheetnames:
        del wb[comm_name]
    wsc = wb.create_sheet(title=comm_name, index=1)
    wsc.views.sheetView[0].showGridLines = True

    c_headers = ["Preço (R$)", "Temp. (°)", "Postado há", "GPU", "Título da Oferta", "Loja", "Fonte", "Instrução / Cupom", "Link"]
    c_widths = [15, 12, 16, 12, 52, 16, 14, 28, 44]
    wsc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(c_headers))
    cc1 = wsc.cell(1, 1, f"Radar da Comunidade (Pelando, Adrenaline FOR SALE! & Boletando) — {run_ts} ({len(comm_deals)} ofertas ativas recentes)")
    cc1.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    cc1.fill = navy_dark
    cc1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    wsc.row_dimensions[1].height = 28
    wsc.row_dimensions[2].height = 8

    wsc.row_dimensions[3].height = 28
    for idx, (h, w) in enumerate(zip(c_headers, c_widths), start=1):
        c = wsc.cell(3, idx, h)
        c.fill = navy_hdr
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = b_hdr
        wsc.column_dimensions[get_column_letter(idx)].width = w

    comm_sorted = sorted(comm_deals, key=lambda d: (d.price or 999999, -d.temp_num))
    for i, d in enumerate(comm_sorted):
        r = 4 + i
        bg = white if i % 2 == 0 else zebra
        vals = [d.price, d.temperature, d.posted_ago, d.gpu, d.title, d.store_name, d.source, d.coupon_hint, d.url]
        for ci, val in enumerate(vals, start=1):
            c = wsc.cell(r, ci, val)
            c.fill = bg
            c.border = b_cell
            c.font = Font(name="Calibri", size=10, color="0F172A")
            if ci == 1:
                c.number_format = '"R$ "#,##0'
                c.font = Font(name="Calibri", size=10, bold=True, color="065F46")
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (2, 3, 4, 6, 7):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 9 and d.url:
                c.hyperlink = d.url
                c.font = Font(name="Calibri", size=9.5, color="1D4ED8", underline="single")
                c.alignment = Alignment(horizontal="left", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        wsc.row_dimensions[r].height = 25

    wsc.freeze_panes = "E4"
    wsc.auto_filter.ref = f"A3:{get_column_letter(len(c_headers))}{max(4, 3 + len(comm_sorted))}"

    # 3. Sincroniza aba "Notebooks"
    if "Notebooks" in wb.sheetnames:
        ws_nb = wb["Notebooks"]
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
            ("gm6ix0x", lambda o: "gm6ix0x" in (o.sku + o.title).lower() or (o.brand.lower() == "nave" and o.gpu == "RTX 4060")),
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

    try:
        wb.save(XLSX_PATH)
        log.info("Planilha salva: %s", XLSX_PATH.name)
    except PermissionError:
        wb.save(XLSX_FALLBACK)
        log.warning("Planilha principal aberta no Excel! Salvo em fallback: %s", XLSX_FALLBACK.name)


def _encode_community_payload(comm_deals: List[CommunityDeal], run_ts: str) -> str:
    compact = []
    for d in comm_deals[:25]:
        item = asdict(d)
        item["title"] = str(item.get("title") or "")[:130]
        item["coupon_hint"] = str(item.get("coupon_hint") or "")[:60]
        compact.append(item)
    payload = {
        "pelando_ok": bool(_RUNTIME_FLAGS.get("pelando_reachable")),
        "ts": run_ts,
        "deals": compact,
    }
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return base64.b64encode(zlib.compress(raw, level=9)).decode("ascii")


def trigger_github_pages_deploy(comm_deals: List[CommunityDeal], run_ts: str) -> None:
    if os.environ.get("GITHUB_ACTIONS", "").lower() == "true":
        return
    if "--no-remote" in sys.argv:
        return
    gh_exe = shutil.which("gh") or (
        r"C:\Program Files\GitHub CLI\gh.exe" if Path(r"C:\Program Files\GitHub CLI\gh.exe").exists() else None
    )
    if not gh_exe:
        return
    try:
        kwargs: Dict[str, Any] = {"cwd": str(BASE_DIR), "capture_output": True, "text": True, "timeout": 25}
        if os.name == "nt" and hasattr(subprocess, "CREATE_NO_WINDOW"):
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        b64_payload = _encode_community_payload(comm_deals, run_ts)
        cmd = [
            gh_exe, "workflow", "run", "update-and-deploy.yml",
            "--repo", "hcondotta/monitor-notebooks-black-friday",
            "-f", f"local_community_b64={b64_payload}",
        ]
        res = subprocess.run(cmd, **kwargs)
        if res.returncode != 0:
            # Fallback sem input caso o workflow remoto ainda nao tenha o campo
            res = subprocess.run(cmd[:-2], **kwargs)
        if res.returncode == 0:
            log.info(
                "GitHub Actions disparado com sync de %d ofertas comunitarias (%d bytes b64).",
                len(comm_deals[:25]),
                len(b64_payload),
            )
        else:
            log.warning("Falha ao disparar GitHub Actions (code %d): %s", res.returncode, (res.stderr or res.stdout).strip())
    except Exception as e:
        log.warning("Nao foi possivel disparar GitHub Actions: %s", e)


# =============================================================================
# MAIN (EXECUCAO PARALELA DAS 9 FONTES)
# =============================================================================
def main() -> int:
    t0 = time.time()
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    log.info("================ INICIO DA COLETA V2 (%s) ================", run_ts)

    hist = load_history()
    bol_cache = hist.setdefault("boletando_cache", {})

    catalog_tasks = {
        "QNC": fetch_qnc,
        "Avell": fetch_avell,
        "BenchPromos": fetch_benchpromos,
        "AcerVTEX": fetch_acer_vtex,
        "ASUSStore": fetch_asus_store,
        "NAVE": fetch_nave_shopify,
    }
    comm_tasks = {
        "Pelando": fetch_pelando,
        "AdrenalineForSale": fetch_adrenaline_forsale,
        "Boletando": lambda: fetch_boletando(bol_cache),
    }

    all_offers: List[Offer] = []
    comm_deals: List[CommunityDeal] = []

    with ThreadPoolExecutor(max_workers=7) as pool:
        fut_map = {}
        for name, fn in catalog_tasks.items():
            fut_map[pool.submit(fn)] = ("cat", name)
        for name, fn in comm_tasks.items():
            fut_map[pool.submit(fn)] = ("comm", name)

        for fut in as_completed(fut_map):
            kind, name = fut_map[fut]
            try:
                res = fut.result()
                if kind == "cat":
                    all_offers.extend(res)
                else:
                    comm_deals.extend(res)
            except Exception as e:
                log.warning("Coletor %s falhou isoladamente: %s", name, e)

    unique_comm = merge_and_cache_community_deals(comm_deals, hist, run_ts)

    deduped = deduplicate_offers(all_offers)
    enriched = score_and_enrich(deduped, hist, run_ts)
    send_optional_alerts(enriched, unique_comm, hist, run_ts)

    dur = time.time() - t0
    save_history(hist, enriched, unique_comm, run_ts, dur)
    generate_reports(enriched, unique_comm, hist, run_ts)
    update_excel(enriched, unique_comm, run_ts)

    in_stock = [o for o in enriched if o.in_stock and o.price_pix]
    top = sorted(in_stock, key=lambda o: (-o.score, o.effective_16gb or 999999))[:5]
    log.info(
        "Concluido em %.1fs | Em estoque: %d | Comunidade: %d | Top 5 agora:",
        dur, len(in_stock), len(unique_comm)
    )
    for o in top:
        log.info(
            "  [Score %d | %s] %s | %s | Pix %s (Efetivo %s) | %s %s",
            o.score, o.verdict, o.gpu, o.title[:48],
            fmt_brl(o.price_pix), fmt_brl(o.effective_16gb),
            o.store_name, o.coupon_info
        )

    trigger_github_pages_deploy(unique_comm, run_ts)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
