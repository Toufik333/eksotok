"""Multi-store Bangladesh RAM price scraper & history manager.

Scrapes DDR4 and DDR5 (8GB, 16GB, and 32GB) Desktop RAM listings from 8 stores:
  - Star Tech  (https://www.startech.com.bd)
  - Potaka IT  (https://potakait.com)
  - Ryans      (https://www.ryans.com)
  - TechLand   (https://www.techlandbd.com)
  - Skyland    (https://www.skyland.com.bd)
  - PCB Store  (https://pcbstore.com.bd)
  - UltraTech  (https://www.ultratech.com.bd)
  - UCC        (https://www.ucc.com.bd)

Saves dated snapshots (CSV + JSON history) and builds both:
  - A presentation-ready Excel workbook (output/RAM_Price_Tracker_YYYY-MM-DD.xlsx)
  - An interactive HTML dashboard (output/RAM_Price_Dashboard.html)
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
SNAPSHOT_DIR = DATA_DIR / "snapshots"
OUTPUT_DIR = BASE_DIR / "output"
HISTORY_FILE = DATA_DIR / "price_history.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

TARGET_TYPES = {"DDR4", "DDR5"}
TARGET_CAPACITIES = {"8GB", "16GB", "32GB"}

KNOWN_BRANDS = [
    ("G.Skill", ["g.skill", "g. skill", "gskill", "g skill"]),
    ("Corsair", ["corsair"]),
    ("Kingston", ["kingston"]),
    ("TEAM", ["team", "t-force", "tforce"]),
    ("ADATA", ["adata", "xpg"]),
    ("Lexar", ["lexar"]),
    ("Apacer", ["apacer"]),
    ("TwinMOS", ["twinmos"]),
    ("Netac", ["netac"]),
    ("PNY", ["pny"]),
    ("OCPC", ["ocpc"]),
    ("Colorful", ["colorful"]),
    ("KingBank", ["kingbank"]),
    ("Patriot", ["patriot", "viper"]),
    ("Crucial", ["crucial"]),
    ("Samsung", ["samsung"]),
    ("KLEVV", ["klevv"]),
    ("Hiksemi", ["hiksemi", "hikvision"]),
    ("V-Color", ["v-color", "vcolor"]),
    ("Gigabyte", ["gigabyte", "aorus"]),
    ("Silicon Power", ["silicon power"]),
    ("Biostar", ["biostar"]),
    ("Transcend", ["transcend"]),
    ("Micron", ["micron"]),
    ("GeIL", ["geil"]),
    ("KingSpec", ["kingspec"]),
    ("Kimtigo", ["kimtigo"]),
    ("Redragon", ["redragon"]),
    ("OLOY", ["oloy"]),
    ("Neo Forza", ["neo forza"]),
    ("Addlink", ["addlink"]),
    ("ANACOMDA", ["anacomda"]),
    ("AITC", ["aitc"]),
    ("Northshell", ["northshell"]),
    ("Dahua", ["dahua"]),
    ("Thermaltake", ["thermaltake"]),
    ("FanXiang", ["fanxiang"]),
    ("Alimoto", ["alimoto"]),
    ("AGI", ["agi"]),
    ("DATO", ["dato"]),
    ("HP", ["hp"]),
    ("Biwintech", ["biwintech"]),
    ("Huadisk", ["huadisk"]),
    ("Acer", ["acer"]),
    ("Hynix", ["sk hynix", "hynix"]),
]


def fetch_html(session: requests.Session, url: str, retries: int = 3) -> str:
    last_err: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, headers=HEADERS, timeout=25)
            resp.raise_for_status()
            return resp.text
        except Exception as exc:
            last_err = exc
            if attempt < retries:
                time.sleep(1.5 * attempt)
    raise RuntimeError(f"Failed to fetch {url}: {last_err}")


def parse_price(text: str | None) -> int | None:
    if not text:
        return None
    # Remove commas and extract integer number before/after currency symbols
    cleaned = text.replace(",", "")
    matches = re.findall(r"\d+", cleaned)
    if not matches:
        return None
    val = int(matches[0])
    return val if val >= 500 else None


def detect_brand(name: str) -> str:
    low = name.lower()
    for canonical, aliases in KNOWN_BRANDS:
        for alias in aliases:
            if re.search(rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])", low):
                return canonical
    first = name.strip().split()[0] if name.strip() else "Other"
    return first


def parse_ram_specs(name: str, extra_text: str = "") -> dict[str, Any]:
    combined = f"{name} {extra_text}"
    low = combined.lower()

    # Memory type: DDR4 / DDR5 / DDR3
    ram_type = None
    if re.search(r"\bddr\s*5\b", low):
        ram_type = "DDR5"
    elif re.search(r"\bddr\s*4\b", low):
        ram_type = "DDR4"
    elif re.search(r"\bddr\s*3\b", low):
        ram_type = "DDR3"

    # Capacity: avoid mistaking 2x8GB (16GB kit) for 8GB single stick
    capacity = None
    is_kit = False
    kit_match = re.search(r"\b(\d+)\s*[xX×]\s*(\d+)\s*gb\b", low)
    if kit_match:
        count = int(kit_match.group(1))
        per_stick = int(kit_match.group(2))
        total_gb = count * per_stick
        if count > 1:
            is_kit = True
            capacity = f"{total_gb}GB"
        else:
            capacity = f"{per_stick}GB"
    else:
        # Match standalone capacity in the product title first
        cap_match = re.search(r"\b(4|8|16|24|32|48|64|96|128)\s*gb\b", name.lower())
        if not cap_match:
            cap_match = re.search(r"\b(4|8|16|24|32|48|64|96|128)\s*gb\b", low)
        if cap_match:
            capacity = f"{cap_match.group(1)}GB"

    # Bus speed in MHz or MT/s
    bus_speed = None
    speed_match = re.search(r"\b([1-9]\d{3})\s*(?:mhz|mt/s|mts)\b", low)
    if not speed_match:
        # Sometimes written like "DDR5 6000" or "DDR4 3200"
        speed_match = re.search(r"\bddr\s*[45]\s*[- ]\s*([2-9]\d{3})\b", low)
    if speed_match:
        bus_speed = f"{speed_match.group(1)}MHz"

    # Exclude laptop / SODIMM / server ECC RAM
    is_laptop = any(k in name.lower() for k in ["laptop", "so-dimm", "sodimm", "notebook"])
    is_server = any(k in name.lower() for k in ["server ram", "rdimm", "lrdimm", "ecc reg"])

    # Normalize model key for cross-store matching
    norm_tokens = re.sub(r"[^a-z0-9]+", " ", name.lower()).strip()
    return {
        "brand": detect_brand(name),
        "ram_type": ram_type,
        "capacity": capacity,
        "is_kit": is_kit,
        "bus_speed": bus_speed,
        "is_laptop": is_laptop,
        "is_server": is_server,
        "normalized_name": norm_tokens,
    }


def is_target_ram(specs: dict[str, Any]) -> bool:
    return (
        specs["ram_type"] in TARGET_TYPES
        and specs["capacity"] in TARGET_CAPACITIES
        and not specs["is_laptop"]
        and not specs["is_server"]
    )


def scrape_startech(session: requests.Session, include_all_status: bool = False) -> list[dict[str, Any]]:
    """Scrape Desktop RAM from Star Tech."""
    base_url = "https://www.startech.com.bd/component/ram"
    status_param = "" if include_all_status else "filter_status=7&"
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, 15):
        url = f"{base_url}?{status_param}page={page}"
        html = fetch_html(session, url)
        soup = BeautifulSoup(html, "html.parser")
        items = soup.select(".p-item")
        if not items:
            break

        new_on_page = 0
        for it in items:
            name_el = it.select_one(".p-item-name a")
            if not name_el:
                continue
            name = name_el.get_text(" ", strip=True)
            prod_url = urljoin("https://www.startech.com.bd", name_el.get("href", ""))
            if prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            short_desc = ""
            desc_el = it.select_one(".short-description")
            if desc_el:
                short_desc = desc_el.get_text(" ", strip=True)

            price_el = it.select_one(".p-item-price")
            price = None
            regular_price = None
            stock = "In Stock"
            if price_el:
                new_span = price_el.select_one(".price-new")
                old_span = price_el.select_one(".price-old")
                if new_span:
                    price = parse_price(new_span.get_text(" ", strip=True))
                    if old_span:
                        regular_price = parse_price(old_span.get_text(" ", strip=True))
                else:
                    ptxt = price_el.get_text(" ", strip=True)
                    low_p = ptxt.lower()
                    if "out of stock" in low_p:
                        stock = "Out of Stock"
                    elif "up coming" in low_p or "upcoming" in low_p:
                        stock = "Up Coming"
                    elif "pre order" in low_p:
                        stock = "Pre Order"
                    elif "tba" in low_p:
                        stock = "TBA"
                    else:
                        price = parse_price(ptxt)

            actions_el = it.select_one(".actions")
            if actions_el:
                atxt = actions_el.get_text(" ", strip=True).lower()
                if "out of stock" in atxt:
                    stock = "Out of Stock"
                elif "up coming" in atxt or "upcoming" in atxt:
                    stock = "Up Coming"
                elif "pre order" in atxt:
                    stock = "Pre Order"

            specs = parse_ram_specs(name, short_desc)
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": "Star Tech",
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price if regular_price and regular_price != price else None,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        # Check if there is a next page link
        pag_text = " ".join(x.get_text(strip=True).lower() for x in soup.select(".pagination a"))
        if new_on_page == 0 or "next" not in pag_text:
            break
        time.sleep(0.6)

    return products


def scrape_potakait(session: requests.Session) -> list[dict[str, Any]]:
    """Scrape Desktop RAM from Potaka IT."""
    base_url = "https://potakait.com/desktop-ram"
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, 10):
        url = f"{base_url}?limit=100&page={page}"
        html = fetch_html(session, url)
        soup = BeautifulSoup(html, "html.parser")
        items = soup.select(".product-item")
        if not items:
            break

        new_on_page = 0
        for it in items:
            name_el = it.select_one(".title a")
            if not name_el:
                continue
            name = name_el.get_text(" ", strip=True)
            prod_url = urljoin("https://potakait.com", name_el.get("href", ""))
            if prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            short_desc = ""
            desc_el = it.select_one(".product-info__short")
            if desc_el:
                short_desc = desc_el.get_text(" ", strip=True)

            # Price extraction: handle sale vs regular
            price = None
            regular_price = None
            price_info = it.select_one(".price-info")
            if price_info:
                new_p = price_info.select_one(".price-new, .special-price")
                old_p = price_info.select_one(".price-old, .old-price")
                if new_p:
                    price = parse_price(new_p.get_text(" ", strip=True))
                    if old_p:
                        regular_price = parse_price(old_p.get_text(" ", strip=True))
                else:
                    p_tags = price_info.select("p.price, span.price, .price")
                    if p_tags:
                        vals = [parse_price(p.get_text(" ", strip=True)) for p in p_tags]
                        vals = [v for v in vals if v is not None]
                        if vals:
                            price = min(vals)
                            if len(vals) > 1 and max(vals) != price:
                                regular_price = max(vals)

            full_text_low = it.get_text(" ", strip=True).lower()
            if "out of stock" in full_text_low:
                stock = "Out of Stock"
            elif "pre order" in full_text_low or "pre-order" in full_text_low:
                stock = "Pre Order"
            elif "upcoming" in full_text_low or "up coming" in full_text_low:
                stock = "Up Coming"
            elif price is None:
                stock = "TBA"
            else:
                stock = "In Stock"

            specs = parse_ram_specs(name, short_desc)
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": "Potaka IT",
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price if regular_price and regular_price != price else None,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        pag_text = " ".join(x.get_text(strip=True).lower() for x in soup.select(".pagination a"))
        if new_on_page == 0 or "next" not in pag_text:
            break
        time.sleep(0.6)

    return products


def scrape_ryans(session: requests.Session) -> list[dict[str, Any]]:
    """Scrape Desktop RAM from Ryans Computers."""
    base_url = "https://www.ryans.com/category/desktop-component-desktop-ram"
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, 10):
        url = f"{base_url}?limit=100&page={page}"
        html = fetch_html(session, url)
        soup = BeautifulSoup(html, "html.parser")
        items = soup.select(".category-single-product")
        if not items:
            break

        new_on_page = 0
        for it in items:
            list_a = it.select_one(".list-view-text a[href]")
            grid_a = it.select_one(".grid-view-text a[href]")
            link_el = list_a or grid_a
            if not link_el:
                continue

            prod_url = urljoin("https://www.ryans.com", link_el.get("href", ""))
            if prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            # Prefer full untruncated name from list-view-text or tooltip title
            name = ""
            if list_a:
                name = list_a.get_text(" ", strip=True)
            if not name and grid_a and grid_a.get("title"):
                name = grid_a["title"].split("<br>")[0].strip()
            if not name and grid_a:
                name = grid_a.get_text(" ", strip=True)

            # Price extraction
            price = None
            regular_price = None
            pr_el = it.select_one(".pr-text")
            if pr_el:
                price = parse_price(pr_el.get_text(" ", strip=True))
            sp_el = it.select_one(".sp-text")
            if sp_el:
                reg = parse_price(sp_el.get_text(" ", strip=True))
                if reg and price and reg > price:
                    regular_price = reg

            full_text_low = it.get_text(" ", strip=True).lower()
            if "out of stock" in full_text_low:
                stock = "Out of Stock"
            elif "upcoming" in full_text_low or "coming soon" in full_text_low:
                stock = "Up Coming"
            elif "pre order" in full_text_low or "pre-order" in full_text_low:
                stock = "Pre Order"
            elif price is None:
                stock = "Call / TBA"
            else:
                stock = "In Stock"

            specs = parse_ram_specs(name, "")
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": "Ryans",
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price if regular_price and regular_price != price else None,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        next_links = [
            a.get_text(strip=True)
            for a in soup.select(".pagination a")
            if a.get_text(strip=True) in ("›", "Next", "next", "»")
        ]
        if new_on_page == 0 or not next_links:
            break
        time.sleep(0.6)

    return products


def clean_url(url: str) -> str:
    """Strip noisy pagination query strings like ?limit=100 from canonical product URLs."""
    return url.split("?")[0].rstrip("/")


def scrape_opencart_store(
    session: requests.Session,
    store_name: str,
    base_url: str,
    origin: str,
    max_pages: int = 10,
) -> list[dict[str, Any]]:
    """Shared scraper for OpenCart/Journal3 stores (Skyland, UltraTech, UCC)."""
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, max_pages + 1):
        url = f"{base_url}?limit=100&page={page}"
        html = fetch_html(session, url)
        soup = BeautifulSoup(html, "html.parser")
        items = soup.select(".product-layout")
        if not items:
            break

        new_on_page = 0
        for it in items:
            name_el = it.select_one(".name a, .caption h4 a, h4 a")
            if not name_el:
                continue
            name = name_el.get_text(" ", strip=True)
            prod_url = clean_url(urljoin(origin, name_el.get("href", "")))
            if not prod_url or prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            desc_el = it.select_one(".description, .caption ul")
            short_desc = desc_el.get_text(" ", strip=True) if desc_el else ""

            price = None
            regular_price = None
            price_el = it.select_one(".price")
            if price_el:
                new_p = price_el.select_one(".price-new")
                old_p = price_el.select_one(".price-old")
                normal_p = price_el.select_one(".price-normal")
                if new_p:
                    price = parse_price(new_p.get_text(" ", strip=True))
                    if old_p:
                        regular_price = parse_price(old_p.get_text(" ", strip=True))
                elif normal_p:
                    price = parse_price(normal_p.get_text(" ", strip=True))
                else:
                    # Drop tax line if present
                    ptxt = price_el.get_text(" ", strip=True)
                    ptxt = re.sub(r"ex\s*tax.*$", "", ptxt, flags=re.I)
                    price = parse_price(ptxt)

            classes = " ".join(it.get("class", [])).lower()
            full_text_low = it.get_text(" ", strip=True).lower()
            if "out-of-stock" in classes or "out of stock" in full_text_low:
                stock = "Out of Stock"
            elif "pre-order" in classes or "pre order" in full_text_low or "pre-order" in full_text_low:
                stock = "Pre Order"
            elif "upcoming" in full_text_low or "up coming" in full_text_low:
                stock = "Up Coming"
            elif price is None:
                stock = "TBA"
            else:
                stock = "In Stock"

            specs = parse_ram_specs(name, short_desc)
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": store_name,
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price if regular_price and regular_price != price else None,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        pag_texts = {a.get_text(strip=True) for a in soup.select(".pagination a")}
        has_next = any(t in pag_texts for t in (">", ">|", "Next", "next", "»")) or str(page + 1) in pag_texts
        if new_on_page == 0 or not has_next:
            break
        time.sleep(0.5)

    return products


def scrape_techland(session: requests.Session) -> list[dict[str, Any]]:
    """Scrape Desktop RAM from TechLand BD."""
    base_url = "https://www.techlandbd.com/pc-components/shop-desktop-ram"
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, 25):
        url = f"{base_url}?page={page}"
        html = fetch_html(session, url)
        soup = BeautifulSoup(html, "html.parser")
        items = soup.select(".products-list__item")
        if not items:
            break

        new_on_page = 0
        for it in items:
            link_el = None
            for a in it.find_all("a", href=True):
                if a.get_text(strip=True):
                    link_el = a
                    break
            if not link_el:
                continue
            name = link_el.get_text(" ", strip=True)
            prod_url = clean_url(urljoin("https://www.techlandbd.com", link_el["href"]))
            if not prod_url or prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            # Extract prices (exclude "Save: ৳..." badges)
            sale_el = it.select_one(".text-red-600")
            old_el = it.select_one(".line-through")
            price = parse_price(sale_el.get_text(" ", strip=True)) if sale_el else None
            regular_price = parse_price(old_el.get_text(" ", strip=True)) if old_el else None
            if price is None:
                # Fallback: any short text element with ৳ that isn't a save badge
                for tag in it.find_all(["div", "span", "p"]):
                    txt = tag.get_text(" ", strip=True)
                    if "৳" in txt and "save" not in txt.lower() and len(txt) <= 18:
                        val = parse_price(txt)
                        if val is not None:
                            price = val
                            break

            full_text_low = it.get_text(" ", strip=True).lower()
            if "out of stock" in full_text_low or "sold out" in full_text_low:
                stock = "Out of Stock"
            elif "pre order" in full_text_low or "pre-order" in full_text_low:
                stock = "Pre Order"
            elif "upcoming" in full_text_low or "up coming" in full_text_low:
                stock = "Up Coming"
            elif price is None:
                stock = "TBA"
            else:
                stock = "In Stock"

            specs = parse_ram_specs(name, full_text_low)
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": "TechLand",
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price if regular_price and regular_price != price else None,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        if new_on_page == 0:
            break
        time.sleep(0.45)

    return products


def scrape_pcbstore(session: requests.Session) -> list[dict[str, Any]]:
    """Scrape Desktop RAM from PCB Store."""
    base_url = "https://pcbstore.com.bd/pc-components/desktop-ram"
    products: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for page in range(1, 30):
        url = f"{base_url}?page={page}"
        try:
            html = fetch_html(session, url)
        except RuntimeError as exc:
            if "404" in str(exc):
                break
            raise
        soup = BeautifulSoup(html, "html.parser")
        links = [
            a
            for a in soup.find_all("a", href=True)
            if "/product/" in a["href"] and a.get_text(strip=True)
        ]
        if not links:
            break

        new_on_page = 0
        for a in links:
            prod_url = clean_url(urljoin("https://pcbstore.com.bd", a["href"]))
            if not prod_url or prod_url in seen_urls:
                continue
            seen_urls.add(prod_url)
            new_on_page += 1

            name = a.get_text(" ", strip=True)
            card = a.parent.parent if a.parent and a.parent.parent else a.parent
            card_text = card.get_text(" ", strip=True) if card else name
            low_card = card_text.lower()

            # Extract exact current price vs crossed-out old price from DOM classes
            price = None
            regular_price = None
            old_el = card.select_one(".line-through") if card else None
            if old_el:
                regular_price = parse_price(old_el.get_text("", strip=True))
            # Current price is inside the non-line-through text-theme span
            cur_candidates = []
            if card:
                for el in card.select(".text-theme"):
                    cls = el.get("class", [])
                    if "line-through" in cls:
                        continue
                    txt = el.get_text("", strip=True)
                    if "৳" in txt:
                        val = parse_price(txt)
                        if val is not None:
                            cur_candidates.append(val)
            if cur_candidates:
                price = cur_candidates[-1]
            elif old_el is None:
                raw_prices = re.findall(r"৳\s*([\d,]+)", card_text)
                vals = [int(x.replace(",", "")) for x in raw_prices if int(x.replace(",", "")) >= 500]
                if vals:
                    price = vals[-1]
            if regular_price and price and regular_price == price:
                regular_price = None

            if "out of stock" in low_card or "stock out" in low_card or "sold out" in low_card:
                stock = "Out of Stock"
            elif "pre order" in low_card or "pre-order" in low_card:
                stock = "Pre Order"
            elif "upcoming" in low_card or "up coming" in low_card:
                stock = "Up Coming"
            elif "add to cart" not in low_card:
                stock = "TBA"
            else:
                stock = "In Stock"

            specs = parse_ram_specs(name, "")
            if not is_target_ram(specs):
                continue

            products.append(
                {
                    "store": "PCB Store",
                    "name": name,
                    "brand": specs["brand"],
                    "ram_type": specs["ram_type"],
                    "capacity": specs["capacity"],
                    "kit_info": "Kit" if specs["is_kit"] else "Single",
                    "bus_speed": specs["bus_speed"] or "N/A",
                    "price": price,
                    "regular_price": regular_price,
                    "stock": stock,
                    "url": prod_url,
                }
            )

        if new_on_page == 0:
            break
        time.sleep(0.45)

    return products


def save_csv_snapshot(products: list[dict[str, Any]], date_str: str) -> Path:
    SNAPSHOT_DIR.mkdir(parents=True, exist_ok=True)
    csv_path = SNAPSHOT_DIR / f"ram_prices_{date_str}.csv"
    fieldnames = [
        "date",
        "store",
        "ram_type",
        "capacity",
        "kit_info",
        "bus_speed",
        "brand",
        "name",
        "price",
        "regular_price",
        "stock",
        "url",
    ]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for p in products:
            row = {k: p.get(k, "") for k in fieldnames}
            row["date"] = date_str
            writer.writerow(row)
    return csv_path


def load_history() -> dict[str, Any]:
    if HISTORY_FILE.exists():
        with HISTORY_FILE.open("r", encoding="utf-8") as f:
            return json.load(f)
    return {"dates": [], "products": {}}


def update_history(products: list[dict[str, Any]], date_str: str, timestamp_str: str) -> dict[str, Any]:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    history = load_history()
    if date_str not in history["dates"]:
        history["dates"].append(date_str)
        history["dates"].sort()

    for p in products:
        key = p["url"].rstrip("/")
        entry = history["products"].setdefault(
            key,
            {
                "store": p["store"],
                "name": p["name"],
                "brand": p["brand"],
                "ram_type": p["ram_type"],
                "capacity": p["capacity"],
                "kit_info": p["kit_info"],
                "bus_speed": p["bus_speed"],
                "url": p["url"],
                "history": {},
            },
        )
        # Keep metadata fresh
        entry["name"] = p["name"]
        entry["brand"] = p["brand"]
        entry["bus_speed"] = p["bus_speed"]
        entry["kit_info"] = p["kit_info"]
        entry["history"][date_str] = {
            "price": p["price"],
            "regular_price": p["regular_price"],
            "stock": p["stock"],
            "updated_at": timestamp_str,
        }

    with HISTORY_FILE.open("w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)
    return history


def sort_products(products: list[dict[str, Any]]) -> list[dict[str, Any]]:
    cap_order = {"8GB": 0, "16GB": 1, "32GB": 2}

    def sort_key(p: dict[str, Any]):
        in_stock_rank = 0 if p["stock"] == "In Stock" and p["price"] is not None else 1
        price_val = p["price"] if p["price"] is not None else 9_999_999
        return (
            p["ram_type"] or "ZZ",
            cap_order.get(p["capacity"], 9),
            in_stock_rank,
            price_val,
            p["store"],
            p["name"],
        )

    return sorted(products, key=sort_key)


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape DDR4/DDR5 8GB/16GB/32GB RAM prices from 8 BD stores.")
    parser.add_argument(
        "--include-all-startech",
        action="store_true",
        help="Include out-of-stock / upcoming Star Tech listings too (default: In Stock only).",
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="Override snapshot date (YYYY-MM-DD). Useful for testing multi-day history.",
    )
    parser.add_argument(
        "--no-reports",
        action="store_true",
        help="Only scrape and save snapshots without rebuilding Excel/HTML reports.",
    )
    args = parser.parse_args()

    now = datetime.now()
    date_str = args.date or now.strftime("%Y-%m-%d")
    timestamp_str = now.strftime("%Y-%m-%d %H:%M:%S")

    session = requests.Session()
    all_products: list[dict[str, Any]] = []

    print(f"[{timestamp_str}] Starting RAM price scrape for date: {date_str}")

    for label, fn in [
        ("Star Tech", lambda: scrape_startech(session, include_all_status=args.include_all_startech)),
        ("Potaka IT", lambda: scrape_potakait(session)),
        ("Ryans", lambda: scrape_ryans(session)),
        ("TechLand", lambda: scrape_techland(session)),
        (
            "Skyland",
            lambda: scrape_opencart_store(
                session, "Skyland", "https://www.skyland.com.bd/desktop-ram", "https://www.skyland.com.bd"
            ),
        ),
        ("PCB Store", lambda: scrape_pcbstore(session)),
        (
            "UltraTech",
            lambda: scrape_opencart_store(
                session, "UltraTech", "https://www.ultratech.com.bd/ram", "https://www.ultratech.com.bd"
            ),
        ),
        (
            "UCC",
            lambda: scrape_opencart_store(
                session, "UCC", "https://www.ucc.com.bd/desktop-ram", "https://www.ucc.com.bd"
            ),
        ),
    ]:
        print(f"  -> Scraping {label}...", flush=True)
        try:
            items = fn()
            in_stock = sum(1 for x in items if x["stock"] == "In Stock" and x["price"])
            print(f"     Found {len(items)} DDR4/DDR5 8GB/16GB/32GB items ({in_stock} in stock)")
            all_products.extend(items)
        except Exception as exc:
            print(f"     ERROR scraping {label}: {exc}")

    all_products = sort_products(all_products)

    csv_path = save_csv_snapshot(all_products, date_str)
    history = update_history(all_products, date_str, timestamp_str)

    print(f"\nTotal scraped: {len(all_products)} products")
    print(f"Saved CSV snapshot: {csv_path}")
    print(f"Updated history:    {HISTORY_FILE} ({len(history['dates'])} date(s): {', '.join(history['dates'])})")

    if not args.no_reports:
        from generate_reports import build_excel_report, build_html_dashboard

        # Always rebuild the HTML dashboard first so it never gets blocked by an open Excel file.
        html_path = build_html_dashboard(history, date_str)
        print(f"Built HTML dashboard: {html_path}")
        xlsx_dated, xlsx_latest = build_excel_report(history, date_str)
        print(f"Built Excel (dated):  {xlsx_dated}")
        if xlsx_latest is not None:
            print(f"Built Excel (latest): {xlsx_latest}")


if __name__ == "__main__":
    main()
