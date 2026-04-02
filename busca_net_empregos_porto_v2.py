#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Varredura de vagas no Net-Empregos usando Selenium.

Melhorias desta versão:
- usa Selenium para carregar o HTML já renderizado pelo navegador
- tenta extrair os campos usando as classes observadas no site:
    * título/link:  class="oferta-link"
    * data:         class="flaticon-calendar"
    * localidade:   class="flaticon-pin"
- filtra apenas vagas cuja localidade contenha "Porto"
- filtra apenas vagas publicadas nos últimos 5 dias
- grava Excel com as colunas:
    * Nome da vaga
    * Data da vaga
    * Localidade
    * Link da vaga
    * Palavra-chave encontrada

Dependências:
    pip install selenium beautifulsoup4 openpyxl

Observações:
- Requer Google Chrome instalado.
- Selenium 4.6+ normalmente já resolve o driver automaticamente via Selenium Manager.
"""

from __future__ import annotations

import re
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Optional
from urllib.parse import quote_plus, urljoin

from bs4 import BeautifulSoup, Tag
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


BASE_URL = "https://www.net-empregos.com"
SEARCH_URL = f"{BASE_URL}/pesquisa-empregos.asp"
OUTPUT_FILE = "vagas_net_empregos_porto_v2.xlsx"
DAYS_BACK = 5
MAX_PAGES_PER_KEYWORD = 8
LOAD_WAIT_SECONDS = 12
REQUEST_DELAY_SECONDS = 1.2

# Mantive a lista mais ampla para aumentar recall.
KEYWORDS = [
    "rececionista",
    "recepcionista",
    "rececionista clínica",
    "recepcionista clínica",
    "gestora de pacientes",
    "gestor de pacientes",
    "assistente administrativa",
    "administrativa clínica",
    "assistente de clínica",
    "secretária clínica",
    "front office",
    "front desk",
    "assistente financeira",
    "atendimento ao cliente",
]

# Por defeito, filtra estritamente apenas Porto.
# Se depois quiseres expandir para Grande Porto, troca para uma lista maior.
ALLOWED_LOCATIONS = ["porto"]


@dataclass
class Job:
    title: str
    posted_date: datetime
    location: str
    link: str
    keyword: str


def normalize_text(text: str) -> str:
    text = text or ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"\s+", " ", text).strip().lower()
    return text


def location_matches(location: str) -> bool:
    norm = normalize_text(location)
    return any(term in norm for term in ALLOWED_LOCATIONS)


def parse_date(value: str) -> Optional[datetime]:
    value = (value or "").strip()
    match = re.search(r"(\d{1,2}[/-]\d{1,2}[/-]\d{4})", value)
    if not match:
        return None

    raw = match.group(1).replace("/", "-")
    for fmt in ("%d-%m-%Y", "%d-%m-%y"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            pass
    return None


def is_recent(dt: datetime, days_back: int = DAYS_BACK) -> bool:
    today = datetime.now()
    cutoff = today - timedelta(days=days_back)
    return dt.date() >= cutoff.date()


def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip()


def first_text_after_icon(icon_tag: Optional[Tag]) -> str:
    if not icon_tag:
        return ""

    # 1) Ir buscando texto nos irmãos seguintes
    for sibling in icon_tag.next_siblings:
        if isinstance(sibling, str):
            text = clean_text(sibling)
            if text:
                return text
        elif isinstance(sibling, Tag):
            text = clean_text(sibling.get_text(" ", strip=True))
            if text:
                return text

    # 2) Fallback: usa o texto do pai removendo o próprio ícone
    parent = icon_tag.parent if isinstance(icon_tag.parent, Tag) else None
    if parent:
        text = clean_text(parent.get_text(" ", strip=True))
        text = re.sub(r"^(Data|Localidade|Distrito)\s*:?\s*", "", text, flags=re.I)
        return text

    return ""


def find_offer_container(anchor: Tag) -> Tag:
    current = anchor
    best = anchor
    for _ in range(6):
        if not isinstance(current, Tag) or current.parent is None or not isinstance(current.parent, Tag):
            break
        current = current.parent
        has_calendar = current.select_one(".flaticon-calendar") is not None
        has_pin = current.select_one(".flaticon-pin") is not None
        if has_calendar or has_pin:
            best = current
        if has_calendar and has_pin:
            return current
    return best


def extract_jobs_from_html(html: str, keyword: str) -> list[Job]:
    soup = BeautifulSoup(html, "html.parser")
    jobs: list[Job] = []
    seen_links: set[str] = set()

    anchors = soup.select("a.oferta-link[href]")

    for anchor in anchors:
        href = (anchor.get("href") or "").strip()
        if not href:
            continue

        full_link = urljoin(BASE_URL, href.split("#")[0])
        if full_link in seen_links:
            continue

        title = clean_text(anchor.get_text(" ", strip=True))
        if not title:
            continue

        container = find_offer_container(anchor)
        calendar_icon = container.select_one(".flaticon-calendar")
        pin_icon = container.select_one(".flaticon-pin")

        date_text = first_text_after_icon(calendar_icon)
        location_text = first_text_after_icon(pin_icon)

        # fallbacks quando o texto vem misturado
        if not date_text:
            container_text = clean_text(container.get_text(" ", strip=True))
            m = re.search(r"(\d{1,2}[/-]\d{1,2}[/-]\d{4})", container_text)
            if m:
                date_text = m.group(1)

        if not location_text:
            container_text = clean_text(container.get_text(" ", strip=True))
            # tenta apanhar algo depois de Porto ou em campos usuais
            m = re.search(r"(?:Localidade|Distrito)?\s*:?\s*([A-Za-zÀ-ÿ\- ]*Porto[A-Za-zÀ-ÿ\- ]*)", container_text, flags=re.I)
            if m:
                location_text = clean_text(m.group(1))

        posted_date = parse_date(date_text)
        if not posted_date or not is_recent(posted_date):
            continue

        if not location_text or not location_matches(location_text):
            continue

        seen_links.add(full_link)
        jobs.append(
            Job(
                title=title,
                posted_date=posted_date,
                location=location_text,
                link=full_link,
                keyword=keyword,
            )
        )

    return jobs


def build_search_url(keyword: str, page: int) -> str:
    return f"{SEARCH_URL}?chaves={quote_plus(keyword)}&page={page}"


def make_driver(headless: bool = True) -> webdriver.Chrome:
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1600,1200")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--lang=pt-PT")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )

    try:
        return webdriver.Chrome(options=options)
    except Exception:
        # fallback explícito para alguns ambientes Windows
        return webdriver.Chrome(service=Service(), options=options)


def load_search_page(driver: webdriver.Chrome, url: str) -> str:
    driver.get(url)
    try:
        WebDriverWait(driver, LOAD_WAIT_SECONDS).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "a.oferta-link"))
        )
    except TimeoutException:
        # ainda assim devolve o HTML atual para permitir diagnóstico / fallback
        pass
    time.sleep(1.0)
    return driver.page_source


def collect_jobs() -> list[Job]:
    collected: dict[str, Job] = {}
    driver = make_driver(headless=True)

    try:
        for keyword in KEYWORDS:
            print(f"\n[INFO] Keyword: {keyword}")
            empty_streak = 0

            for page in range(1, MAX_PAGES_PER_KEYWORD + 1):
                url = build_search_url(keyword, page)
                print(f"  - a abrir: {url}")

                try:
                    html = load_search_page(driver, url)
                    page_jobs = extract_jobs_from_html(html, keyword)
                except WebDriverException as exc:
                    print(f"[WARN] Falha ao carregar a página {page} da keyword '{keyword}': {exc}")
                    break

                print(f"    encontrados na página: {len(page_jobs)}")

                if not page_jobs:
                    empty_streak += 1
                    if empty_streak >= 2:
                        break
                else:
                    empty_streak = 0

                for job in page_jobs:
                    if job.link not in collected:
                        collected[job.link] = job
                        print(
                            f"      ✓ {job.posted_date.strftime('%d-%m-%Y')} | "
                            f"{job.location} | {job.title}"
                        )

                time.sleep(REQUEST_DELAY_SECONDS)
    finally:
        driver.quit()

    jobs = list(collected.values())
    jobs.sort(key=lambda j: (j.posted_date, j.title.lower()), reverse=True)
    return jobs


def save_to_excel(jobs: list[Job], output_file: str = OUTPUT_FILE) -> str:
    wb = Workbook()
    ws = wb.active
    ws.title = "Vagas Porto"

    headers = [
        "Nome da vaga",
        "Data da vaga",
        "Localidade",
        "Link da vaga",
        "Palavra-chave",
    ]
    ws.append(headers)

    for job in jobs:
        ws.append(
            [
                job.title,
                job.posted_date.strftime("%d-%m-%Y"),
                job.location,
                job.link,
                job.keyword,
            ]
        )

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=5):
        row[0].alignment = Alignment(vertical="top", wrap_text=True)
        row[1].alignment = Alignment(horizontal="center", vertical="top")
        row[2].alignment = Alignment(vertical="top", wrap_text=True)
        row[3].alignment = Alignment(vertical="top", wrap_text=True)
        row[4].alignment = Alignment(vertical="top", wrap_text=True)
        row[3].hyperlink = row[3].value
        row[3].style = "Hyperlink"

    widths = {
        1: 55,
        2: 16,
        3: 24,
        4: 90,
        5: 24,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{max(ws.max_row, 2)}"
    wb.save(output_file)
    return output_file


def main() -> int:
    print("[INFO] Início da varredura Selenium no Net-Empregos...")
    jobs = collect_jobs()
    print(f"\n[INFO] Total de vagas válidas encontradas: {len(jobs)}")
    output = save_to_excel(jobs)
    print(f"[OK] Excel criado: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
