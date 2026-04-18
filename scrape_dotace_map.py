"""
Scrape DotaceEU Mapa projektu list + detail pages into Excel.

Uses ``/Ajax-pages/DotaceMapaVseMapa`` (same query string as the filtered map URL;
the on-page ``ProjectSearchFeed`` button is not used — the map script loads JSON from
``#js-result`` and list rows via ``?list=id,id,...``) for all project IDs, then
batched list HTML, then GET each project detail page.
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import time
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import httpx
from bs4 import BeautifulSoup
from openpyxl import load_workbook

DEFAULT_MAP_URL = (
    "https://www.dotaceeu.cz/cs/statistiky-a-analyzy/mapa-projektu"
    "?search=&Theme=3&region=CZ041&period=20072013&city=0&program=0"
    "&priorAx=0&Grnt=0&rok=0&KODSTR=0"
)
BASE = "https://www.dotaceeu.cz"
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36"

# Excel column order (1-based in plan; 0-based here)
COL_KEYS = [
    "programove_obdobi",
    "region",
    "evropsky_fond",
    "operacni_program",
    "registracni_cislo",
    "zahajeni",
    "ukonceni",
    "tema",
    "anotace",
    "dotace_eu",
    "verejne_cr",
    "celkova_castka",
    "nazev",
]


def fold_cs(s: str) -> str:
    s = unicodedata.normalize("NFD", s or "")
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower().strip()


def norm_label(s: str) -> str:
    return fold_cs(s.rstrip(":").strip())


def parse_cz_date(s: str) -> datetime | None:
    s = (s or "").strip()
    if not s:
        return None
    m = re.match(r"(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})", s)
    if not m:
        return None
    d, mo, y = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    try:
        return datetime(y, mo, d)
    except ValueError:
        return None


def money_from_td(td: Any) -> str:
    parts = []
    for x in td.stripped_strings:
        t = x.replace("\xa0", " ").replace("\u202f", " ").strip()
        if t:
            parts.append(t)
    return " ".join(parts)


def parse_detail(html: str) -> dict[str, Any]:
    soup = BeautifulSoup(html, "html.parser")
    row: dict[str, Any] = {k: None for k in COL_KEYS}

    h1 = soup.select_one("div.col-12.detail.underline h1") or soup.select_one("h1")
    row["nazev"] = h1.get_text(strip=True) if h1 else None

    main_tbl = None
    for tbl in soup.select("table.detail-table"):
        cls = tbl.get("class") or []
        if "graph-legend" in cls:
            continue
        main_tbl = tbl
        break

    if main_tbl:
        for tr in main_tbl.select("tr"):
            tds = tr.find_all("td")
            if len(tds) < 2:
                continue
            label = norm_label(tds[0].get_text(" ", strip=True))
            val_cell = tds[1]

            if label.startswith("programove obdobi"):
                row["programove_obdobi"] = val_cell.get_text(" ", strip=True)
            elif label.startswith("region"):
                row["region"] = val_cell.get_text(" ", strip=True)
            elif label.startswith("evropsky fond"):
                row["evropsky_fond"] = val_cell.get_text(" ", strip=True)
            elif label.startswith("operacni program"):
                row["operacni_program"] = val_cell.get_text(" ", strip=True)
            elif label.startswith("registracni cislo"):
                row["registracni_cislo"] = val_cell.get_text(" ", strip=True)
            elif label.startswith("zahajeni projektu"):
                row["zahajeni"] = parse_cz_date(val_cell.get_text(" ", strip=True))
            elif label.startswith("ukonceni projektu"):
                row["ukonceni"] = parse_cz_date(val_cell.get_text(" ", strip=True))
            elif label.startswith("tema projektu"):
                row["tema"] = val_cell.get_text(" ", strip=True)

    fin = soup.select_one("table.graph-legend.detail-table")
    if fin:
        for tr in fin.select("tr"):
            tds = tr.find_all("td")
            if len(tds) < 3:
                continue
            lab = norm_label(tds[1].get_text(" ", strip=True))
            amt = money_from_td(tds[2])
            if "dotace eu" in lab or lab.startswith("vyse dotace"):
                row["dotace_eu"] = amt
            elif "verejne zdroje" in lab:
                row["verejne_cr"] = amt
            elif "celkova castka" in lab:
                row["celkova_castka"] = amt

    col = soup.select_one("div.col-12.col-md-7.position-static")
    if col:
        best = ""
        for p in col.select("p"):
            t = p.get_text(" ", strip=True)
            if len(t) > len(best):
                best = t
        row["anotace"] = best or None

    return row


def query_string_from_map_url(map_url: str) -> str:
    p = urlparse(map_url.strip())
    if not p.query:
        raise ValueError("Map URL must include query string with filters, e.g. Theme=3&region=...")
    return p.query


def fetch_geo_ids(client: httpx.Client, qs: str) -> list[dict[str, Any]]:
    r = client.get(f"/Ajax-pages/DotaceMapaVseMapa?{qs}")
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    el = soup.select_one("#js-result")
    if not el:
        raise RuntimeError("Missing #js-result in DotaceMapaVseMapa response")
    return json.loads(el.get_text().strip())


def fetch_detail_links_batched(
    client: httpx.Client, ids: list[str], batch_size: int, max_links: int = 0
) -> list[str]:
    links: list[str] = []
    for i in range(0, len(ids), batch_size):
        chunk = ids[i : i + batch_size]
        qse = ",".join(chunk)
        r = client.get(f"/Ajax-pages/DotaceMapaVseMapa?list={qse}")
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")
        for li in soup.select("li.js-ajax-item"):
            a = li.select_one('a[href^="/cs/statistiky-a-analyzy/mapa-projektu/"]')
            if a and a.get("href"):
                links.append(a["href"])
        logging.info(
            "list batch %s-%s: %s detail links",
            i,
            i + len(chunk),
            len(soup.select("li.js-ajax-item")),
        )
        if max_links and len(links) >= max_links:
            return links[:max_links]
    return links


def row_to_excel_tuple(d: dict[str, Any]) -> tuple[Any, ...]:
    return (
        d["programove_obdobi"],
        d["region"],
        d["evropsky_fond"],
        d["operacni_program"],
        d["registracni_cislo"],
        d["zahajeni"],
        d["ukonceni"],
        d["tema"],
        d["anotace"],
        d["dotace_eu"],
        d["verejne_cr"],
        d["celkova_castka"],
        d["nazev"],
    )


def merge_workbook(
    input_path: Path,
    output_path: Path,
    rows: list[dict[str, Any]],
    overwrite: bool,
) -> tuple[int, int, int, int]:
    wb = load_workbook(input_path)
    ws = wb.active
    existing: set[str] = set()
    max_row = ws.max_row
    for r in range(2, max_row + 1):
        v = ws.cell(r, 5).value
        if v is not None:
            existing.add(str(v).strip())

    added = 0
    updated = 0
    skipped = 0
    errors = 0
    next_row = max_row + 1
    date_fmt = "mm-dd-yy"

    reg_to_row: dict[str, int] = {}
    for r in range(2, max_row + 1):
        v = ws.cell(r, 5).value
        if v is not None:
            reg_to_row[str(v).strip()] = r

    for d in rows:
        reg = (d.get("registracni_cislo") or "").strip()
        if not reg:
            errors += 1
            logging.warning("row without registrační číslo, název=%s", d.get("nazev"))
            continue
        if reg in existing and not overwrite:
            skipped += 1
            continue

        tup = row_to_excel_tuple(d)
        target_row = reg_to_row.get(reg) if overwrite and reg in reg_to_row else None
        if target_row is None:
            target_row = next_row
            next_row += 1
            existing.add(reg)
            reg_to_row[reg] = target_row
            added += 1
        else:
            updated += 1

        for c, val in enumerate(tup, start=1):
            cell = ws.cell(target_row, c)
            if c in (6, 7) and isinstance(val, datetime):
                cell.value = val
                cell.number_format = date_fmt
            else:
                cell.value = val

    wb.save(output_path)
    return added, updated, skipped, errors


def main() -> None:
    ap = argparse.ArgumentParser(description="Scrape DotaceEU map projects into Excel.")
    ap.add_argument(
        "--url",
        default=DEFAULT_MAP_URL,
        help="Full map URL including query (filters).",
    )
    ap.add_argument(
        "--input",
        type=Path,
        default=Path("dotace eu_karlovarsky kraj_2007-2013.xlsx"),
        help="Input Excel path.",
    )
    ap.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output Excel (default: input stem + _filled.xlsx).",
    )
    ap.add_argument("--limit", type=int, default=0, help="Max detail pages (0 = all).")
    ap.add_argument("--batch-size", type=int, default=100, help="IDs per list request (max ~200).")
    ap.add_argument("--delay", type=float, default=0.35, help="Seconds between detail GETs.")
    ap.add_argument("--overwrite", action="store_true", help="Do not skip existing registrační číslo.")
    ap.add_argument("--log", type=Path, default=Path("scrape_dotace_errors.log"))
    ap.add_argument("-v", action="store_true", help="Verbose logging.")
    args = ap.parse_args()

    logging.basicConfig(
        level=logging.DEBUG if args.v else logging.INFO,
        format="%(levelname)s %(message)s",
    )

    out = args.output or args.input.with_name(f"{args.input.stem}_filled{args.input.suffix}")

    qs = query_string_from_map_url(args.url)
    client = httpx.Client(
        base_url=BASE,
        timeout=120.0,
        headers={"User-Agent": USER_AGENT},
        follow_redirects=True,
    )

    try:
        geo = fetch_geo_ids(client, qs)
        logging.info("loaded %s projects from map JSON", len(geo))
        ids = [str(x["id"]) for x in geo]
        list_cap = args.limit if args.limit else 0
        links = fetch_detail_links_batched(client, ids, args.batch_size, max_links=list_cap or 0)
        logging.info("total detail links collected: %s", len(links))
        if not args.limit and len(links) != len(ids):
            logging.warning("link count %s != id count %s", len(links), len(ids))

        # dedupe URLs preserving order
        seen: set[str] = set()
        uniq_links: list[str] = []
        for href in links:
            if href not in seen:
                seen.add(href)
                uniq_links.append(href)
        links = uniq_links

        if args.limit:
            links = links[: args.limit]

        rows: list[dict[str, Any]] = []
        error_lines: list[str] = []

        for idx, href in enumerate(links):
            url = href if href.startswith("http") else BASE + href
            try:
                r = client.get(url)
                r.raise_for_status()
                row = parse_detail(r.text)
                if not row.get("registracni_cislo"):
                    error_lines.append(f"missing reg\t{url}")
                    logging.warning("missing registrační číslo: %s", url)
                else:
                    rows.append(row)
                    logging.info("[%s/%s] %s", idx + 1, len(links), row.get("registracni_cislo"))
            except Exception as e:
                error_lines.append(f"{url}\t{e}")
                logging.exception("failed %s", url)
            if args.delay:
                time.sleep(args.delay)

        added, updated, skipped, err = merge_workbook(args.input, out, rows, args.overwrite)
        logging.info(
            "saved -> %s (added=%s updated=%s skipped=%s parse_errors=%s)",
            out,
            added,
            updated,
            skipped,
            err,
        )

        if error_lines:
            args.log.write_text("\n".join(error_lines), encoding="utf-8")
            logging.info("wrote %s error lines to %s", len(error_lines), args.log)

        reg_set = {r["registracni_cislo"] for r in rows if r.get("registracni_cislo")}
        logging.info("unique registrační čísla scraped this run: %s", len(reg_set))
    finally:
        client.close()


if __name__ == "__main__":
    main()
