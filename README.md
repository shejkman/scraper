# DotaceEU scraper → Excel

Python skript stahuje projekty z mapy na [dotaceeu.cz](https://www.dotaceeu.cz) podle stejných filtrů jako v prohlížeči a zapisuje je do Excelu (.xlsx).

## Rychlý start (jakýkoliv počítač)

```bash
git clone https://github.com/shejkman/scraper.git
cd scraper
python -m pip install -r requirements.txt
python scrape_dotace_map.py
```

Výchozí vstupní soubor je `dotace eu_karlovarsky kraj_2007-2013.xlsx`; výstup se uloží jako `dotace eu_karlovarsky kraj_2007-2013_filled.xlsx`.

## Dokumentace

Kompletní návod v češtině: **[TUTORIAL.md](TUTORIAL.md)** (parametry příkazové řádky, URL mapy, Excel v Cursoru/VS Code).

## Požadavky

- Python 3.10+ (doporučeno)
- Balíčky: `httpx`, `beautifulsoup4`, `openpyxl` (viz `requirements.txt`)

## Licence

Vlastní projekt repository vlastníka — používejte zodpovědně vůči serveru dotaceeu.cz (rozumný `--delay`, neagresivní paralelismus).
