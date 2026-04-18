# Návod: Scraper DotaceEU → Excel

Tento projekt obsahuje skript `scrape_dotace_map.py`, který načte projekty z **mapy na [dotaceeu.cz](https://www.dotaceeu.cz)** (stejné filtry jako v prohlížeči), stáhne **detail každého projektu** a doplní data do **Excelu (.xlsx)**.

---

## 1. Co skript dělá (stručně)

1. Z vaší **URL mapy** vezme query řetězec filtrů (`Theme`, `region`, `period`, …).
2. Zavolá interní endpoint `/Ajax-pages/DotaceMapaVseMapa` a z JSON v `#js-result` načte **seznam ID projektů** na mapě.
3. Po dávkách získá z dalšího volání mapy **odkazy na detail** (`?list=id,id,…`).
4. Pro každý odkaz **GET**ne HTML detailní stránky a z tabulek/textu **parsuje** pole do řádku.
5. Výsledek **sloučí** do vstupního Excelu: nové řádky přidá, existující **registrační čísla** ve výchozím režimu **přeskočí** (nebo přepíše s `--overwrite`).

Sloupce v Excelu (pořadí 1–13) odpovídají interně klíčům: programové období, region, evropský fond, operační program, **registrační číslo** (sloupec 5 — podle něj se páruje duplicita), zahájení, ukončení, téma, anotace, dotace EU, veřejné zdroje ČR, celková částka, název.

---

## 2. Požadavky

- **Python 3** (doporučeně aktuální 3.10+).
- Závislosti v `requirements.txt`:

```bash
cd d:\Scraper
python -m pip install -r requirements.txt
```

Balíčky: `httpx`, `beautifulsoup4`, `openpyxl`.

---

## 3. Příprava vstupního Excelu

- Soubor musí být validní **.xlsx** (openpyxl).
- Skript používá **první list** (`active`).
- **Sloupec E (5)** = registrační číslo — podle něj se detekují již vyplněné řádky a duplicity.
- První řádek se bere jako součást tabulky stejně jako data (skript začíná od řádku 2 při čtení existujících registrací); typicky máte **hlavičku v řádku 1** a od řádku 2 data (nebo prázdné řádky před doplněním).

Bez platného vstupního souboru skript nespuštějte — `merge_workbook` soubor načítá.

---

## 4. URL mapy (`--url`)

Musí obsahovat **celý query řetězec filtrů**, stejně jako když v prohlížeči nastavíte mapu (kraj, období, téma, …).

**Výchozí URL ve skriptu** (Karlovarský kraj, 2007–2013, téma podle `Theme=3`):

```
https://www.dotaceeu.cz/cs/statistiky-a-analyzy/mapa-projektu?search=&Theme=3&region=CZ041&period=20072013&city=0&program=0&priorAx=0&Grnt=0&rok=0&KODSTR=0
```

Pro jiný region/období zkopírujte adresu z prohlížeče po nastavení filtrů na mapě.

---

## 5. Základní spuštění

Z adresáře projektu:

```bash
python scrape_dotace_map.py
```

**Výchozí chování:**

| Parametr | Výchozí hodnota |
|----------|------------------|
| `--input` | `dotace eu_karlovarsky kraj_2007-2013.xlsx` |
| `--output` | název vstupu + `_filled` → např. `dotace eu_karlovarsky kraj_2007-2013_filled.xlsx` |
| `--url` | viz výše |

Příklad s vlastními soubory:

```bash
python scrape_dotace_map.py --input "moje_tabulka.xlsx" --output "moje_tabulka_vysledek.xlsx"
```

---

## 6. Přepínače (CLI)

| Přepínač | Význam |
|----------|--------|
| `--url URL` | Plná URL mapy včetně `?…` filtrů. |
| `--input PATH` | Vstupní .xlsx. |
| `--output PATH` | Výstupní .xlsx; pokud vynecháte, použije se `{stem}_filled.xlsx`. |
| `--limit N` | Maximálně **N** detailních stránek (0 = všechny). Užitečné na test. |
| `--batch-size N` | Počet ID v jedné dávce pro `?list=` (výchozí 100; maximum cca **200**). |
| `--delay SEC` | Pauza mezi GET na detail (výchozí **0.35** s — šetrnější k serveru). |
| `--overwrite` | Řádky se stejným registračním číslem **aktualizovat** místo přeskočení. |
| `--log PATH` | Soubor pro řádky chyb (výchozí `scrape_dotace_errors.log`). |
| `-v` | Podrobnější logování (DEBUG). |

Příklad rychlý test (jen 5 projektů):

```bash
python scrape_dotace_map.py --limit 5 -v
```

---

## 7. Výstup a logy

- Po doběhu se zapíše **výstupní Excel** a do konzole shrnutí: `added`, `updated`, `skipped`, `parse_errors`.
- Pokud některá stránka selže nebo chybí registrační číslo, přibudou záznamy do **`scrape_dotace_errors.log`** (nebo cesty z `--log`).

---

## 8. Otevírání .xlsx v Cursoru / VS Code

Editor **nezobrazí** Excel jako tabulku — `.xlsx` je binární (ZIP s XML). Řešení:

- Otevřít soubor v **Excelu**, **LibreOffice Calc** nebo online tabulkách.
- Nebo do Cursoru doinstalovat rozšíření typu **Excel Viewer** (dostupnost závisí na marketplace).

---

## 9. Technické poznámky

- Server: `https://www.dotaceeu.cz`, User-Agent je nastaven jako běžný prohlížeč.
- Datumy **zahájení/ukončení** se parsují z formátu `d.m.yyyy` a do Excelu se ukládají jako datum.
- Částky berou text z tabulky „graph-legend“ (včetně formátování mezer v číslech).

---

## 10. Rychlá kontrolní sekvence

1. `python -m pip install -r requirements.txt`
2. Připravit / zkopírovat vstupní `.xlsx` do `d:\Scraper` (nebo uvést plnou cestu v `--input`).
3. Nastavit `--url` podle mapy na webu.
4. Spustit `python scrape_dotace_map.py` (popř. `--limit 3` na zkoušku).
5. Výsledek otevřít v Excelu: soubor `*_filled.xlsx`.
