# DNM-braincoding – UltimateCrawlerEngine  
## Domain & E-Mail Finder (v1.1)

Der **Domain & E-Mail Finder** ist ein Web-Crawler der nächsten Generation:  
Er durchsucht mehrere Suchmaschinen parallel nach Domains zu frei wählbaren Keywords und ermittelt anschließend pro Domain die **wichtigste E-Mail-Adresse**. Die Ergebnisse können als **CSV** oder **Excel** exportiert werden – sowohl im Batch-Modus als auch über eine **Tkinter-GUI**.   

---

## Features

- 🔎 **Multi-Suchmaschinen-Crawling**
  - DuckDuckGo (API/HTML-Fallback)
  - Startpage
  - Mojeek
  - MetaGer  
- 🧠 **Keyword-Kombinatorik**
  - Alle Kombinationen der angegebenen Keywords (ab konfigurierbarer Mindestlänge)
  - Pro Kombination werden Ergebnisse aus mehreren Engines eingesammelt
- 🌐 **Domain-Normalisierung & Filter**
  - Zusammenführen doppelter Domains
  - Filterung von Portalen/Verzeichnissen (GitHub, Social Media, Branchenbücher etc.)
- 📧 **Intelligenter E-Mail-Crawler pro Domain**
  - Crawlt relevante Unterseiten (Kontakt, Impressum, About, Team, usw.)
  - Extrahiert E-Mails mit Regex
  - Bevorzugt sinnvolle Prefixes (`info@`, `kontakt@`, `support@`, `admin@`, …)
  - Fallback: notfalls `info@domain.tld`, wenn keine E-Mail gefunden wurde
- 📊 **Ausgabe**
  - CSV + (optional) XLSX mit:
    1. Domain  
    2. Wichtigster Link  
    3. Wichtigste E-Mail-Adresse
- 🖥️ **Tkinter GUI**
  - Keywords per Eingabefelder
  - Minimale Kombinationsgröße
  - Max. Ergebnisse pro Engine
  - Ergebnis-Tabelle mit Scrollbar
  - Export „Speichern unter…“ als `.csv` oder `.xlsx` :contentReference[oaicite:1]{index=1}  

---

## Projektstruktur

- `domain_finder_gui.py`  
  Tkinter-GUI für den Domain & E-Mail Finder (Start über Python oder Batch-Datei). :contentReference[oaicite:2]{index=2}  

- `domain-finder.py`  
  Backend / Batch-Script: Multi-Suchmaschinen-Suche + E-Mail-Crawl + CSV/XLSX Output. :contentReference[oaicite:3]{index=3}  

- `Domain-Finder.bat`  
  (Optional, Windows) Komfort-Start der Anwendung ohne Kommandozeile.

- `output/`  
  Wird automatisch angelegt; enthält alle Export-Dateien.

---

## Voraussetzungen

- **Python**: 3.11 oder höher  
- Empfohlene Pakete (pip):

```bash
pip install requests beautifulsoup4 openpyxl duckduckgo_search ddgs
