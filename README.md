# LinkedIn Company Scraper

Jednoduchý Python skript pro dohledávání LinkedIn company profilů k názvům firem ze vstupního Excelu.

## Co skript dělá

- načte firmy ze sheetu `Vstup`
- pro každou firmu zkusí dohledat odpovídající LinkedIn company profil
- používá více variant dotazu a jednoduché scoring pravidlo
- ukládá průběžně výsledky do výstupního sheetu v Excelu
- umí omezit denní počet zpracovaných firem
- má jednoduché runtime parametry pro ladění rychlosti a ukládání

## Požadavky

Skript potřebuje Python a nainstalované balíčky:

- `openpyxl`
- `ddgs`

Instalace:

```bash
pip install openpyxl ddgs
