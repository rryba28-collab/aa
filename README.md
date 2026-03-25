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
Spuštění

Příklad spuštění:

python linkedin_scraper.py --input "firmy.xlsx"

Nebo s vlastními parametry:

python linkedin_scraper.py --input "firmy.xlsx" --denni-limit 300 --save-every 25 --sleep-seconds 6
Parametry
--input
cesta ke vstupnímu Excel souboru
--denni-limit
kolik firem maximálně zpracovat za jeden běh
výchozí hodnota: 300
--save-every
po kolika záznamech se má Excel průběžně uložit
výchozí hodnota: 25
--sleep-seconds
čekání mezi dotazy v sekundách
výchozí hodnota: 6.0
Vstupní Excel

Skript očekává sheet:

Vstup

Ve sheetu Vstup má být v prvním sloupci název firmy.

Výstup

Skript doplňuje nalezené výsledky do výstupního sheetu v Excelu během běhu a průběžně ukládá soubor.

Pokud profil nenajde, zapíše:

Nenalezeno
Poznámky
Skript je laděný na vysoký recall, takže v některých hraničních případech může vrátit obecnější nebo parent LinkedIn stránku místo přesně lokální entity.
Pro stabilitu běhu je mezi dotazy pauza řízená parametrem --sleep-seconds.
Výsledky je vhodné občas zkontrolovat ručně na menším vzorku.
Doporučený pracovní postup
připravit Excel se sheetem Vstup
spustit skript na menším vzorku
zkontrolovat výsledky
případně upravit parametry --sleep-seconds a --save-every
pustit větší dávku
Historie projektu

Aktuální ověřená verze je uložená v branchi main v GitHub repozitáři.
