import argparse
import re
import time
import unicodedata
from typing import Iterable, Optional
from urllib.parse import urlparse

import openpyxl
from ddgs import DDGS


DEFAULT_INPUT_PATH = r"C:\Linkedin comapany profiles names\firmy.xlsx"
QUERY_STOPWORDS = {
    "cz",
    "cr",
    "czech",
    "republic",
    "prague",
    "organizacni",
    "slozka",
    "fakulta",
    "socialnich",
    "ved",
}
FOREIGN_SIGNALY = ("polska", "poland", "slovakia", "germany", "gmbh", "austria", "netherlands")
CZECH_SIGNALY_FRAZE = ("czech", "cesko", "ceska republika")


def ocisti_vstup(text: str) -> str:
    """Odstraní právní formy z názvu firmy a normalizuje mezery."""
    if not text:
        return ""
    text = re.sub(
        r"\b(s\.r\.o\.|a\.s\.|s\.p\.|z\.ú\.|z\.s\.|o\.p\.s\.|organizacni slozka|czech republic|spol\. s r\.o\.)\b",
        "",
        text,
        flags=re.IGNORECASE,
    )
    return re.sub(r"\s+", " ", text).strip()


def _bez_dia(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def _tokeny(text: str) -> list[str]:
    text = _bez_dia(text.lower())
    return [t for t in re.findall(r"[\w]+", text) if len(t) > 1]


def _linkedin_slug(url: str) -> str:
    try:
        path = urlparse(url).path
    except Exception:
        return ""
    parts = [p for p in path.split("/") if p]
    if len(parts) >= 2 and parts[0] == "company":
        return parts[1].replace("-", " ")
    return ""


def _vytvor_dotazy(cisty_vstup: str) -> list[str]:
    tokeny = _tokeny(cisty_vstup)
    bez_stopslov = [t for t in tokeny if t not in QUERY_STOPWORDS]
    dotazy = [f"{cisty_vstup} linkedin company"]

    if bez_stopslov:
        dotazy.append(f"{' '.join(bez_stopslov)} linkedin company")

    if len(bez_stopslov) >= 2:
        dotazy.append(f"{' '.join(bez_stopslov[:3])} linkedin")

    # Deduplikace se zachováním pořadí
    unik = []
    for q in dotazy:
        if q not in unik:
            unik.append(q)
    return unik


def _score_vysledku(cisty_vstup: str, titulek: str, url: str) -> int:
    vstup_tokeny = set(_tokeny(cisty_vstup))
    if not vstup_tokeny:
        return 0

    slug = _linkedin_slug(url)
    kandidati = " ".join([titulek, slug]).lower()
    kandidat_tokeny = set(_tokeny(kandidati))

    prunik = vstup_tokeny & kandidat_tokeny
    score = len(prunik) * 5

    # Bonus za přesnou frázi v titulku/slugu
    lower_vstup = _bez_dia(cisty_vstup.lower())
    if lower_vstup and lower_vstup in _bez_dia(kandidati):
        score += 10

    # Bonusy za český kontext
    if any(x in kandidati for x in ["s.r.o", "czech", "cz", "praha", "brno"]):
        score += 3

    # Jemná preference lokální CZ entity v hraničních případech
    normaliz_titulek = _bez_dia(titulek.lower())
    titulek_tokeny = set(_tokeny(titulek))

    if any(x in normaliz_titulek for x in FOREIGN_SIGNALY):
        score -= 2

    if any(x in normaliz_titulek for x in CZECH_SIGNALY_FRAZE):
        score += 2

    # Krátké signály jen jako samostatné tokeny, aby se nematchovaly uvnitř jiných slov
    if "cz" in titulek_tokeny or "cr" in titulek_tokeny:
        score += 2

    # Preferovat firemní podstránku bez /jobs apod.
    if "/company/" in url and not any(x in url for x in ["/jobs", "/posts", "/people"]):
        score += 2

    return score


def _iter_linkedin_kandidati(vysledky: Iterable[dict]) -> Iterable[tuple[str, str]]:
    for v in vysledky:
        url = str(v.get("href", "")).strip()
        if "linkedin.com/company" not in url:
            continue
        titulek = str(v.get("title", ""))
        cisty_titulek = re.sub(
            r"\s*[\-|\·|\|]?\s*LinkedIn\s*[\-|\·|\|]?\s*",
            "",
            titulek,
            flags=re.IGNORECASE,
        ).strip()
        yield cisty_titulek, url


def najdi_linkedin_profil(nazev_firmy: str) -> Optional[str]:
    """Vyhledá firmu na LinkedInu s prioritou pro české výsledky a ochranou proti chybám."""
    cisty_vstup = ocisti_vstup(nazev_firmy)
    dotazy = _vytvor_dotazy(cisty_vstup)

    for pokus in range(3):
        try:
            with DDGS() as ddgs:
                nalezene_moznosti = []
                fallback_title = None

                for query in dotazy:
                    vysledky = ddgs.text(query, region="cz-cz", max_results=15)
                    if not vysledky:
                        continue

                    for cisty_titulek, url in _iter_linkedin_kandidati(vysledky):
                        if not fallback_title:
                            fallback_title = cisty_titulek

                        score = _score_vysledku(cisty_vstup, cisty_titulek, url.lower())
                        if score > 0:
                            nalezene_moznosti.append((score, cisty_titulek))

                    if nalezene_moznosti:
                        break

                if nalezene_moznosti:
                    nalezene_moznosti.sort(key=lambda x: x[0], reverse=True)
                    return nalezene_moznosti[0][1]

                # Když skórování nevyjde, vrať aspoň první firemní LinkedIn hit
                if fallback_title:
                    return fallback_title

                break

        except Exception as e:
            if pokus < 2:
                time.sleep(10)
                continue
            print(f"  [!] Trvalá chyba u {nazev_firmy}: {e}")

    return None


def zpracuj_excel(
    nazev_souboru: str,
    denni_limit: int = 300,
    save_every: int = 25,
    sleep_seconds: float = 6.0,
) -> None:
    print(f"Otevírám soubor: {nazev_souboru}...")
    try:
        wb = openpyxl.load_workbook(nazev_souboru)
    except Exception as e:
        print(f"Chyba při otevírání: {e}")
        return

    if "Vstup" not in wb.sheetnames:
        print("Chyba: List 'Vstup' nebyl nalezen.")
        return

    sheet_vstup = wb["Vstup"]
    if "Výstup" not in wb.sheetnames:
        sheet_vystup = wb.create_sheet("Výstup")
        sheet_vystup.append(["Původní název", "LinkedIn název"])
    else:
        sheet_vystup = wb["Výstup"]

    hotove = {str(row[0]) for row in sheet_vystup.iter_rows(min_row=2, values_only=True) if row[0]}
    cache_vysledku: dict[str, Optional[str]] = {}
    zpracovano = 0
    od_posledniho_ulozeni = 0

    print("Spouštím vylepšené vyhledávání...")
    print("-" * 30)

    for row in sheet_vstup.iter_rows(min_row=2, values_only=True):
        firma = row[0]
        if not firma or str(firma) in hotove:
            continue

        print(f"Hledám: {firma}")
        normalizovany_nazev = ocisti_vstup(str(firma))
        if normalizovany_nazev in cache_vysledku:
            from_cache = True
            vysledek = cache_vysledku[normalizovany_nazev]
        else:
            from_cache = False
            vysledek = najdi_linkedin_profil(str(firma))
            cache_vysledku[normalizovany_nazev] = vysledek
        text_vysledek = vysledek if vysledek else "Nenalezeno"

        sheet_vystup.append([firma, text_vysledek])
        print(f"  -> OK: {text_vysledek}")

        zpracovano += 1
        od_posledniho_ulozeni += 1

        if od_posledniho_ulozeni >= save_every:
            wb.save(nazev_souboru)
            od_posledniho_ulozeni = 0

        if zpracovano >= denni_limit:
            break

        if not from_cache:
            time.sleep(sleep_seconds)

    wb.save(nazev_souboru)
    print(f"Hotovo. Zpracováno: {zpracovano}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Vyhledá LinkedIn názvy firem ze vstupního Excelu.")
    parser.add_argument("input", nargs="?", default=DEFAULT_INPUT_PATH, help="Cesta k XLSX souboru")
    parser.add_argument("--denni-limit", type=int, default=300, help="Kolik firem max zpracovat za běh")
    parser.add_argument("--save-every", type=int, default=25, help="Ukládat po N záznamech")
    parser.add_argument("--sleep-seconds", type=float, default=6.0, help="Čekání mezi dotazy v sekundách")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    zpracuj_excel(
        args.input,
        denni_limit=args.denni_limit,
        save_every=args.save_every,
        sleep_seconds=args.sleep_seconds,
    )
