import time
import openpyxl
import re
from ddgs import DDGS 

def ocisti_vstup(text):
    """Odstraní právní formy z názvu firmy."""
    if not text: return ""
    text = re.sub(r'\b(s\.r\.o\.|a\.s\.|s\.p\.|z\.ú\.|z\.s\.|o\.p\.s\.|organizacni slozka|czech republic|spol\. s r\.o\.)\b', '', text, flags=re.IGNORECASE)
    return text.strip()

def najdi_linkedin_profil(nazev_firmy):
    """
    Vyhledá firmu na LinkedInu s prioritou pro české výsledky a ochranou proti chybám.
    """
    cisty_vstup = ocisti_vstup(nazev_firmy)
    query = f'{cisty_vstup} linkedin company'
    
    # Zkusíme to až 3x, pokud dojde k chybě sítě
    for pokus in range(3):
        try:
            with DDGS() as ddgs:
                # Hledáme v českém regionu
                vysledky = ddgs.text(query, region='cz-cz', max_results=8)
                
                if not vysledky:
                    return None

                klicove_slovo = cisty_vstup.split()[0].lower()
                nalezene_moznosti = []

                for v in vysledky:
                    url = str(v.get('href', '')).lower()
                    titulek = str(v.get('title', ''))
                    
                    if "linkedin.com/company" in url or "cz.linkedin.com/company" in url:
                        cisty_titulek = re.sub(r'\s*[\-|\·|\|]?\s*LinkedIn\s*[\-|\·|\|]?\s*', '', titulek, flags=re.IGNORECASE).strip()
                        
                        # Bodování výsledku:
                        score = 0
                        # 1. Obsahuje aspoň kus názvu? (Základní podmínka)
                        if klicove_slovo in cisty_titulek.lower() or klicove_slovo in url:
                            score += 10
                            # 2. Je to české? (Bonusové body)
                            if any(x in cisty_titulek.lower() for x in ['s.r.o.', 'cz', 'czech', 'praha', 'brno', 'účet']):
                                score += 5
                            
                            nalezene_moznosti.append((score, cisty_titulek))

                if nalezene_moznosti:
                    # Seřadíme podle skóre a vezmeme ten nejlepší
                    nalezene_moznosti.sort(key=lambda x: x[0], reverse=True)
                    return nalezene_moznosti[0][1]
                
                break # Pokud jsme nic nenašli, ale nebyla chyba, nebudeme opakovat

        except Exception as e:
            if pokus < 2:
                time.sleep(10) # Při chybě počkáme 10 vteřin a zkusíme to znova
                continue
            print(f"  [!] Trvalá chyba u {nazev_firmy}: {e}")
            
    return None

def zpracuj_excel(nazev_souboru, denni_limit=300):
    print(f"Otevírám soubor: {nazev_souboru}...")
    try:
        wb = openpyxl.load_workbook(nazev_souboru)
    except Exception as e:
        print(f"Chyba při otevírání: {e}")
        return

    sheet_vstup = wb["Vstup"]
    if "Výstup" not in wb.sheetnames:
        sheet_vystup = wb.create_sheet("Výstup")
        sheet_vystup.append(["Původní název", "LinkedIn název"])
    else:
        sheet_vystup = wb["Výstup"]

    # Načteme už hotové, abychom je nedělali znovu
    hotove = [str(row[0]) for row in sheet_vystup.iter_rows(min_row=2, values_only=True) if row[0]]
    zpracovano = 0

    print("Spouštím vylepšené vyhledávání (Verze Nezmar)...")
    print("-" * 30)

    for row in sheet_vstup.iter_rows(min_row=2, values_only=True):
        firma = row[0]
        if not firma or str(firma) in hotove: continue
            
        print(f"Hledám: {firma}")
        vysledek = najdi_linkedin_profil(str(firma))
        text_vysledek = vysledek if vysledek else "Nenalezeno"
        
        sheet_vystup.append([firma, text_vysledek])
        wb.save(nazev_souboru)
        print(f"  -> OK: {text_vysledek}")
        
        zpracovano += 1
        if zpracovano >= denni_limit: break
        time.sleep(6) # Trošku jsme zpomalili pro větší bezpečnost

if __name__ == "__main__":
    zpracuj_excel(r"C:\Linkedin comapany profiles names\firmy.xlsx")