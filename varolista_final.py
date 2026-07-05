"""
NEAK Várólisták – v3 FINAL
Helyes URL: ?ocsk=KOD (JavaScript által feltárt)
================================================================
Futtatás: python varolista_v3_final.py
Kimenet:  neak_varolistak_YYYYMMDD_HHMM.xlsx
"""

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import time, sys, re

BASE_URL = "https://jogviszony.neak.gov.hu/varolista_pub/varolistak-teteles-lekerdezese/"
JS_URL   = "https://jogviszony.neak.gov.hu/varolista_pub/js/custom_v100.js"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "hu-HU,hu;q=0.9,en;q=0.8",
    "Referer": BASE_URL,
}

session = requests.Session()
session.headers.update(HEADERS)

OENO_CSOPORTOK = [
    ("025", "Kötelező", "A szív elektrofiziológiai vizsgálata, nagy és radiofrekvenciás ablációk"),
    ("O22", "Kötelező", "Csípőprotézis műtét"),
    ("006", "Kötelező", "Gerincstabilizáló műtétek, gerincdeformitás műtétei"),
    ("026", "Kötelező", "Jelentős kiterjesztett gerincműtétek"),
    ("002", "Kötelező", "Mandula, orrmandula műtét"),
    ("017", "Kötelező", "Prosztata műtétek I. (Prostatectomia)"),
    ("018", "Kötelező", "Prosztata műtétek II. (Transurethralis)"),
    ("001", "Kötelező", "Szürkehályog műtétei"),
    ("O20", "Kötelező", "Térdprotézis műtét"),
    ("132", "Kapacitáshiány", "A bélrendszer nagyobb műtétei laparoszkóppal nem malignus folyamatokban"),
    ("009", "Kapacitáshiány", "Epekövesség miatti beavatkozás laparaszkópia"),
    ("011", "Kapacitáshiány", "Hasfali-, lágyék sérvműtét implantátum beültetésével"),
    ("131", "Kapacitáshiány", "Nyitott szívműtétek, felnőtt szakma"),
    ("117", "Kapacitáshiány", "Ortopédiai kisműtétek"),
    ("118", "Kapacitáshiány", "Ortopédiai nagyműtétek"),
    ("103", "Kapacitáshiány", "Pajzsmirigy műtétek nem malignus folyamatokban"),
    ("114", "Kapacitáshiány", "Szaruhártya műtétek"),
    ("012", "Kapacitáshiány", "Sérvműtétek implantátum beültetése nélkül"),
    ("133", "Kapacitáshiány", "Transzkatéteres szívbillentyű beültetés"),
    ("122", "Kapacitáshiány", "Varixműtétek"),
]


def get(url, params=None):
    for attempt in range(3):
        try:
            resp = session.get(url, params=params, headers=HEADERS, timeout=30)
            resp.raise_for_status()
            resp.encoding = "utf-8"
            return resp
        except Exception as e:
            print(f"    Hiba ({attempt+1}/3): {e}")
            time.sleep(2)
    return None


def extract_table(soup):
    table = soup.find("table")
    if not table:
        return [], []
    headers = [th.get_text(strip=True) for th in table.find_all("th")]
    rows = []
    for tr in table.find_all("tr"):
        cells = tr.find_all("td")
        if cells:
            rows.append([c.get_text(strip=True) for c in cells])
    return headers, rows


def fetch_js_and_find_terseg_api():
    """Letölti a custom_v100.js-t és megkeresi a térségi szűrő URL-jét."""
    print("\nJavaScript fájl elemzése (térségi API keresés)...")
    resp = get(JS_URL)
    if not resp:
        print("  JS fájl nem elérhető.")
        return None, None

    js = resp.text
    # Mentés diagnosztikához
    with open("custom_v100.js", "w", encoding="utf-8") as f:
        f.write(js)
    print("  → custom_v100.js mentve")

    # Térségi URL és paraméter keresése
    terseg_urls = re.findall(r'["\']([^"\']*(?:terseg|varolista)[^"\']*)["\']', js)
    terseg_params = re.findall(r'terseg["\s]*[:=]["\s]*([^\s,;)"\']+)', js)
    fetch_calls = re.findall(r'(?:fetch|ajax|get|post)\s*\(\s*["\']([^"\']+)["\']', js, re.IGNORECASE)

    print(f"  Térség URL minták: {terseg_urls[:5]}")
    print(f"  Térség paraméterek: {terseg_params[:5]}")
    print(f"  AJAX hívások: {fetch_calls[:5]}")

    # Térség select feltöltő URL keresése
    terseg_api = None
    for url in terseg_urls + fetch_calls:
        if "terseg" in url.lower() or "region" in url.lower():
            terseg_api = url
            break

    # Térség paraméter neve
    terseg_param_name = "terseg"
    for p in terseg_params:
        if p.strip() not in ("null", "undefined", ""):
            terseg_param_name = p.strip().strip("'\"")
            break

    print(f"  → Térség API: {terseg_api}")
    print(f"  → Térség paraméter neve: {terseg_param_name}")
    return terseg_api, terseg_param_name


def scrape_by_oeno():
    """?ocsk=KOD lekérdezés minden OENO csoportra."""
    print(f"\n[1/2] Ellátás típusa szerint – {len(OENO_CSOPORTOK)} OENO csoport")
    print(f"      URL minta: {BASE_URL}?ocsk=<KOD>\n")

    all_headers, all_rows = [], []
    debug_saved = False

    for i, (kod, kategoria, nev) in enumerate(OENO_CSOPORTOK, 1):
        url = BASE_URL + f"?ocsk={kod}"
        print(f"  [{i:2d}/{len(OENO_CSOPORTOK)}] {nev[:50]} ...", end=" ", flush=True)

        resp = get(url)
        if not resp:
            print("HIBA (hálózat)")
            continue

        # JSON próba
        try:
            data = resp.json()
            print(f"JSON válasz: {str(data)[:60]}")
            continue
        except Exception:
            pass

        # HTML táblázat
        soup = BeautifulSoup(resp.text, "html.parser")
        hdrs, rows = extract_table(soup)

        if rows:
            if not all_headers:
                all_headers = ["Kategória", "OENO kód", "OENO csoport"] + hdrs
            for row in rows:
                all_rows.append([kategoria, kod, nev] + row)
            print(f"OK ({len(rows)} sor)")
        else:
            if not debug_saved:
                # Első üres válasz mentése
                fname = f"debug_result_{kod}.html"
                with open(fname, "w", encoding="utf-8") as f:
                    f.write(resp.text)
                print(f"üres → {fname} MENTVE (töltsd fel Claude-ba!)")
                debug_saved = True

                # Szöveges tartalom kiírása
                szoveg = soup.get_text(separator="\n", strip=True)
                print(f"\n  === A {url} szöveges tartalma (első 800 kar.) ===")
                print(szoveg[:800])
                print("  ============================================\n")
            else:
                print("üres")

        time.sleep(0.5)

    return all_headers, all_rows


def scrape_by_terseg(terseg_api, terseg_param):
    """Térségi szűrés – ha az API ismert."""
    print(f"\n[2/2] Térség és kórház szerint")

    TERSEGEK = [
        ("1", "Budapest és Pest megye"),
        ("2", "Közép-Dunántúl"),
        ("3", "Nyugat-Dunántúl"),
        ("4", "Dél-Dunántúl"),
        ("5", "Észak-Magyarország"),
        ("6", "Észak-Alföld"),
        ("7", "Dél-Alföld"),
    ]

    all_headers, all_rows = [], []

    # Tesztelünk néhány URL mintát
    test_kod = "001"
    test_nev = "Szürkehályog műtétei"
    kandidatusok = [
        (BASE_URL, {"ocsk": test_kod, "terseg": "1"}),
        (BASE_URL + f"?ocsk={test_kod}", {"terseg": "1"}),
        (BASE_URL + f"?ocsk={test_kod}&terseg=1", {}),
    ]
    if terseg_api:
        kandidatusok.append((terseg_api, {"ocsk": test_kod, "terseg": "1"}))

    mukodo_url    = None
    mukodo_params = None

    print("  URL kombinációk tesztelése...")
    for url, params in kandidatusok:
        full = url + ("?" + "&".join(f"{k}={v}" for k,v in params.items()) if params else "")
        print(f"  Teszt: {full[:80]} ...", end=" ", flush=True)
        resp = get(url, params=params if params else None)
        if resp:
            soup = BeautifulSoup(resp.text, "html.parser")
            hdrs, rows = extract_table(soup)
            if rows:
                print(f"OK ({len(rows)} sor) ✓")
                mukodo_url    = url
                mukodo_params = params
                break
            else:
                szoveg = soup.get_text(strip=True)[:100]
                print(f"üres ({szoveg[:60]})")
        else:
            print("HIBA")
        time.sleep(0.5)

    if not mukodo_url:
        print("\n  ⚠ Egyik URL minta sem adott vissza adatot.")
        print("  A debug_result_001.html fájlt töltsd fel Claude-ba!")
        all_headers = ["Megjegyzés"]
        all_rows    = [["Térség szűrés URL nem azonosítható. Töltsd fel a debug HTML fájlt Claude-ba!"]]
        return all_headers, all_rows

    # Teljes lekérdezés a működő URL-lel
    print(f"\n  Működő URL: {mukodo_url}")
    for kod, kategoria, nev in OENO_CSOPORTOK:
        for tval, tnev in TERSEGEK:
            params = dict(mukodo_params)
            # Csere: test_kod → aktuális kod, terseg → aktuális térség
            for k in list(params.keys()):
                if params[k] == test_kod:
                    params[k] = kod
                if params[k] == "1":
                    params[k] = tval
            print(f"  {nev[:30]:<32} × {tnev:<25} ...", end=" ", flush=True)
            resp = get(mukodo_url, params=params if params else None)
            if not resp:
                print("HIBA"); continue
            soup = BeautifulSoup(resp.text, "html.parser")
            hdrs, rows = extract_table(soup)
            if rows:
                if not all_headers:
                    all_headers = ["Kategória", "OENO kód", "OENO csoport", "Térség"] + hdrs
                for row in rows:
                    all_rows.append([kategoria, kod, nev, tnev] + row)
                print(f"OK ({len(rows)} sor)")
            else:
                print("üres")
            time.sleep(0.4)

    return all_headers, all_rows


def make_xlsx(e_hdrs, e_rows, t_hdrs, t_rows, fname):
    KEKV   = "2E75B6"
    VILKEK = "BDD7EE"
    FEH    = "FFFFFF"
    SZURKE = "F2F2F2"
    DATUM  = datetime.now().strftime("%Y.%m.%d %H:%M")
    s      = Side(border_style="thin", color="B8CCE4")
    brd    = Border(left=s, right=s, top=s, bottom=s)

    def h_style(c):
        c.font      = Font(bold=True, color=FEH, name="Arial", size=10)
        c.fill      = PatternFill("solid", start_color=KEKV)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = brd

    def d_style(c, idx):
        c.font      = Font(name="Arial", size=9)
        c.alignment = Alignment(vertical="center")
        c.border    = brd
        if idx % 2 == 0:
            c.fill = PatternFill("solid", start_color=VILKEK)

    def write_sheet(ws, title, hdrs, rows):
        nc = max(len(hdrs), 1)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
        c = ws.cell(row=1, column=1, value=title)
        c.font = Font(bold=True, color=FEH, name="Arial", size=13)
        c.fill = PatternFill("solid", start_color=KEKV)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nc)
        c2 = ws.cell(row=2, column=1, value=f"Forrás: NEAK  |  Lekérdezés: {DATUM}")
        c2.font = Font(italic=True, color="606060", name="Arial", size=9)
        c2.fill = PatternFill("solid", start_color=SZURKE)
        c2.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[2].height = 15
        if not hdrs:
            ws.cell(row=3, column=1, value="Nincs elérhető adat.")
            return
        for j, h in enumerate(hdrs, 1):
            h_style(ws.cell(row=3, column=j, value=h))
        ws.row_dimensions[3].height = 22
        for i, row in enumerate(rows, 1):
            for j, v in enumerate(row, 1):
                d_style(ws.cell(row=3+i, column=j, value=v), i)
            ws.row_dimensions[3+i].height = 15
        if rows:
            ws.cell(row=4+len(rows), column=1,
                    value=f"Összesen: {len(rows):,} sor").font = \
                Font(bold=True, italic=True, name="Arial", size=9)
        for j, h in enumerate(hdrs, 1):
            mx = max([len(str(h))] + [len(str(r[j-1])) for r in rows if j-1 < len(r)],
                     default=10)
            ws.column_dimensions[get_column_letter(j)].width = min(mx + 3, 55)
        ws.freeze_panes = "A4"
        if rows:
            ws.auto_filter.ref = f"A3:{get_column_letter(len(hdrs))}{3+len(rows)}"

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Ellátás típusa szerint"
    write_sheet(ws1, "NEAK Várólisták – Ellátás típusa szerint", e_hdrs, e_rows)
    ws2 = wb.create_sheet("Térség és kórház szerint")
    write_sheet(ws2, "NEAK Várólisták – Térség és kórház szerint", t_hdrs, t_rows)
    ws3 = wb.create_sheet("Összesítő")
    ws3.column_dimensions["A"].width = 44
    ws3.column_dimensions["B"].width = 20
    for i, (a, b) in enumerate([
        ("NEAK Várólisták – Összesítő", ""),
        ("Lekérdezés dátuma:", DATUM),
        ("Forrás:", BASE_URL),
        ("", ""),
        ("Lap neve", "Sorok száma"),
        ("Ellátás típusa szerint", len(e_rows)),
        ("Térség és kórház szerint", len(t_rows)),
        ("Összes adatsor:", "=SUM(B6:B7)"),
    ], 1):
        ca = ws3.cell(row=i, column=1, value=a)
        cb = ws3.cell(row=i, column=2, value=b)
        for c in (ca, cb):
            c.font = Font(name="Arial", size=10, bold=(i in (1,5,8)))
        if i == 1:
            for c in (ca, cb):
                c.font = Font(bold=True, color=FEH, name="Arial", size=13)
                c.fill = PatternFill("solid", start_color=KEKV)
    wb.save(fname)
    print(f"\n✅  Mentve: {fname}")
    print(f"    Ellátás típus sorok : {len(e_rows):,}")
    print(f"    Térség/kórház sorok : {len(t_rows):,}")


def main():
    print("=" * 65)
    print("  NEAK Várólisták – v3 FINAL (ocsk= API)")
    print("=" * 65)

    # JS elemzés a térségi API feltárásához
    terseg_api, terseg_param = fetch_js_and_find_terseg_api()

    # Lekérdezések
    e_hdrs, e_rows = scrape_by_oeno()
    t_hdrs, t_rows = scrape_by_terseg(terseg_api, terseg_param)

    fname = f"neak_varolistak_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    make_xlsx(e_hdrs, e_rows, t_hdrs, t_rows, fname)

if __name__ == "__main__":
    main()