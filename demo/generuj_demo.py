"""
Generátor demo dat pro odznaky (žádná reálná data).
Vytvoří demo/odznaky_demo.xlsx se všemi listy, které skript potřebuje, a demo/demo.json pro test v Node.
Sinch ID jsou zatím 9001–9020; po založení lidí v demo Sinchu se přepíšou skutečnými ID (sinch_ids.json).
"""
import json, random, datetime, os, unicodedata
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

random.seed(52)
HERE = os.path.dirname(os.path.abspath(__file__))

JMENA = [
    ("Adéla", "Kovářová"), ("Bára", "Novotná"), ("Cyril", "Dvořák"), ("Dominik", "Svoboda"),
    ("Ema", "Procházková"), ("Filip", "Černý"), ("Gabriela", "Veselá"), ("Hugo", "Marek"),
    ("Ivana", "Pokorná"), ("Jakub", "Horák"), ("Klára", "Benešová"), ("Lukáš", "Fiala"),
    ("Magda", "Sedláčková"), ("Nikola", "Doležal"), ("Olga", "Zemanová"), ("Petr", "Kolář"),
    ("Radka", "Navrátilová"), ("Samuel", "Čermák"), ("Tereza", "Urbanová"), ("Viktor", "Blažek"),
]
ids_path = os.path.join(HERE, 'sinch_ids.json')
SINCH_IDS = json.load(open(ids_path)) if os.path.exists(ids_path) else {}

LIDE = []
for i, (k, p) in enumerate(JMENA):
    jm = f"{k} {p}"
    LIDE.append({
        'id': str(SINCH_IDS.get(jm, 9001 + i)), 'jmeno': jm,
        'email': unicodedata.normalize('NFD', f"{k}.{p}@demo.example".lower()).encode('ascii', 'ignore').decode(),
        'nastup': datetime.date(2026, 3, 1) if i < 16 else datetime.date(2026, 11, 1),
    })
# typ člověka: kolik směn měsíčně a jak spolehlivý
PROFIL = {}
for i, l in enumerate(LIDE):
    PROFIL[l['id']] = dict(smen=random.choice([2, 3, 4, 5, 6, 7, 7]), spolehlivost=random.choice([1, 1, 1, 0.9, 0.8]))
PROFIL[LIDE[3]['id']]['spolehlivost'] = 0.6     # Dominik: často pozdě
PROFIL[LIDE[11]['id']]['spolehlivost'] = 0.7    # Lukáš: nepříchody

def mesic_dni(y, m):
    d = datetime.date(y, m, 1)
    while d.month == m:
        yield d
        d += datetime.timedelta(days=1)

ZAVRENO = {datetime.date(2026, 12, 24)}
DOCH = []      # [datum, část, ID, stav, hodiny, pozice, id účasti]
uid = 50000
for (y, m) in [(2026, 10), (2026, 11)]:
    zbyva = {l['id']: PROFIL[l['id']]['smen'] for l in LIDE if not (l['nastup'] > datetime.date(y, m, 28))}
    for d in mesic_dni(y, m):
        if d in ZAVRENO:
            continue
        vikend = d.weekday() >= 5
        for cast, poz, hod in [('ranní', 'Kustod ranní', 5), ('odpolední', 'Kustod odpo', 5.5)]:
            pocet = 3 if vikend else 2
            kandidati = sorted([i for i in zbyva if zbyva[i] > 0], key=lambda i: -zbyva[i] + random.random() * 3)
            for wid in kandidati[:pocet]:
                zbyva[wid] -= 1
                s = PROFIL[wid]['spolehlivost']
                r = random.random()
                stav = 'přítomen'
                if r > s + 0.25: stav = 'nepřišel'
                elif r > s + 0.1: stav = 'omluven'
                elif r > s: stav = 'pozdě'
                uid += 1
                DOCH.append([d.isoformat(), cast, wid, stav, hod if stav in ('přítomen', 'pozdě') else 0, poz, 'SIM-' + str(uid)])

# 27.–29. 11. jsou skutečné směny v demo Sinchi (DemoSinch.gs) → simulovanou docházku pro ně mažeme
SINCH_DNY = ('2026-11-27', '2026-11-28', '2026-11-29')
DOCH = [r for r in DOCH if r[0] not in SINCH_DNY]

# Report recenzí: jeden za směnu, ne každá směna ho pošle
RECENZE = []
smeny = sorted({(r[0], r[1]) for r in DOCH})
for (den, cast) in smeny:
    if den in SINCH_DNY: continue
    if random.random() < 0.65:
        osl = random.choice([5, 8, 12, 15, 20, 26, 31, 42])
        d = datetime.date.fromisoformat(den)
        ts = datetime.datetime(d.year, d.month, d.day, 14 if cast == 'ranní' else 20, random.randint(0, 59))
        RECENZE.append([ts, d, cast, osl, max(0, osl // random.choice([4, 5, 6])), ''])
# reporty za směny, které jsou v demo Sinchi (body se přidělí až po stažení docházky)
for den, cast, osl, zis in [('2026-11-27', 'ranní', 18, 4), ('2026-11-27', 'odpolední', 27, 6), ('2026-11-28', 'ranní', 33, 7),
                            ('2026-11-28', 'odpolední', 41, 9), ('2026-11-29', 'ranní', 12, 2), ('2026-11-29', 'odpolední', 25, 5)]:
    d = datetime.date.fromisoformat(den)
    RECENZE.append([datetime.datetime(d.year, d.month, d.day, 14 if cast == 'ranní' else 20, 10), d, cast, osl, zis, 'směna v demo Sinchi'])
# jeden duplicitní report a jeden na směnu, kde nikdo nebyl (ukázka listu Neznámí)
RECENZE.append([RECENZE[0][0] + datetime.timedelta(minutes=5), RECENZE[0][1], RECENZE[0][2], 9, 2, 'omylem podruhé'])
RECENZE.append([datetime.datetime(2026, 11, 30, 21, 0), datetime.date(2026, 11, 30), 'odpolední', 10, 3, 'směna neuzavřená'])
DOCH = [r for r in DOCH if not (r[0] == '2026-11-30' and r[1] == 'odpolední')]

# Test: listopad, většina vyplní
TESTY = []
for l in LIDE:
    if random.random() < 0.75:
        d = datetime.datetime(2026, 11, random.randint(3, 28), random.randint(9, 21), random.randint(0, 59))
        TESTY.append([d, l['email'], f"{random.choice([3, 4, 4, 5, 5])} / 5"])

# Speciální body
BODY = [
    [datetime.datetime(2026, 11, 8, 18, 0), f"{LIDE[0]['jmeno']} (ID {LIDE[0]['id']})", datetime.date(2026, 11, 8), 'Pomoc na eventu', 'Pomohla s šatnou na Signal Lates'],
    [datetime.datetime(2026, 11, 15, 20, 0), f"{LIDE[6]['jmeno']} (ID {LIDE[6]['id']})", datetime.date(2026, 11, 15), 'Pochvala vedoucího', 'Skvěle zvládla školní skupinu (report provozu 15. 11.)'],
    [datetime.datetime(2026, 11, 22, 20, 0), f"{LIDE[9]['jmeno']} (ID {LIDE[9]['id']})", datetime.date(2026, 11, 22), 'Pasivita na směně', 'Recenze za něj sbírali ostatní (report provozu 22. 11.)'],
]

PRAVIDLA = [
    ['Nastavení', 'Hodnota', '', 'Poznámka'],
    ['Sinch: adresa', 'https://signalspace1.demo.onsinch.com', '', 'Demo. Naostro: https://signalspace.sinch.cz'],
    ['Kustod: pozice (regex)', 'kustod', '', 'Které pozice se počítají (název nebo profese)'],
    ['Odpolední směna začíná od (hodina)', 12, '', ''],
    ['Nepříchod na směnu', -2, '', 'Body za každý nepříchod'],
    ['Pozdní příchody: body', -1, '', '0 = vypnuto'],
    ['Pozdní příchody: okno (měsíce)', 3, '', ''],
    ['Pozdní příchody: tolerance v okně', 2, '', 'Kolik pozdních příchodů za okno je ještě OK'],
    ['Test neodevzdán', -1, '', 'Kdo měl v měsíci směnu a test nevyplnil'],
    ['Body za prohlídku', 1, '', ''],
    ['Měsíční strop (+/−)', 3, '', 'Max. body za kategorii a měsíc'],
    ['Naposledy přepočteno', '', '', 'Vyplní skript'],
    [], ['Test: úspěšnost od', 'Body'], [0.9, 2], [0.7, 1], [0.5, 0], [0, -1],
    [], ['Směny: počet od', 'Body'], [7, 3], [5, 2], [3, 1], [1, 0],
    [], ['Recenze: osloveno od', 'Body'], [40, 3], [25, 2], [10, 1], [0, 0],
    [], ['Level: body od', 'Level'], [3, 1], [8, 2], [15, 3],
    [], ['Typ akce', 'Kategorie', 'Body'],
    ['Pochvala vedoucího', 'Aktivita', 1], ['Pomoc na eventu', 'Aktivita', 2],
    ['Výborný report prohlídky', 'Znalosti', 1], ['Pasivita na směně', 'Recenze', -1], ['Stížnost návštěvníka', 'Aktivita', -1],
]

def build_xlsx():
    wb = Workbook()
    def sheet(name, head, rows):
        ws = wb.create_sheet(name)
        if head:
            ws.append(head)
            for c in ws[1]:
                c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='000000')
        for r in rows: ws.append(r)
        ws.freeze_panes = 'A2' if head else None
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 18
        return ws
    wb.remove(wb.active)
    ws = sheet('Pravidla', None, PRAVIDLA)
    ws.column_dimensions['A'].width = 38; ws.column_dimensions['B'].width = 40; ws.column_dimensions['D'].width = 46
    for r in ws.iter_rows():
        if r[0].value in ('Nastavení', 'Test: úspěšnost od', 'Směny: počet od', 'Recenze: osloveno od', 'Level: body od', 'Typ akce'):
            for c in r: c.font = Font(bold=True)
    sheet('Lidé', ['Sinch ID', 'Jméno', 'E-mail (jen pro test)', 'Nástup', 'Odchod'],
          [[l['id'], l['jmeno'], l['email'], l['nastup'], ''] for l in LIDE])
    sheet('Docházka', ['Datum', 'Část', 'Sinch ID', 'Stav', 'Hodiny', 'Pozice', 'ID účasti'], DOCH)
    sheet('IN_RECENZE', ['Časová značka', 'Datum směny', 'Směna', 'Kolik návštěvníků jste oslovili', 'Kolik z nich slíbilo nebo napsalo recenzi', 'Poznámka (nepovinné)'], RECENZE)
    sheet('IN_TESTY', ['Časová značka', 'E-mailová adresa', 'Skóre'], TESTY)
    sheet('IN_BODY', ['Časová značka', 'Kustod', 'Datum události', 'Typ akce', 'Důvod (co se stalo, z jakého reportu)'], BODY)
    sheet('IN_PROHLIDKY', ['Časová značka', 'E-mail', 'Datum prohlídky', 'Škola / skupina'],
          [[datetime.datetime(2026, 11, 12, 11), LIDE[2]['email'], datetime.date(2026, 11, 12), 'ZŠ Demo, 5. třída'],
           [datetime.datetime(2026, 11, 19, 10), LIDE[14]['email'], datetime.date(2026, 11, 19), 'Gymnázium Demo']])
    sheet('IN_EXPORT', ['ID uživatele', 'Začátek', 'Pozice', 'Stav', 'Hodiny'], [])
    sheet('Log', ['Sinch ID', 'Měsíc', 'Kategorie', 'Body', 'Zdroj', 'Detail', 'Datum'], [])
    sheet('Přehled', [], [])
    sheet('Změnit v Sinchu', ['Sinch ID', 'Jméno', 'Odznak', 'Level (Sinch → nový)'], [])
    sheet('Neznámí', ['Zdroj', 'Hodnota', 'Datum', 'Co s tím'], [])
    out = os.path.join(HERE, 'odznaky_demo.xlsx')
    wb.save(out)
    return out

def ser(x):
    if isinstance(x, datetime.datetime): return {'__d': x.isoformat()}
    if isinstance(x, datetime.date): return {'__d': datetime.datetime(x.year, x.month, x.day, 12).isoformat()}
    return x

if __name__ == '__main__':
    p = build_xlsx()
    data = {
        'pravidla': PRAVIDLA,
        'lide': [['Sinch ID', 'Jméno', 'E-mail', 'Nástup', 'Odchod']] + [[l['id'], l['jmeno'], l['email'], l['nastup'], ''] for l in LIDE],
        'dochazka': [['Datum', 'Část', 'Sinch ID', 'Stav', 'Hodiny', 'Pozice', 'ID účasti']] + DOCH,
        'recenze': [['Časová značka', 'Datum směny', 'Směna', 'Kolik návštěvníků jste oslovili', 'Kolik z nich slíbilo nebo napsalo recenzi', 'Poznámka']] + RECENZE,
        'testy': [['Časová značka', 'E-mailová adresa', 'Skóre']] + TESTY,
        'body': [['Časová značka', 'Kustod', 'Datum události', 'Typ akce', 'Důvod']] + BODY,
        'prohlidky': [['Časová značka', 'E-mail', 'Datum prohlídky', 'Škola / skupina'],
                      [datetime.datetime(2026, 11, 12, 11), LIDE[2]['email'], datetime.date(2026, 11, 12), 'ZŠ Demo, 5. třída'],
                      [datetime.datetime(2026, 11, 19, 10), LIDE[14]['email'], datetime.date(2026, 11, 19), 'Gymnázium Demo']],
    }
    data = json.loads(json.dumps(data, default=ser))
    json.dump(data, open(os.path.join(HERE, 'demo.json'), 'w'), ensure_ascii=False, default=ser)
    print(p, len(DOCH), 'docházka,', len(RECENZE), 'reportů,', len(TESTY), 'testů')
