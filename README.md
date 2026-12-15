# Signal Space – automatizace

Tady jsou všechny skripty, které nám běží v Google tabulkách. Každý má svou složku a vlastní návod.
Kód se mění jen tady. Do Googlu se nahraje jedním příkazem (viz „Nahrání do Googlu“).

| Složka | Co dělá | Kde běží | Kdy |
|---|---|---|---|
| `kalendar/` | Týdenní report SUM (office + osobní) a upozornění na změny v kalendáři | Tabulka KALENDÁŘ EVENTS A OFF PROGRAM | pondělí 7:00, změny každých 15 min |
| `odznaky/` | Body a odznaky kustodů (Znalosti, Aktivita, Recenze) podle Sinch ID | Tabulka Odznaky kustodů | denně 5:00, docházka 2. v měsíci |
| `demo/` | Vymyšlená data a test výpočtu bez Googlu | jen na počítači | ručně |

## Pravidla

- **Žádná reálná data v repozitáři.** Jen kód a demo data s vymyšlenými lidmi.
- **API klíč Sinch nikdy do kódu ani do tabulky.** Patří do Apps Script → Nastavení projektu → Vlastnosti skriptu → `SINCH_API_KEY`. Klíč má plná admin práva.
- Skripty běží pod firemním účtem (ne osobním), aby fungovaly, i když někdo odejde.
- Každá změna: nejdřív demo, pak naostro.

## Nahrání do Googlu (clasp)

Jednou na počítači:

```
npm install -g @google/clasp
clasp login
```

V každé složce je soubor `.clasp.json` s ID skriptu (najdeš ho v Apps Script → Nastavení projektu → ID skriptu). Pak stačí:

```
cd odznaky
clasp push
```

Bez clasp to jde i ručně: otevři tabulku → Rozšíření → Apps Script → nahraď obsah souborem `Kod.gs` → Uložit.

## Když něco nefunguje

1. Apps Script → Provedení: tam je chyba a čas běhu.
2. V tabulce odznaků list **Neznámí**: co skript nedokázal přiřadit a proč.
3. Kalendář: správce skriptu dostane mail „upozornění pro správce skriptu“.
