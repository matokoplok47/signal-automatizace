# Odznaky kustodů

## Jak to funguje (jednou větou)
Skript bere docházku ze Sinch, reporty a test z formulářů, rozdá body podle listu **Pravidla** a v listu **Změnit v Sinchu** ukáže, komu se má změnit odznak.

## Odkud se berou data

| Kategorie | Zdroj | Co dělá kustod |
|---|---|---|
| Aktivita | Sinch docházka (API, 2. v měsíci) | nic, jen chodí na směny |
| Recenze | Formulář „Report recenzí za směnu“ + docházka Sinch | jeden za směnu vyplní, kolik lidí oslovili |
| Znalosti | Měsíční test + report prohlídek | vyplní test (1× měsíčně) |
| Speciální | Formulář pro zástupce provozu | nic |

**Recenze za celou směnu:** report vyplní jeden člověk. Body dostanou všichni, kdo na té směně podle Sinch **opravdu byli** (stav přítomen nebo pozdě). Kdo nepřišel, body nedostane. Proto musí být směna v Sinchu uzavřená.

## Měsíční postup (zástupce provozu)
1. Uzavři všechny směny v Sinchu (do 1. dne v měsíci).
2. 2. v měsíci se docházka stáhne sama. Ručně: menu **Odznaky → 1. Stáhnout docházku**.
3. Zkontroluj list **Neznámí**.
4. List **Změnit v Sinchu**: přepiš odznaky v Sinchu a do listu Přehled zapiš nový stav do sloupců „… v Sinchu“.

## Listy
- **Pravidla**: všechna čísla (kolik bodů za co). Měníš jen tady.
- **Lidé**: Sinch ID, jméno, e-mail (jen kvůli testu). Nic dalšího.
- **Docházka**: datum, ranní/odpolední, Sinch ID, stav. Bez jmen.
- **Log**: každý bod s důvodem.
- **Přehled**: body a level v každé kategorii.

## Instalace
1. Tabulka → Rozšíření → Apps Script → vlož `Kod.gs` → Uložit.
2. Nastavení projektu → Vlastnosti skriptu → přidej `SINCH_API_KEY`.
3. V tabulce menu **Odznaky → Vytvořit formuláře** a pak **Zapnout automatiku**.
