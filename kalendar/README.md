# Kalendář: týdenní report SUM

Každé pondělí v 7:00 pošle přehled týdne office a osobní report lidem z Provozu a Technika dne. Hlídá i změny v kalendáři.

- Sloupce hledá podle názvu v hlavičce (řádek „Datum“). Přidaný sloupec nic nerozbije.
- Test: `testOffice` pošle náhled jen na první adresu v `TEST_RECIPIENTS`.
- Naostro: v kódu odkomentuj řádek `// const GO_LIVE = true;`.
- Kontakty a zkratky z fermanů jsou v `CONFIG` (CONTACTS, STAFF). Telefony se do repozitáře **nepíšou**, doplní se až v Apps Scriptu.
