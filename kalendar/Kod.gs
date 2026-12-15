/**
 * SIGNAL SPACE – PŘEHLED A ZMĚNY Z KALENDÁŘE (Apps Script)
 *
 * 1) TÝDENNÍ REPORT „SUM <číslo týdne>“ – každé pondělí v 7:00, za týden pondělí až neděle:
 *    - report pro celý office: každá akce jako karta (prostor, čas, počet osob, kontakt, poznámka,
 *      kdo má provoz, kdo je technik), k tomu otevírací doba a školní skupiny po dnech,
 *    - osobní report každému ze sloupců PROVOZ a TECHNIK DNE, jen s dny, kdy má službu.
 *    Při spuštění v jiný den než v pondělí (např. test) se pošle report na příští týden.
 *
 * 2) UPOZORNĚNÍ NA ZMĚNY (CHANGE_ALERTS) – kalendář se kontroluje každých 15 minut:
 *    - hlídají se jen dny v nejbližších CHANGE_DAYS_AHEAD dnech,
 *    - mail neodejde hned po úpravě. Čeká se, až se kalendář CHANGE_QUIET_MINUTES minut nezmění
 *      (když někdo upravuje víc věcí po sobě, přijde jeden souhrnný mail až po dokončení úprav),
 *    - posílá se jen mezi CHANGE_FROM_HOUR a CHANGE_TO_HOUR, změny z noci přijdou ráno,
 *    - dostane ho jen ten, kdo má v změněném dni službu (před změnou nebo po ní, takže i ten,
 *      koho někdo ze dne vyškrtl),
 *    - ve sloupcích z CHANGE_IGNORE_COLS se změny nehlídají (H = školní skupiny se mění automaticky
 *      importem z rezervací, hlídání by dělalo spam).
 *
 * Jak kalendář čte:
 *  - každý den je blok řádků, datum je jen v prvním řádku bloku (sloupec A),
 *  - ve sloupci C jsou popisky řádků (Název akce, Čas, Počet osob, Kontaktní osoba, Popis akce),
 *  - přeškrtnutý text = zrušeno, červený text = nepotvrzeno (podle návodu v záhlaví kalendáře),
 *  - lidé se hledají v celém bloku ve sloupcích PROVOZ a TECHNIK DNE (hledají se podle hlavičky), takže zachytí i „Maťo 9:00-15:00“
 *    nebo „od 16:30 Diana“ v dalších řádcích.
 *
 * TEST A NAOSTRO
 *  Dokud je řádek „// const GO_LIVE = true;“ (hned pod tímto komentářem) zakomentovaný, chodí všechny maily
 *  jen na TEST_RECIPIENTS (Matej a Katana) s [TEST → komu by to šlo] v předmětu.
 *  Naostro: smaž na tom řádku „// “ a ulož. Office report pak chodí na OFFICE_EMAILS, osobní reporty lidem
 *  ze sloupců M a N, upozornění na změny lidem na směně. Nic dalšího se spouštět nemusí.
 *
 * INSTALACE (jednou)
 *  1. Kalendář → Rozšíření → Apps Script → smazat obsah → vložit tento kód → Uložit.
 *  2. Vlevo Služby → + → Drive API → Přidat (kvůli fermanu shopu v .xlsx).
 *  3. Nahoře vybrat funkci start → Spustit → povolit přístup.
 *     Hned přijde testovací office report Matejovi a druhý Katani a nastaví se odesílání každé pondělí v 7:00
 *     a hlídání změn v kalendáři.
 *
 * Další funkce: testOffice / testMariana (náhled jen Matejovi), sendNow (pošle report hned podle režimu),
 * showTriggers (vypíše naplánované běhy), stopChangeWatch (vypne hlídání změn), stopAll (vypne vše).
 */

// ============================================================================
// NAOSTRO: smaž „// “ na začátku dalšího řádku a ulož. Dokud je zakomentovaný, chodí vše jen Matejovi a Katani.
// const GO_LIVE = true;
// ============================================================================
const LIVE_ = (typeof GO_LIVE !== 'undefined' && GO_LIVE === true);

const CONFIG = {
  OFFICE_MODE: LIVE_ ? 'LIVE' : 'TEST',     // řídí se řádkem GO_LIVE nahoře
  PERSONAL_MODE: LIVE_ ? 'LIVE' : 'TEST',
  TEST_RECIPIENTS: [
    'DOPLNIT',   // testOffice posílá jen na první adresu
    'DOPLNIT',   // druhá testovací adresa
  ],

  // Listy s kalendářem. Na přelomu roku přidej nový list, aby přehled z konce prosince viděl i leden.
  // Když je stejné datum na více listech, platí první list v seznamu.
  SHEET_NAMES: ['2026_AKTUAL', '2027_AKTUAL'],

  // Kam chodí office report (v režimu LIVE). Další adresu stačí přidat do seznamu.
  OFFICE_EMAILS: [
    'pokladna1@signalspace.com',
    'pokladna2@signalspace.com',
    'booking@signalspace.com',
    'objects@signalspace.com',
  ],
  SENDER_NAME: 'Signal Space – provoz',
  REPLY_TO: '',                               // nepovinné, např. adresa vedoucí provozu

  REPORT_WEEKS: 1,               // kolik týdnů report pokrývá (1 = SUM 42, 2 = SUM 42–43)
  TZ: 'Europe/Prague',
  SEND_HOUR: 7,

  // Upozornění na změny
  CHANGE_ALERTS: true,           // false = posílají se jen týdenní reporty
  CHANGE_DAYS_AHEAD: 14,         // kolik dní dopředu se hlídají změny
  CHANGE_CHECK_MINUTES: 15,      // jak často se kalendář kontroluje (1, 5, 10, 15 nebo 30)
  CHANGE_QUIET_MINUTES: 60,      // kolik minut musí být kalendář beze změny, než mail odejde
  CHANGE_FROM_HOUR: 8,           // posílat od 8:00
  CHANGE_TO_HOUR: 21,            // do 21:00
  CHANGE_IGNORE_COLS: ['ŠKOLNÍ SKUPINY', 'ČAS · JMÉNO · TELEFON'],  // názvy sloupců, jejichž změny se nehlásí (plní se automaticky)
  CHANGES_TO_OFFICE: false,      // true = souhrn změn i na office (podle OFFICE_MODE)

  DATE_COL: 'A',
  LABEL_COL: 'C',
  // Sloupce se hledají podle názvu v hlavičce (řádek s „Datum“), takže přidaný nebo přesunutý sloupec
  // v kalendáři nic nerozbije. Písmena níže jsou jen záloha, kdyby se hlavička nenašla.
  // label = jak se sloupec jmenuje v mailu (když chceš jinak než v hlavičce).
  COLUMNS: {
    EVENT:   [{ h: 'SIGNAL SPACE' }, { h: 'EVENTS' }, { h: 'FOYER' }, { h: 'CZECH BOX' }],  // zápis je vždy akce (karta)
    SIDE:    [{ h: 'PLAYGROUND' }, { h: 'SPACE BREAK' }, { h: 'SPACE OBJECTS' }],           // karta jen když má akce víc než název
    INFO:    [{ h: 'OTEVÍRACÍ DOBA', label: 'Otevírací doba' }, { h: 'ŠKOLNÍ SKUPINY' },
              { h: 'SPACE BREAK OTEVÍRACÍ DOBA', label: 'Space Break otevírací doba' },
              { h: 'ČAS · JMÉNO · TELEFON', label: 'Úklid' }, { h: 'MARKETING' }],
    PROVOZ:  { h: 'PROVOZ' },
    TECHNIK: { h: 'TECHNIK DNE' },
    OPENING: { h: 'OTEVÍRACÍ DOBA' },
    SCHOOL:  { h: 'ŠKOLNÍ SKUPINY' },
  },
  PROGRAM_COLS: ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'P', 'Q'],
  EVENT_COLS: ['D', 'E', 'F', 'M'],
  SIDE_COLS: ['G', 'J', 'L'],
  INFO_COLS: ['I', 'H', 'K', 'P', 'Q'],
  PROVOZ_COL: 'N',
  TECHNIK_COL: 'O',
  OPENING_COL: 'I',
  SCHOOL_COL: 'H',
  LABELS: {},

  // Lidé ze sloupců M a N. Jméno se hledá v celém bloku dne, bez ohledu na diakritiku a velikost písmen.
  // Křestní jméno se hledá automaticky („Adéla“ najde Adélu Kovářovou), do aliases dej přezdívky.
  // Když jméno v kalendáři nemá kontakt, přijde ti upozornění.
  // hello = oslovení v 5. pádě do pozdravu („Ahoj Mariano“).
  // color = barva čtverečku u jména v reportu (paleta Signal Space / Playground, bez žluté).
  // phone = telefon, zobrazí se v reportu za jménem (Dianě a Matejovi doplň).
  // V repozitáři jen ukázka. Skutečné kontakty se doplní až v Apps Scriptu (TODO: přesunout do listu „Kontakty“).
  CONTACTS: [
    { name: 'Adéla Kovářová', phone: '', hello: 'Adélo', email: '', aliases: [] },
    { name: 'Cyril Dvořák',   phone: '', hello: 'Cyrile', email: '', aliases: [] },
  ],
  AUTO_FIRST_NAME: true,

  // ---- Fermany recepce, shopu a kavárny (jiné tabulky) ------------------------
  // Recepce = Google tabulka „Booking & recepce – Timesheets“, shop = .xlsx „OBJECTS | SHOP TIMESHEETS“.
  // Pro .xlsx musí být v Apps Scriptu zapnutá služba Drive API (Služby → + → Drive API).
  // ---- Počasí (jen v osobních reportech lidí z provozu) -------------------------
  // Předpověď z Open-Meteo pro Staroměstskou tržnici. Bezplatné API je pro nekomerční použití;
  // když bude potřeba, doplň apiKey z placeného tarifu a skript použije komerční adresu.
  WEATHER: {
    enabled: true,
    lat: 50.0858, lon: 14.4223,
    apiKey: '',
    // Kdy je den „ošklivý“ (= čekáme víc lidí): pravděpodobnost srážek, úhrn srážek, nejvyšší teplota.
    badRainProb: 60, badRainMm: 2, badColdMax: 3,
  },

  ROSTERS: [
    { key: 'recepce', label: 'Recepce', id: 'DOPLNIT',
      sheetPattern: 'timesh' },   // listy „PROSINEC | timesheet“, „LEDEN | timesheet“…
    { key: 'shop', label: 'Shop', id: 'DOPLNIT', xlsx: true,
      sheetPattern: '^\\d{3,4}(\\s|$)' },   // listy „1026 ŘÍJEN“, „1126“…
    // Kavárna: ferman se doplní (vyplň id a sheets). Jako kontakt se ukazuje jen Antonie, ne telefony baristů.
    { key: 'kavarna', label: 'Space Break', id: '', sheets: [], hidePhones: true,
      contact: { name: 'DOPLNIT', role: 'Provozní manažer kavárny', phone: '',
                 email: '' } },
  ],
  // Lidé z fermanů: code = zkratka ve fermanu (a další varianty v aliases), phone = telefon do reportu.
  STAFF: [
    { code: 'AK', name: 'Adéla Kovářová', phone: '', aliases: [] },
  ],

  // Motto týdne: pořadí = číslo týdne (1. motto = týden 1). Klidně přepiš nebo doplň.
  // MOTTO_OVERRIDE: když vyplníš, použije se místo seznamu (např. na jeden konkrétní týden).
  MOTTO_OVERRIDE: '',
  // Motta na konkrétní týdny (mají přednost před seznamem MOTTOS). Klíč = číslo týdne.
  MOTTOS_BY_WEEK: {
    42: 'Na festivalu nic nejde podle plánu. Naštěstí ho stejně nikdo nečetl.',
    43: 'V neděli se mění čas. Konečně hodina navíc na hledání klíčů od WC.',
    44: '28. října slaví celá republika. My slavíme, když jde otevřít vchod z 28. října.',
    45: 'Čas akce: 21:00 - ?. Otazník je u nás plnohodnotná jednotka času.',
    46: 'Máme sedm komunikačních kanálů. Informace si stejně vždycky najde ten osmý.',
    47: '17. listopadu bojujeme za svobodu. Hlavně za svobodu konečně zjistit, kdo je technik dne.',
    48: 'Za rohem otevírají vánoční trhy. Svařák je cítit až v expozici, berme to jako imerzivní bonus.',
    49: 'Mikuláš nosí dárky jen k potvrzeným akcím. Kdo je v kalendáři červeně, dostane uhlí.',
    50: 'Tržnice stojí od roku 1896. Gaffa páska jí s tím poslední dobou ochotně pomáhá.',
    51: 'Do Vánoc zbývá týden a tři eventy, o kterých zatím nikdo neví.',
  },
  MOTTOS: [
    'Pro většinu návštěvníků je to dnes poprvé. Ať si to zapamatují.',
    'Dobrá směna začíná deset minut před otevřením.',
    'Když svítí všechno, nikdo si toho nevšimne. A přesně o to jde.',
    'Nejlepší otázka od návštěvníka je ta, na kterou umíme odpovědět.',
    'Úsměv u pokladny je první instalace, kterou návštěvník uvidí.',
    'Co nahlásíme dnes, nebude zítra rozbité.',
    'Klid v sále je taky součást díla.',
    'Dobrá předávka směny je půlka práce.',
    'Návštěvník vidí světlo. My hlídáme, aby svítilo správně.',
    'Malé detaily dělají velké recenze.',
    'Když nevíš, zeptej se. Když víš, řekni to dál.',
    'Fronta u pokladny je signál, ne problém.',
    'Každá akce končí až uklizeným foyer.',
    'Galerie je taková, jak se o ni staráme.',
    'Nejsme dozor. Jsme průvodci.',
    'Dobře naplánovaný týden je napůl odpracovaný.',
    'Závadu, kterou nikdo nenahlásil, nikdo neopraví.',
    'Návštěvník si nepamatuje vstupenku, pamatuje si zážitek.',
    'Co je v kalendáři, to platí. Co v něm chybí, to dopiš.',
    'Pomalu je někdy nejrychlejší cesta.',
    'Ticho ve vysílačce je dobré znamení.',
    'Každé dítě v Playgroundu je budoucí návštěvník.',
    'Pořádek v zázemí je pořádek v hlavě.',
    'Když je plno, zpomal. Návštěvníci to poznají.',
    'Dobrá směna je ta, po které se nikdo nemusí omlouvat.',
    'Umění potřebuje tmu, provoz potřebuje přehled.',
    'Zeptej se návštěvníků, jak se jim líbilo. Odpověď je cenná.',
    'Kdo přijde dřív, má klidnější den.',
    'Signal se nevysílá sám.',
    'Instalace jsou křehké. Naše nálada být nemusí.',
    'Dnešní report je zítřejší rozhodnutí.',
    'Vyměnit směnu je v pořádku. Nedat vědět není.',
    'Každá recenze začíná u dveří.',
    'Pozornost je nejlepší zabezpečení.',
    'Dobře vysvětlená cesta je polovina zážitku.',
    'Když se něco pokazí, rozhoduje, jak rychle se to dozvíme.',
    'Víkend je pro návštěvníky. Pro nás je to finále týdne.',
    'Kasa sedí, když sedí každá maličkost.',
    'Nejlepší kolega je ten, kdo předává informace.',
    'Naše práce je nejvíc vidět, když chybí.',
    'Každý sál má svůj rytmus. Poslouchej ho.',
    'Festival je maraton. Šetři síly na sobotu.',
    'Zeptej se kolegy, jestli nepotřebuje pomoct.',
    'Čistá skla, čistý zážitek.',
    'Každý event je pro někoho nejdůležitější večer roku.',
    'Co se dá připravit předem, nemá se řešit večer.',
    'Dobře zamčená galerie znamená klidně spící tým.',
    'Prosinec je kratší, než vypadá. Plánujme dopředu.',
    'Venku se stmívá dřív. Uvnitř svítíme dál.',
    'Poděkuj kolegovi. Stojí to dvě vteřiny.',
    'Konec roku neznamená konec směny.',
    'Díky za každou směnu v tomhle roce.',
    'Nový rok, stejná péče.',
  ],

  // Směny do kalendáře (osobní report): když v kalendáři u jména není čas, použije se výchozí.
  // Podle kontaktů v Provoz expozic: provoz 9:00–20:30, technik po–čt 9:00–17:00, pá–ne 9:00–20:30.
  DEFAULT_SHIFTS: {
    provoz:  { weekday: '09:00-20:30', weekend: '09:00-20:30' },
    technik: { weekday: '09:00-17:00', weekend: '09:00-20:30' },
  },
  LOCATION: 'Signal Space, Rytířská 406/10, Praha 1',
  DEFAULT_EVENT_HOURS: 2,   // délka akce do kalendáře, když je v kalendáři jen začátek (např. „21:00 – ?“)

  CONTACT_NOTE: 'Kdyby ti něco nesedělo nebo potřebuješ výměnu směny, ozvi se co nejdřív vedoucí provozu.',
};

// ============================================================================
// SPOUŠTĚNÍ
// ============================================================================

/**
 * Spuštění: hned pošle testovací office report Matejovi a zvlášť Katani,
 * nastaví odesílání každé pondělí v 7:00 a hlídání změn v kalendáři.
 */
function start() {
  stopAll();
  const r = buildDigest_(loadSheets_(), dateKey_(new Date()), withRoster_(CONFIG), true);
  CONFIG.TEST_RECIPIENTS.forEach(to => {
    MailApp.sendEmail({
      to: to,
      subject: '[TEST → office] ' + r.office.subject,
      htmlBody: r.office.html,
      name: CONFIG.SENDER_NAME,
      inlineImages: inlineImages_(r.office.html),
      attachments: attachments_(r.office.files),
    });
  });
  sendWarnings_(r.warnings);
  createWeeklyTrigger_();
  createChangeTrigger_();
  saveBaseline_(loadSheets_());
  showTriggers();
  Logger.log(LIVE_ ? 'Režim NAOSTRO: od pondělí jde report všem.' : 'Režim TEST: vše chodí jen na ' + CONFIG.TEST_RECIPIENTS.join(', '));
}

/** Pošle hned jen Matejovi osobní report prvního kontaktu (náhled, nic jiného neodejde). */
function testOsobni() {
  previewPerson_(CONFIG.CONTACTS[0].name, CONFIG.TEST_RECIPIENTS[0]);
}

/** Pošle hned jen Matejovi office report (náhled, nic jiného neodejde). */
function testOffice() {
  const r = buildDigest_(loadSheets_(), dateKey_(new Date()), withRoster_(CONFIG), true);
  MailApp.sendEmail({
    to: CONFIG.TEST_RECIPIENTS[0],
    subject: '[TEST → office] ' + r.office.subject,
    htmlBody: r.office.html,
    name: CONFIG.SENDER_NAME,
    inlineImages: inlineImages_(r.office.html),
    attachments: attachments_(r.office.files),
  });
  Logger.log('Odesláno: ' + r.office.subject);
}

/** Náhled osobního reportu libovolného člověka z CONTACTS, poslaný jen na adresu „to“. */
function previewPerson_(name, to) {
  const result = buildDigest_(loadSheets_(), dateKey_(new Date()), withRoster_(CONFIG), true);
  const p = result.personal.find(x => x.name === name);
  if (!p) {
    Logger.log(name + ' nemá v reportovaném týdnu žádnou směnu, nic se neposlalo.');
    return;
  }
  MailApp.sendEmail({
    to: to,
    subject: '[TEST → ' + name + '] ' + p.subject,
    htmlBody: p.html,
    name: CONFIG.SENDER_NAME,
    inlineImages: inlineImages_(p.html),
    attachments: attachments_(p.files),
  });
  Logger.log('Odesláno na ' + to + ': ' + p.subject);
}

/** Pondělní běh. Řídí se OFFICE_MODE a PERSONAL_MODE. */
function sendWeeklyDigest() {
  run_(false);
}

/** Pošle přehled hned, podle aktuálních režimů. */
function sendNow() {
  run_(false);
}

/** Pondělky + hlídání změn, bez testů. */
function setupWeeklyOnly() {
  stopAll();
  createWeeklyTrigger_();
  createChangeTrigger_();
  saveBaseline_(loadSheets_());
  showTriggers();
}

/** Zapne hlídání změn (ostatní naplánované běhy nechá). Aktuální stav kalendáře vezme jako výchozí. */
function startChangeWatch() {
  createChangeTrigger_();
  saveBaseline_(loadSheets_());
  showTriggers();
}

/** Vypne hlídání změn. */
function stopChangeWatch() {
  deleteTriggers_('checkChanges');
  PropertiesService.getScriptProperties().deleteAllProperties();
  showTriggers();
}

/** Zruší veškeré automatické odesílání. */
function stopAll() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
}

/** Vypíše naplánované běhy do protokolu. */
function showTriggers() {
  const list = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  Logger.log('Naplánováno: ' + (list.length ? list.join(', ') : 'nic') +
    ' | office: ' + CONFIG.OFFICE_MODE + ' | osobní: ' + CONFIG.PERSONAL_MODE);
}

function createWeeklyTrigger_() {
  deleteTriggers_('sendWeeklyDigest');
  ScriptApp.newTrigger('sendWeeklyDigest')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(CONFIG.SEND_HOUR)
    .nearMinute(0)
    .inTimezone(CONFIG.TZ)
    .create();
}

function createChangeTrigger_() {
  deleteTriggers_('checkChanges');
  if (!CONFIG.CHANGE_ALERTS) return;
  ScriptApp.newTrigger('checkChanges').timeBased().everyMinutes(CONFIG.CHANGE_CHECK_MINUTES).create();
}

function deleteTriggers_(handler) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === handler)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function loadSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = CONFIG.SHEET_NAMES.map(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return null;
    const range = sh.getDataRange();
    return {
      name: name,
      values: range.getValues(),
      display: range.getDisplayValues(),
      colors: range.getFontColors(),
      lines: range.getFontLines(),
    };
  }).filter(Boolean);
  if (!sheets.length) throw new Error('Nenašel jsem žádný z listů: ' + CONFIG.SHEET_NAMES.join(', '));
  resolveColumns_(sheets[0], CONFIG);
  return sheets;
}

/** Najde sloupce podle hlavičky a přepíše písmena v cfg (PROVOZ_COL, EVENT_COLS…). */
function resolveColumns_(sh, cfg) {
  const dateIdx = col_(cfg.DATE_COL);
  let head = null;
  for (let r = 0; r < Math.min(10, sh.display.length); r++) {
    if (String(sh.display[r][dateIdx]).trim() === 'Datum') { head = sh.display[r]; break; }
  }
  if (!head || !cfg.COLUMNS) return;
  const key = t => norm_(t).trim();
  const letter = i => { let n = i + 1, s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const find = h => {
    const k = key(h);
    let i = head.findIndex(x => key(x) === k);
    if (i < 0) i = head.findIndex(x => key(x).indexOf(k) === 0);
    return i < 0 ? null : letter(i);
  };
  const C = cfg.COLUMNS, missing = [];
  const one = (spec, prop) => { const l = find(spec.h); if (l) { cfg[prop] = l; if (spec.label) cfg.LABELS[l] = spec.label; } else missing.push(spec.h); return l; };
  const many = (list, prop) => {
    const out = [];
    list.forEach(spec => { const l = find(spec.h); if (l) { out.push(l); if (spec.label) cfg.LABELS[l] = spec.label; } else missing.push(spec.h); });
    if (out.length) cfg[prop] = out;
  };
  one(C.PROVOZ, 'PROVOZ_COL'); one(C.TECHNIK, 'TECHNIK_COL'); one(C.OPENING, 'OPENING_COL'); one(C.SCHOOL, 'SCHOOL_COL');
  many(C.EVENT, 'EVENT_COLS'); many(C.SIDE, 'SIDE_COLS'); many(C.INFO, 'INFO_COLS');
  cfg.PROGRAM_COLS = Array.from(new Set(cfg.EVENT_COLS.concat(cfg.SIDE_COLS, cfg.INFO_COLS)));
  cfg.CHANGE_IGNORE = (cfg.CHANGE_IGNORE_COLS || []).map(h => /^[A-Z]{1,2}$/.test(h) ? h : find(h)).filter(Boolean);
  cfg._missingCols = missing;
}

/** forceTest = true: office i osobní maily jdou jen na TEST_RECIPIENTS bez ohledu na režimy. */
function run_(forceTest) {
  const officeMode = forceTest ? 'TEST' : CONFIG.OFFICE_MODE;
  const personalMode = forceTest ? 'TEST' : CONFIG.PERSONAL_MODE;
  if (officeMode === 'LIVE' && !officeTo_()) {
    throw new Error('OFFICE_MODE je LIVE, ale OFFICE_EMAILS je prázdný. Doplň adresy v CONFIG.');
  }

  const sheets = loadSheets_();
  const result = buildDigest_(sheets, dateKey_(new Date()), withRoster_(CONFIG), personalMode === 'TEST');

  send_(officeMode, 'office', officeTo_(), result.office.subject, result.office.html, result.office.files);
  result.personal.forEach(p => send_(personalMode, p.name, p.email, p.subject, p.html, p.files));
  sendWarnings_(result.warnings);

  // Přehled ukázal aktuální stav, změny se od teď počítají od něj
  saveBaseline_(sheets);
  Logger.log('Přehled: office ' + officeMode + ', osobní ' + personalMode + ' (' + result.personal.length +
    '), upozornění: ' + result.warnings.length);
}

/** Adresy office reportu jako jeden řetězec pro MailApp. */
function officeTo_() {
  return (CONFIG.OFFICE_EMAILS || []).map(x => String(x).trim()).filter(Boolean).join(',');
}

function send_(mode, who, to, subject, html, files) {
  if (mode === 'OFF') return;
  if (mode === 'TEST') {
    subject = '[TEST → ' + who + '] ' + subject;
    to = CONFIG.TEST_RECIPIENTS.join(',');
  }
  if (!to) return;
  const msg = { to: to, subject: subject, htmlBody: html, name: CONFIG.SENDER_NAME, inlineImages: inlineImages_(html) };
  if (files && files.length) msg.attachments = attachments_(files);
  if (CONFIG.REPLY_TO) msg.replyTo = CONFIG.REPLY_TO;
  MailApp.sendEmail(msg);
}

function attachments_(files) {
  return (files || []).map(f => Utilities.newBlob(f.content, f.mime, f.name));
}

/** Logo a postavičky se posílají přímo v mailu (cid:), nic se nenačítá z internetu. */
function inlineImages_(html) {
  const out = {};
  Object.keys(ASSETS).forEach(k => {
    if (html.indexOf('cid:' + k) > -1) {
      out[k] = Utilities.newBlob(Utilities.base64Decode(ASSETS[k]), 'image/png', k + '.png');
    }
  });
  return out;
}

function sendWarnings_(warnings) {
  if (!warnings.length) return;
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'Signal Space kalendář: ' + warnings.length + ' upozornění pro správce skriptu',
    htmlBody: '<p>Maily odešly, ale tohle je potřeba dořešit ve skriptu (CONFIG → CONTACTS):</p><ul>' +
      warnings.map(w => '<li>' + esc_(w) + '</li>').join('') + '</ul>',
    name: CONFIG.SENDER_NAME,
  });
}

// ============================================================================
// UPOZORNĚNÍ NA ZMĚNY
// ============================================================================

/**
 * Spouští se každých CHANGE_CHECK_MINUTES minut.
 * Stav: b:<datum> = obsah dne naposledy oznámený lidem, pendingSig/pendingSince = rozpracovaná změna.
 */
function checkChanges() {
  if (!CONFIG.CHANGE_ALERTS) return;
  const props = PropertiesService.getScriptProperties();
  const sheets = loadSheets_();
  const todayKey = dateKey_(new Date());
  const keys = windowKeys_(todayKey, CONFIG.CHANGE_DAYS_AHEAD);
  const headers = readHeaders_(sheets[0], CONFIG);
  const days = readDays_(sheets, keys, CONFIG);
  const stored = props.getProperties();

  // Úklid starých dnů
  Object.keys(stored).forEach(k => {
    if (k.indexOf('b:') === 0 && k.slice(2) < todayKey) props.deleteProperty(k);
  });

  const changed = [];
  days.forEach(day => {
    const snap = daySnapshot_(day, headers, CONFIG);
    const old = stored['b:' + day.key];
    if (!old) { props.setProperty('b:' + day.key, JSON.stringify(snap)); return; } // nový den v okně
    const oldSnap = JSON.parse(old);
    if (JSON.stringify(oldSnap.lines) !== JSON.stringify(snap.lines)) {
      changed.push({ day: day, oldSnap: oldSnap, snap: snap });
    }
  });

  if (!changed.length) {
    props.deleteProperty('pendingSig');
    props.deleteProperty('pendingSince');
    return;
  }

  // Čekání na klid: podpis aktuálního stavu změněných dnů
  const sig = digest_(JSON.stringify(changed.map(c => [c.day.key, c.snap.lines])));
  const now = Date.now();
  if (stored.pendingSig !== sig) {
    props.setProperty('pendingSig', sig);
    props.setProperty('pendingSince', String(now));
    Logger.log('Změna zachycena (' + changed.length + ' dní), čekám na klid.');
    return;
  }
  if (now - Number(stored.pendingSince) < CONFIG.CHANGE_QUIET_MINUTES * 60000) return;

  const hour = Number(Utilities.formatDate(new Date(), CONFIG.TZ, 'H'));
  if (hour < CONFIG.CHANGE_FROM_HOUR || hour >= CONFIG.CHANGE_TO_HOUR) return;

  sendChangeMails_(changed, headers);

  changed.forEach(c => props.setProperty('b:' + c.day.key, JSON.stringify(c.snap)));
  props.deleteProperty('pendingSig');
  props.deleteProperty('pendingSince');
}

function sendChangeMails_(changed, headers) {
  const result = buildChangeMails_(changed, CONFIG, CONFIG.PERSONAL_MODE === 'TEST',
    SpreadsheetApp.getActiveSpreadsheet().getUrl());
  result.personal.forEach(p => send_(CONFIG.PERSONAL_MODE, p.name, p.email, p.subject, p.html));
  if (CONFIG.CHANGES_TO_OFFICE) {
    send_(CONFIG.OFFICE_MODE, 'office', officeTo_(), result.office.subject, result.office.html);
  }
  sendWarnings_(result.warnings);
  Logger.log('Změny odeslány: ' + changed.length + ' dní, ' + result.personal.length + ' lidí.');
}

/** Ulož aktuální stav všech dnů v okně jako výchozí (po přehledu nebo při zapnutí hlídání). */
function saveBaseline_(sheets) {
  const props = PropertiesService.getScriptProperties();
  const keys = windowKeys_(dateKey_(new Date()), CONFIG.CHANGE_DAYS_AHEAD);
  const headers = readHeaders_(sheets[0], CONFIG);
  const all = {};
  readDays_(sheets, keys, CONFIG).forEach(day => {
    all['b:' + day.key] = JSON.stringify(daySnapshot_(day, headers, CONFIG));
  });
  props.setProperties(all);
  props.deleteProperty('pendingSig');
  props.deleteProperty('pendingSince');
}

function digest_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8));
}

// ============================================================================
// ČTENÍ KALENDÁŘE
// ============================================================================

/** Vrátí dny v okně: [{key, blocks:[{rows:[{label, cells:{col:{text,struck,red}}}]}]}] */
function readDays_(sheets, keys, cfg) {
  const wanted = new Set(keys);
  const found = {};
  const dateIdx = col_(cfg.DATE_COL);
  const labelIdx = col_(cfg.LABEL_COL);
  const readCols = cfg.PROGRAM_COLS.concat([cfg.PROVOZ_COL, cfg.TECHNIK_COL]);

  sheets.forEach(sh => {
    let curKey = null;
    for (let r = 0; r < sh.values.length; r++) {
      const a = sh.values[r][dateIdx];
      if (a instanceof Date && !isNaN(a)) curKey = dateKey_(a);
      else if (String(sh.display[r][dateIdx] || '').trim() === 'Datum') { curKey = null; continue; }
      if (!curKey || !wanted.has(curKey)) continue;
      if (found[curKey] && found[curKey].sheet !== sh.name) continue; // první list vyhrává

      const day = found[curKey] = found[curKey] || { key: curKey, sheet: sh.name, rows: [] };
      const row = { label: String(sh.display[r][labelIdx] || '').trim(), cells: {} };
      readCols.forEach(c => {
        const i = col_(c);
        const text = String(sh.display[r][i] || '').trim();
        if (!text) return;
        if (/^[A-Za-zÀ-ž\-]$/.test(text)) return; // jednotlivá písmena přes buňky (dekorace)
        row.cells[c] = {
          text: text,
          struck: String((sh.lines[r] || [])[i] || '').indexOf('line-through') > -1,
          red: isRed_((sh.colors[r] || [])[i]),
        };
      });
      day.rows.push(row);
    }
  });
  return keys.map(k => found[k] || { key: k, rows: [] });
}

/** Hlavičky sloupců z řádku, kde je v A „Datum“. */
function readHeaders_(sh, cfg) {
  const dateIdx = col_(cfg.DATE_COL);
  for (let r = 0; r < Math.min(10, sh.display.length); r++) {
    if (String(sh.display[r][dateIdx]).trim() === 'Datum') {
      const h = {};
      cfg.PROGRAM_COLS.concat([cfg.PROVOZ_COL, cfg.TECHNIK_COL])
        .forEach(c => h[c] = (cfg.LABELS && cfg.LABELS[c]) || String(sh.display[r][col_(c)] || c).trim());
      return h;
    }
  }
  return {};
}

// ============================================================================
// SESTAVENÍ MAILŮ
// ============================================================================

const FOOTER_NOTE = 'Automatický přehled z kalendáře Signal Space. Platí vždy aktuální stav v kalendáři.';

function buildDigest_(sheets, todayKey, cfg, testMode) {
  const start = reportStart_(todayKey);
  const keys = windowKeys_(start, 7 * (cfg.REPORT_WEEKS || 1));
  const headers = readHeaders_(sheets[0], cfg);
  const days = readDays_(sheets, keys, cfg);
  const range = shortDate_(keys[0]) + ' – ' + shortDate_(keys[keys.length - 1]);
  const weekNo = isoWeek_(keys[0]);
  const lastWeek = isoWeek_(keys[keys.length - 1]);
  const sum = 'SUM ' + weekNo + (lastWeek !== weekNo ? '–' + lastWeek : '');
  const warnings = ((cfg._roster && cfg._roster.warnings) || []).slice();
  (cfg._missingCols || []).forEach(h => warnings.push('V hlavičce kalendáře chybí sloupec „' + h + '“. Zkontroluj CONFIG → COLUMNS.'));
  if (cfg._weather && cfg._weather.warning) warnings.push(cfg._weather.warning);

  // Kdo má kdy službu
  const contacts = cfg.CONTACTS.map(c => ({
    name: c.name,
    hello: c.hello || String(c.name).split(/\s+/)[0],
    email: String(c.email || '').trim(),
    patterns: patternsFor_(c, cfg.AUTO_FIRST_NAME),
    days: [],
  }));

  days.forEach(day => {
    const staffText = norm_(staffTexts_(day, cfg).join(' '));
    contacts.forEach(c => {
      if (c.patterns.some(p => staffText.indexOf(' ' + p + ' ') > -1)) c.days.push(day);
    });
    // Jména, která nikomu neodpovídají
    staffNames_(day, cfg).forEach(n => {
      const nn = norm_(n);
      const known = contacts.some(c => c.patterns.some(p => nn.indexOf(' ' + p + ' ') > -1));
      const msg = 'V kalendáři je „' + n + '“, ale nemá kontakt.';
      if (!known && warnings.indexOf(msg) < 0) warnings.push(msg);
    });
  });

  // Office
  const eventCount = days.reduce((n, d) => n + dayEvents_(d, headers, cfg).length, 0);
  const eventsIcs = buildEventsIcs_(days, headers, cfg, sum);
  const eventsIcsName = 'akce-' + sum.replace(/\s+/g, '').replace('–', '-') + '.ics';
  const officeHtml = mailHtml_({
    eyebrow: 'Týdenní report',
    title: [sum, range],
    face: 'faceWeek',
    motto: mottoFor_(weekNo, cfg),
    intro: 'Ahoj, tady je týden ' + weekNo + '. ' +
      (eventCount ? (eventCount === 1 ? 'Máme jednu akci.' : 'Máme ' + eventCount + ' ' + plural_(eventCount, 'akci', 'akce', 'akcí') + '.') +
        ' U každé najdeš prostor, čas a kdo má provoz a techniku.' : 'Žádné akce, jen běžný provoz.'),
    body: weekOverview_(days, headers, cfg) + teamLegend_(contacts, cfg) + rosterLegend_(keys, cfg) +
      (eventsIcs.count ? '<div style="font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black + ';padding:14px 0 0 0">' +
        'Všechny akce týdne jsou v příloze <b>' + esc_(eventsIcsName) + '</b>. Jednotlivou akci přidáš tlačítkem <b>+ Do kalendáře</b>.</div>' : '') +
      days.map(d => dayHtml_(d, headers, cfg, null)).join(''),
    note: FOOTER_NOTE,
  });

  // Osobní
  const personal = [];
  contacts.forEach(c => {
    if (!c.days.length) return;
    if (!c.email) {
      warnings.push(c.name + ' má tento týden službu, ale ve skriptu nemá e-mail.');
      if (!testMode) return;
    }
    const me = cfg.CONTACTS.find(x => x.name === c.name);
    const shifts = [];
    c.days.forEach(d => shiftsFor_(d, cfg, me).forEach(sh => shifts.push(Object.assign({ day: d }, sh))));
    const icsName = 'smeny-' + sum.replace(/\s+/g, '').replace('–', '-') + '.ics';
    personal.push({
      name: c.name, email: c.email,
      files: shifts.length ? [{ name: icsName, mime: 'text/calendar', content: buildIcs_(shifts, me, headers, cfg, sum) }] : [],
      subject: sum + ': tvoje směny ' + range + ' (' + c.days.length + '×)',
      html: mailHtml_({
        eyebrow: 'Tvoje směny',
        title: [sum, 'Ahoj ' + c.hello],
        face: 'faceMe',
        motto: mottoFor_(weekNo, cfg),
        intro: (keys.length > 7 ? 'V těchto dvou týdnech' : 'Tento týden') + ' (' + range + ') jsi v kalendáři zapsaný/á na ' +
          c.days.length + ' ' + plural_(c.days.length, 'den', 'dny', 'dní') + '. U tvého jména je v kartách „(ty)“.',
        body: chipsHtml_(c.days.map(d => longDate_(d.key))) +
          (shifts.some(sh => sh.role === 'Provoz') ? weatherBlockHtml_(keys, cfg) : '') +
          calendarHintHtml_(icsName, shifts.length) +
          c.days.map(d => dayHtml_(d, headers, cfg, me)).join(''),
        outro: cfg.CONTACT_NOTE,
        note: FOOTER_NOTE,
      }),
    });
  });

  return {
    office: { subject: sum + ': Signal Space ' + range, html: officeHtml,
      files: eventsIcs.count ? [{ name: eventsIcsName, mime: 'text/calendar', content: eventsIcs.content }] : [] },
    personal: personal,
    warnings: warnings,
  };
}

/** Přehled týdne nahoře: dny se změnou otevírací doby a akce. */
function weekOverview_(days, headers, cfg) {
  const rows = [];
  days.forEach(d => {
    const op = openingOf_(d, cfg);
    const ev = dayEvents_(d, headers, cfg).filter(e => !e.allStruck).map(e => plain_(e.title.join(' · ')) || 'akce');
    if (!op && !ev.length) return;
    rows.push([longDate_(d.key), [op ? '<b>' + esc_(op) + '</b>' : '', ev.length ? esc_(ev.join(', ')) : ''].filter(Boolean).join(' · ')]);
  });
  if (!rows.length) return '';
  return '<div style="padding:18px 0 0 0">' + label_('Tento týden') +
    '<div style="height:6px;line-height:0;font-size:0">&nbsp;</div>' + rowsTable_(rows, { topRule: true }) + '</div>';
}

/** Motto pro daný týden (podle čísla týdne, dokola). */
function mottoFor_(week, cfg) {
  if (cfg.MOTTO_OVERRIDE) return cfg.MOTTO_OVERRIDE;
  if (cfg.MOTTOS_BY_WEEK && cfg.MOTTOS_BY_WEEK[week]) return cfg.MOTTOS_BY_WEEK[week];
  const list = cfg.MOTTOS || [];
  return list.length ? list[(week - 1) % list.length] : '';
}

/** Pondělí reportu: v pondělí tento týden, jinak příští pondělí. */
function reportStart_(todayKey) {
  const dow = keyToDate_(todayKey).getUTCDay(); // 0 = neděle, 1 = pondělí
  return dow === 1 ? todayKey : addDays_(todayKey, (8 - dow) % 7);
}

/** Číslo týdne podle ISO (pondělí je první den, týden 1 obsahuje první čtvrtek roku). */
function isoWeek_(key) {
  const d = keyToDate_(key);
  const dow = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dow);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1, 12));
  return Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
}

/** Všechen text ze sloupců M a N v bloku dne. */
function staffTexts_(day, cfg) {
  const out = [];
  day.rows.forEach(r => [cfg.PROVOZ_COL, cfg.TECHNIK_COL].forEach(c => {
    if (r.cells[c]) out.push(r.cells[c].text);
  }));
  return out;
}

/** Jména pro kontrolu chybějících kontaktů: části bez čísel ze sloupců M a N. */
function staffNames_(day, cfg) {
  const out = [];
  staffTexts_(day, cfg).forEach(t => {
    t.split(/[,;\/\n+]+|\s+a\s+/).forEach(p => {
      p = p.trim();
      if (!p || /\d/.test(p) || p.length < 3) return;
      if (/^(od|do|cca|celý den|volno|\?)/i.test(p)) return;
      out.push(p);
    });
  });
  return out;
}

function cellsOf_(day, col) {
  return day.rows.map(r => r.cells[col]).filter(Boolean);
}

function fmtProgramCell_(cell, label, isSchool) {
  let t = cell.text;
  const l = norm_(label).trim();
  const num = /^\d+([.,]0+)?$/.test(t);
  if (isSchool && num) t = String(parseInt(t, 10)) + ' žáků';
  else if (l === 'nazev akce') t = '<b>' + esc_(t) + '</b>';
  else if (l === 'pocet osob' && num) t = String(parseInt(t, 10)) + ' osob';
  else if (l === 'kontaktni osoba' && !/\d{1,2}[:.]\d{2}/.test(t)) t = 'kontakt: ' + esc_(t);
  else t = esc_(t);
  return decorate_(t, cell);
}

function fmtCell_(cell) {
  return decorate_(esc_(cell.text), cell);
}

// ============================================================================
// DESIGN (Signal Space: černobílé bloky, verzálky, barevné postavičky)
// ============================================================================

const SS = {
  black: '#000000',
  white: '#ffffff',
  line: '#dcdcdc',
  red: '#E20613',
  orange: '#EE7D00',
  font: "'Helvetica Neue',Helvetica,Arial,sans-serif",
};

/** Text v černém bloku jako na plakátech (každý řádek vlastní blok). */
function blockLines_(lines, size, bg, fg) {
  if (!bg) {
    return lines.map((l, i) => '<div style="font-family:' + SS.font + ';font-size:' + size + 'px;line-height:1.02;font-weight:700;' +
      'text-transform:uppercase;letter-spacing:-0.5px;color:' + SS.black + ';padding:0 0 ' + (i < lines.length - 1 ? Math.round(size * 0.12) : 0) + 'px 0">' +
      esc_(l) + '</div>').join('');
  }
  return lines.map(l =>
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr>' +
    '<td style="background:' + (bg || SS.black) + ';color:' + (fg || SS.white) + ';font-family:' + SS.font +
    ';font-size:' + size + 'px;line-height:1.1;font-weight:700;text-transform:uppercase;letter-spacing:0.2px;' +
    'padding:' + Math.round(size * 0.22) + 'px ' + Math.round(size * 0.4) + 'px">' + esc_(l) + '</td></tr></table>' +
    '<div style="height:' + Math.max(3, Math.round(size * 0.12)) + 'px;line-height:0;font-size:0">&nbsp;</div>'
  ).join('');
}

function tag_(text, bg, fg, outline) {
  return '<span style="display:inline-block;background:' + bg + ';color:' + fg + ';' + (outline ? 'border:1px solid ' + fg + ';' : '') + 'font-family:' + SS.font +
    ';font-size:10px;line-height:1;font-weight:700;text-transform:uppercase;letter-spacing:0.6px;padding:3px 5px;' +
    'vertical-align:1px">' + esc_(text) + '</span>';
}

function label_(text) {
  return '<span style="font-family:' + SS.font + ';font-size:12px;font-weight:700;text-transform:uppercase;' +
    'letter-spacing:0.8px;color:' + SS.black + '">' + esc_(text) + '</span>';
}

function chipsHtml_(items) {
  return '<div style="margin:4px 0 8px 0">' + items.map(t =>
    '<span style="display:inline-block;background:' + SS.black + ';color:' + SS.white + ';font-family:' + SS.font +
    ';font-size:12px;font-weight:700;text-transform:uppercase;padding:5px 8px;margin:0 4px 4px 0">' + esc_(t) + '</span>'
  ).join('') + '</div>';
}

function decorate_(html, cell) {
  if (cell.struck) html = '<s>' + html + '</s>';
  if (cell.red) html += ' ' + tag_('nepotvrzeno', SS.white, SS.black, true);
  return html;
}

/** Celý mail: hlavička s logem, titulek v blocích, postavička, obsah, patička. */
function mailHtml_(o) {
  const p = 'font-family:' + SS.font + ';color:' + SS.black + ';';
  let h = '<!doctype html><html><body style="margin:0;padding:0;background:' + SS.white + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:' + SS.white + '"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:640px;border-collapse:collapse">';

  // Hlavička
  h += '<tr><td style="padding:0 0 36px 0"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td valign="top"><img src="cid:ssLogo" width="150" height="60" alt="SIGNAL SPACE" style="display:block;border:0;width:150px;height:60px"></td>' +
    '<td valign="top" align="right" style="' + p + 'font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:1px;line-height:1.5">' +
    esc_(o.eyebrow) + '<br>Galerie digitálního umění</td></tr></table></td></tr>';

  // Titulek + postavička
  h += '<tr><td style="padding:0 0 20px 0"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td valign="bottom">' + blockLines_([o.title[0]], 56) + '<div style="height:6px;line-height:0;font-size:0">&nbsp;</div>' +
    blockLines_(o.title.slice(1), 28) + '</td>' +
    '</tr></table></td></tr>';

  if (o.motto) {
    h += '<tr><td style="padding:4px 0 24px 0"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr>' +
      '<td width="6" style="background:' + SS.black + '"></td>' +
      '<td style="padding:4px 0 4px 16px">' +
      '<div style="' + p + 'font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px;padding:0 0 6px 0">Motto týdne</div>' +
      '<div style="' + p + 'font-size:20px;line-height:1.3;font-weight:700">' + esc_(o.motto) + '</div>' +
      '</td></tr></table></td></tr>';
  }
  if (o.intro) h += '<tr><td style="' + p + 'font-size:16px;line-height:1.5;font-weight:500;padding:0 0 8px 0">' + esc_(o.intro) + '</td></tr>';
  h += '<tr><td>' + o.body + '</td></tr>';
  if (o.outro) h += '<tr><td style="' + p + 'font-size:15px;line-height:1.5;font-weight:500;padding:28px 0 0 0">' + esc_(o.outro) + '</td></tr>';
  if (o.cta) {
    h += '<tr><td style="padding:24px 0 0 0"><table role="presentation" cellpadding="0" cellspacing="0" border="0"><tr>' +
      '<td style="background:' + SS.black + '"><a href="' + esc_(o.cta.url) + '" style="display:inline-block;padding:12px 18px;' +
      p + 'color:' + SS.white + ';font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px;text-decoration:none">' +
      esc_(o.cta.text) + ' &rarr;</a></td></tr></table></td></tr>';
  }

  // Patička
  h += '<tr><td style="padding:40px 0 0 0"><div style="' + p + 'font-size:11px;line-height:1.5;padding:0 0 10px 0">' +
    esc_(o.note || '') + '</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td style="background:' + SS.black + ';color:' + SS.white + ';' + 'font-family:' + SS.font + ';font-size:11px;font-weight:700;' +
    'text-transform:uppercase;letter-spacing:0.8px;padding:12px 14px">Signal Space &nbsp;/&nbsp; Rytířská 406/10, Praha 1</td>' +
    '</tr></table></td></tr>';

  return h + '</table></td></tr></table></body></html>';
}

function dayLabelHtml_(key, extra) {
  return '<div style="height:34px;line-height:0;font-size:0">&nbsp;</div>' +
    '<div style="border-top:4px solid ' + SS.black + ';padding:10px 0 10px 0;font-family:' + SS.font + ';font-size:26px;line-height:1;font-weight:700;' +
    'text-transform:uppercase;letter-spacing:-0.3px;color:' + SS.black + '">' + esc_(longDate_(key)) +
    (extra ? '&nbsp;&nbsp;<span style="font-size:26px">&rarr;&nbsp;' + esc_(extra) + '</span>' : '') + '</div>';
}

/** Akce dne: jedna karta na prostor, prostory se stejným obsahem se sloučí. */
function dayEvents_(day, headers, cfg) {
  const events = [];
  cfg.EVENT_COLS.concat(cfg.SIDE_COLS || []).forEach(c => {
    const ev = { spaces: [cap_(headers[c] || c)], title: [], time: [], people: [], contact: [], note: [], struck: false, red: false };
    let any = false;
    day.rows.forEach(r => {
      const cell = r.cells[c];
      if (!cell) return;
      any = true;
      if (cell.struck) ev.struck = true;
      if (cell.red) ev.red = true;
      const l = norm_(r.label).trim();
      const t = cell.text;
      const html = decorate_(esc_(t), cell);
      const timeLike = /\d{1,2}[:.]\d{2}/.test(t) && !/[a-zá-ž]{4,}/i.test(t);
      if (l === 'nazev akce') ev.title.push(html);
      else if (l === 'cas' || timeLike) ev.time.push(html);
      else if (l === 'pocet osob') ev.people.push(/^\d+([.,]0+)?$/.test(t) ? decorate_(String(parseInt(t, 10)) + ' osob', cell) : html);
      else if (l === 'kontaktni osoba') ev.contact.push(html);
      else ev.note.push(html);
    });
    if (!any) return;
    const side = (cfg.SIDE_COLS || []).indexOf(c) > -1;
    if (side && !ev.time.length && !ev.people.length && !ev.contact.length && !ev.note.length) return;
    ev.allStruck = day.rows.some(r => r.cells[c] && r.cells[c].struck && norm_(r.label).trim() === 'nazev akce') ||
      day.rows.every(r => !r.cells[c] || r.cells[c].struck);
    const sig = JSON.stringify([ev.title, ev.time, ev.people, ev.contact, ev.note]);
    const same = events.find(e => e.sig === sig);
    if (same) same.spaces.push(ev.spaces[0]);
    else { ev.sig = sig; events.push(ev); }
  });
  return mergeByTitle_(events);
}

/** Stejně pojmenované akce v jednom dni (např. SIGNAL FESTIVAL ve více prostorech) → jedna karta. */
function mergeByTitle_(events) {
  const out = [];
  events.forEach(ev => {
    const key = ev.title.length ? JSON.stringify(ev.title) : null;
    const host = key && out.find(o => o.key === key);
    if (!host) { out.push({ key: key, parts: [ev] }); return; }
    host.parts.push(ev);
  });
  return out.map(g => {
    if (g.parts.length === 1) return g.parts[0];
    const m = { spaces: [], title: g.parts[0].title, time: [], people: [], contact: [], note: [],
      red: g.parts.some(p => p.red), allStruck: g.parts.every(p => p.allStruck) };
    g.parts.forEach(p => { m.spaces = m.spaces.concat(p.spaces); });
    ['time', 'people', 'contact', 'note'].forEach(f => {
      const vals = g.parts.map(p => p[f].join(' · '));
      const filled = vals.filter(Boolean);
      if (!filled.length) return;
      if (filled.length === vals.length && filled.every(v => v === filled[0])) { m[f] = [filled[0]]; return; }
      m[f] = [g.parts.filter(p => p[f].length)
        .map(p => '<b>' + esc_(p.spaces.join(' / ')) + ':</b> ' + p[f].join(' · '))
        .join('<br>')];
    });
    return m;
  });
}

/** Info ke dni (otevírací doba, školní skupiny…), bez akcí. */
function dayInfo_(day, headers, cfg) {
  const out = [];
  const asEvents = dayEvents_(day, headers, cfg).reduce((a, e) => a.concat(e.spaces), []);
  cfg.INFO_COLS.concat(cfg.SIDE_COLS || []).forEach(c => {
    if (asEvents.indexOf(cap_(headers[c] || c)) > -1) return;
    const parts = [];
    day.rows.forEach(r => {
      const cell = r.cells[c];
      if (cell) parts.push(fmtProgramCell_(cell, r.label, c === cfg.SCHOOL_COL));
    });
    if (parts.length) out.push([cap_(headers[c] || c), parts.join(' · ')]);
  });
  const merged = [];
  out.forEach(r => {
    const same = merged.find(m => m[1] === r[1]);
    if (same) same[0] += ' / ' + r[0]; else merged.push(r.slice());
  });
  return merged;
}

// ---- Lidé a barvy ----------------------------------------------------------

/** Kontakty s normalizovanými jmény pro hledání v textu. */
function peopleIndex_(cfg) {
  return cfg.CONTACTS.map(c => ({ c: c, patterns: patternsFor_(c, cfg.AUTO_FIRST_NAME) }));
}

function textOn_(hex) {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex || '');
  if (!m) return SS.black;
  const lum = (0.299 * parseInt(m[1], 16) + 0.587 * parseInt(m[2], 16) + 0.114 * parseInt(m[3], 16)) / 255;
  return lum > 0.5 ? SS.black : SS.white;
}

/** Jméno s barevným čtverečkem. me = osobní report (u vlastního jména je „(ty)“). */
function personChip_(text, contact, me) {
  const isMe = me && contact && me.name === contact.name;
  const dot = '';
  return '<span style="white-space:nowrap;margin:0 12px 0 0">' + dot +
    '<b style="font-family:' + SS.font + ';font-size:15px;font-weight:700;color:' + SS.black + '">' + esc_(text) + '</b>' +
    (isMe ? '<span style="font-family:' + SS.font + ';font-size:15px;color:' + SS.black + '"> (ty)</span>' : '') +
    (contact && contact.phone ? phoneHtml_(contact.phone) : '') + '</span>';
}

/** Telefon jako odkaz (v telefonu se dá rovnou vytočit). Značka ph: hlídá, aby se v řádku neopakoval. */
function phoneHtml_(phone) {
  const d = String(phone).replace(/\D/g, '');
  if (!d) return '';
  const intl = d.length === 9 ? '+420' + d : '+' + d;
  const shown = d.length === 9 ? d.replace(/(\d{3})(\d{3})(\d{3})/, '$1 $2 $3') : phone;
  return '<!--ph:' + d + '--><span style="font-family:' + SS.font + ';font-size:15px;font-weight:500"> <a href="tel:' + intl +
    '" style="color:' + SS.black + ';text-decoration:underline">' + esc_(shown) + '</a></span><!--/ph-->';
}

/** V jednom řádku nech u každého čísla jen první výskyt. */
function dedupePhones_(html) {
  const seen = {};
  return html.replace(/<!--ph:(\d+)-->[\s\S]*?<!--\/ph-->/g, (m, d) => (seen[d] ? '' : (seen[d] = 1, m)));
}

/** V textu ze sloupců M/N označí jména barevným čtverečkem, zbytek (časy, poznámky) nechá. */
function highlightStaff_(text, cfg, me) {
  const idx = peopleIndex_(cfg);
  const find = n => { n = n.trim(); if (n.length < 3) return null; const p = idx.find(x => x.patterns.indexOf(n) > -1); return p ? p.c : null; };
  const t = String(text).split(/([\s,;\/+]+)/);
  let out = '';
  for (let i = 0; i < t.length;) {
    if (i % 2 === 1) { out += /[,;]/.test(t[i]) ? ' ' : esc_(t[i]); i++; continue; }
    let hit = null, span = 1, shown = t[i];
    if (i + 2 < t.length && /^\s+$/.test(t[i + 1])) {
      hit = find(norm_(t[i] + ' ' + t[i + 2]));
      if (hit) { span = 3; shown = t[i] + ' ' + t[i + 2]; }
    }
    if (!hit) hit = find(norm_(t[i]));
    out += hit ? personChip_(shown, hit, me) : esc_(t[i]);
    i += span;
  }
  return out;
}

function staffHtml_(cells, cfg, me) {
  let n = 0;
  return dedupePhones_(cells.map(x => {
    let h = highlightStaff_(x.text, cfg, me);
    if (x.struck) h = '<s>' + strikeChips_(h) + '</s>';
    return h;
  }).join(' ').replace(/<span[^>]*> \(ty\)<\/span>/g, m => (n++ ? '' : m))); // „(ty)“ a telefon jen jednou
}

function missing_() {
  return tag_('nezapsáno', SS.white, SS.black, true);
}

function staffRows_(day, headers, cfg, me) {
  const provoz = cellsOf_(day, cfg.PROVOZ_COL);
  const technik = cellsOf_(day, cfg.TECHNIK_COL);
  return [
    [cap_(headers[cfg.PROVOZ_COL] || 'Provoz'), provoz.length ? staffHtml_(provoz, cfg, me) : missing_()],
    [cap_(headers[cfg.TECHNIK_COL] || 'Technik dne'), technik.length ? staffHtml_(technik, cfg, me) : missing_()],
  ];
}

/** Legenda: kdo je tento týden na směně a kolikrát. */
function teamLegend_(contacts, cfg) {
  const on = contacts.filter(c => c.days.length);
  if (!on.length) return '';
  return '<div style="padding:18px 0 0 0">' + label_('Na směně tento týden') + '<div style="padding:6px 0 0 0">' +
    on.map(c => personChip_(c.name + '  ' + c.days.length + '×', cfg.CONTACTS.find(x => x.name === c.name), null)).join(' ') +
    '</div></div>';
}

// ---- Tabulky a karty ---------------------------------------------------------

function rowsTable_(rows, opts) {
  opts = opts || {};
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse' +
    (opts.topRule ? ';border-top:2px solid ' + SS.black : '') + '">' +
    rows.map((r, i) => {
      const border = i < rows.length - 1 ? 'border-bottom:1px solid ' + SS.line + ';' : '';
      return '<tr><td width="150" valign="top" style="' + border + 'padding:11px 0 9px 12px">' + label_(r[0]) + '</td>' +
        '<td valign="top" style="' + border + 'font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black +
        ';padding:8px 12px 8px 6px">' + r[1] + '</td></tr>';
    }).join('') + '</table>';
}

/** Recepce a shop ke dni s akcemi: rámeček nad kartami akcí. */
function teamStripHtml_(rows) {
  return '<div style="height:10px;line-height:0;font-size:0">&nbsp;</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:2px solid ' + SS.black + '">' +
    '<tr><td>' + rowsTable_(rows) + '</td></tr></table>';
}

function openingOf_(day, cfg) {
  return cellsOf_(day, cfg.OPENING_COL).filter(x => !x.struck).map(x => x.text).join(' ').trim();
}
function isClosed_(day, cfg) {
  return /zav[řr]eno/i.test(openingOf_(day, cfg)) && !/\d/.test(openingOf_(day, cfg));
}

function dayHtml_(day, headers, cfg, me) {
  const opening = openingOf_(day, cfg);
  let h = dayLabelHtml_(day.key, opening);
  if (isClosed_(day, cfg) && !dayEvents_(day, headers, cfg).length) {
    return h + '<div style="font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black + '">' +
      'Galerie, kavárna i shop mají zavřeno.</div>';
  }
  if (me) {
    const w = weatherFor_(day.key, cfg);
    if (w && shiftsFor_(day, cfg, me).some(sh => sh.role === 'Provoz')) {
      h += '<div style="font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black + ';padding:2px 0 8px 0">Počasí: ' +
        weatherLine_(w, cfg) + '</div>';
    }
    h += shiftBarHtml_(day, headers, cfg, me);
  }
  const events = dayEvents_(day, headers, cfg);
  const info = dayInfo_(day, headers, cfg).filter(r => !opening || plain_(r[1]) !== opening); // otevírací doba je už v nadpisu dne
  const staff = staffRows_(day, headers, cfg, me);
  const roster = rosterRows_(day.key, cfg);

  if (!events.length) {
    return h + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:2px solid ' + SS.black + '">' +
      '<tr><td style="padding:8px 12px;font-family:' + SS.font + ';font-size:14px;font-weight:700;text-transform:uppercase;letter-spacing:0.6px;color:' + SS.black + '">Bez akcí, běžný provoz</td></tr>' +
      (info.length ? '<tr><td>' + rowsTable_(info, { topRule: true }) + '</td></tr>' : '') +
      '<tr><td>' + rowsTable_(staff.concat(roster), { topRule: true }) + '</td></tr></table>';
  }

  if (info.length) h += rowsTable_(info);
  if (roster.length) h += teamStripHtml_(roster);

  events.forEach(ev => {
    const title = ev.title.length ? ev.title.join(' · ').replace(/<\/?b>/g, '') : 'Bez názvu';
    const details = [];
    if (ev.time.length) details.push(['Čas', ev.time.join(' · ')]);
    if (ev.people.length) details.push(['Počet osob', ev.people.join(' · ')]);
    if (ev.contact.length) details.push(['Kontakt', ev.contact.join(' · ')]);
    if (ev.note.length) details.push(['Poznámka', ev.note.join(' · ')]);
    h += '<div style="height:12px;line-height:0;font-size:0">&nbsp;</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:2px solid ' + SS.black + '">' +
      '<tr><td style="background:' + SS.black + ';padding:0"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
      '<td valign="top" style="padding:10px 12px 11px 12px">' +
      '<div style="font-family:' + SS.font + ';font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px;color:' + SS.white + ';padding:0 0 4px 0">' +
      esc_(ev.spaces.join(' / ')) + '</div>' +
      '<div style="font-family:' + SS.font + ';font-size:21px;line-height:1.2;font-weight:700;text-transform:uppercase;color:' + SS.white + '">' +
      title + (ev.allStruck ? ' ' + tag_('zrušeno', SS.white, SS.black) : '') + '</div></td>' +
      (!me && !ev.allStruck
        ? '<td valign="middle" align="right" width="150" style="padding:10px 12px 10px 0"><a href="' + esc_(eventGcal_(ev, day, cfg)) +
          '" style="display:inline-block;border:2px solid ' + SS.white + ';color:' + SS.white + ';font-family:' + SS.font +
          ';font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px;text-decoration:none;padding:8px 10px;white-space:nowrap">+ Do kalendáře</a></td>'
        : '') +
      '</tr></table></td></tr>' +
      (details.length ? '<tr><td>' + rowsTable_(details) + '</td></tr>' : '') +
      '<tr><td>' + rowsTable_(staff, { topRule: true }) + '</td></tr></table>';
  });
  return h;
}

// ============================================================================
// POČASÍ
// ============================================================================

/** Předpověď na 14 dní: {byDate:{datum:{code,tmax,tmin,rain,prob,wind}}, warning} nebo null. */
function loadWeather_(cfg) {
  const w = cfg.WEATHER;
  if (!w || !w.enabled || typeof UrlFetchApp === 'undefined') return null;
  const host = w.apiKey ? 'https://customer-api.open-meteo.com' : 'https://api.open-meteo.com';
  const url = host + '/v1/forecast?latitude=' + w.lat + '&longitude=' + w.lon +
    '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum,precipitation_probability_max,wind_speed_10m_max' +
    '&timezone=' + encodeURIComponent(cfg.TZ) + '&forecast_days=14' + (w.apiKey ? '&apikey=' + encodeURIComponent(w.apiKey) : '');
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { byDate: {}, warning: 'Počasí se nepodařilo načíst (HTTP ' + res.getResponseCode() + ').' };
    return { byDate: parseWeather_(JSON.parse(res.getContentText())), warning: null };
  } catch (e) {
    return { byDate: {}, warning: 'Počasí se nepodařilo načíst: ' + e.message };
  }
}

function parseWeather_(j) {
  const d = (j && j.daily) || {};
  const out = {};
  (d.time || []).forEach((k, i) => {
    out[k] = {
      code: d.weather_code[i], tmax: d.temperature_2m_max[i], tmin: d.temperature_2m_min[i],
      rain: d.precipitation_sum[i], prob: d.precipitation_probability_max[i], wind: d.wind_speed_10m_max[i],
    };
  });
  return out;
}

/** Kód počasí (WMO) česky. */
function weatherText_(code) {
  if (code === 0) return 'jasno';
  if (code === 1) return 'skoro jasno';
  if (code === 2) return 'polojasno';
  if (code === 3) return 'zataženo';
  if (code === 45 || code === 48) return 'mlha';
  if (code >= 51 && code <= 57) return 'mrholení';
  if (code >= 61 && code <= 67) return 'déšť';
  if (code >= 71 && code <= 77) return 'sníh';
  if (code >= 80 && code <= 82) return 'přeháňky';
  if (code === 85 || code === 86) return 'sněhové přeháňky';
  if (code >= 95) return 'bouřky';
  return '';
}

/** Ošklivý den = déšť/sníh, vysoká šance srážek nebo zima. Takové dny chodí do galerie víc lidí. */
function isBadWeather_(w, cfg) {
  if (!w) return false;
  const c = cfg.WEATHER || {};
  return (w.prob != null && w.prob >= c.badRainProb) || (w.rain != null && w.rain >= c.badRainMm) ||
    (w.tmax != null && w.tmax <= c.badColdMax) || (w.code >= 51 && w.code !== 0);
}

function weatherFor_(key, cfg) {
  return cfg._weather && cfg._weather.byDate ? cfg._weather.byDate[key] : null;
}

function badTag_() {
  return tag_('ošklivo, víc lidí', SS.black, SS.white);
}

function weatherLine_(w, cfg) {
  return '<b>' + esc_(weatherText_(w.code) || '–') + '</b> ' + Math.round(w.tmax) + ' / ' + Math.round(w.tmin) + ' °C' +
    (w.prob != null ? ', srážky ' + w.prob + ' %' + (w.rain >= 0.1 ? ' (' + (Math.round(w.rain * 10) / 10) + ' mm)' : '') : '') +
    (isBadWeather_(w, cfg) ? ' ' + badTag_() : '');
}

/** Blok „Počasí na týden“ pro osobní report provozních. */
function weatherBlockHtml_(keys, cfg) {
  if (!cfg._weather) return '';
  const rows = keys.map(k => {
    const w = weatherFor_(k, cfg);
    return [longDate_(k), w ? weatherLine_(w, cfg) : 'předpověď zatím není'];
  });
  const bad = keys.filter(k => isBadWeather_(weatherFor_(k, cfg), cfg)).map(longDate_);
  return '<div style="height:24px;line-height:0;font-size:0">&nbsp;</div>' + blockLines_(['Počasí na týden'], 16) +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:2px solid ' + SS.black + '">' +
    '<tr><td>' + rowsTable_(rows) + '</td></tr></table>' +
    '<div style="font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black + ';padding:8px 0 0 0">' +
    (bad.length
      ? '<b>Ošklivé dny: ' + esc_(bad.join(', ').replace(/\.$/, '')) + '.</b> Když je venku ošklivo, chodí do galerie víc lidí. Zkontroluj obsazení směn a případně řeš posílení včas.'
      : 'Podle předpovědi žádný výrazně ošklivý den.') +
    ' Předpověď na konec týdne se ještě může změnit.</div>';
}

// ============================================================================
// FERMANY RECEPCE, SHOPU A KAVÁRNY
// ============================================================================

/** Kopie CONFIG s načtenými fermany (cfg._roster = {byDate:{datum:{recepce:[…], shop:[…]}}, warnings:[]}). */
function withRoster_(cfg) {
  return Object.assign({}, cfg, { _roster: loadRosters_(cfg), _weather: loadWeather_(cfg) });
}

function loadRosters_(cfg) {
  const out = { byDate: {}, warnings: [] };
  const today = dateKey_(new Date());
  (cfg.ROSTERS || []).forEach(src => {
    if (!src.id) return;   // ferman zatím není napojený
    let tmp = null;
    try {
      const opened = openRosterSource_(src);
      tmp = opened.tmp;
      opened.ss.getSheets().forEach(sh => {
        const name = sh.getName();
        if (sh.isSheetHidden && sh.isSheetHidden()) return;
        if (src.sheets && src.sheets.indexOf(name) < 0) return;
        if (src.sheetPattern && !new RegExp(src.sheetPattern).test(name)) return;
        const range = sh.getDataRange();
        mergeRoster_(out.byDate, src.key, parseRoster_(range.getDisplayValues(), range.getValues(), name, today));
      });
    } catch (e) {
      out.warnings.push('Ferman „' + src.label + '“ se nepodařilo načíst: ' + e.message);
    } finally {
      if (tmp) try { DriveApp.getFileById(tmp).setTrashed(true); } catch (e) { /* nevadí */ }
    }
  });
  return out;
}

/** Ferman z Google tabulky otevře rovnou, .xlsx dočasně převede na Google tabulku (potřebuje službu Drive API). */
function openRosterSource_(src) {
  if (!src.xlsx) return { ss: SpreadsheetApp.openById(src.id), tmp: null };
  if (typeof Drive === 'undefined') throw new Error('pro .xlsx zapni v Apps Scriptu službu Drive API (Služby → + → Drive API)');
  let f;
  try { f = Drive.Files.copy({ name: 'tmp ferman ' + src.key, mimeType: MimeType.GOOGLE_SHEETS }, src.id); }      // Drive API v3
  catch (e) { f = Drive.Files.copy({ title: 'tmp ferman ' + src.key, mimeType: MimeType.GOOGLE_SHEETS }, src.id); } // v2
  return { ss: SpreadsheetApp.openById(f.id), tmp: f.id };
}

function mergeRoster_(byDate, key, parsed) {
  Object.keys(parsed).forEach(d => {
    const day = byDate[d] = byDate[d] || {};
    const list = day[key] = day[key] || [];
    parsed[d].forEach(e => { if (!list.some(x => x.role === e.role && x.text === e.text)) list.push(e); });
  });
}

const CZ_MONTHS_ = { leden: 1, unor: 2, brezen: 3, duben: 4, kveten: 5, cerven: 6, cervenec: 7, srpen: 8, zari: 9, rijen: 10, listopad: 11, prosinec: 12 };

function monthFrom_(t) {
  const w = norm_(t).trim().split(' ')[0];
  return CZ_MONTHS_[w] || null;
}

/** Rok k měsíci: ten, se kterým je datum nejblíž dnešku. */
function yearFor_(month, day, todayKey) {
  const ref = keyToDate_(todayKey).getTime();
  let best = null, bestDiff = Infinity;
  [-1, 0, 1].forEach(o => {
    const y = keyToDate_(todayKey).getUTCFullYear() + o;
    const diff = Math.abs(Date.UTC(y, month - 1, day, 12) - ref);
    if (diff < bestDiff) { bestDiff = diff; best = y; }
  });
  return best;
}

function rosterKey_(y, m, d) {
  return y + '-' + pad_(m) + '-' + pad_(d);
}

/**
 * Týdenní mřížka (Po–Ne) → {datum: [{role, text}]}.
 * Řádek s čísly dnů, pod ním 1–2 řádky se jmény (HLAVNÍ RECEPČNÍ / VÝPOMOC nebo bez popisku).
 * Tabulka „DEN | ZMĚNA | KDO“ (shop) se přidá jako změna.
 */
function parseRoster_(D, V, sheetName, todayKey) {
  const out = {};
  const add = (key, role, text) => {
    text = String(text || '').trim();
    if (!text || /^[–\-]+$/.test(text)) return;
    (out[key] = out[key] || []).push({ role: role, text: text });
  };
  const hasLetters = t => /[A-Za-zÀ-ž]/.test(String(t));
  const m0 = /^(\d{1,2})(\d{2})(\s|$)/.exec(sheetName);
  let month = m0 ? Number(m0[1]) : null;
  let off = null, expected = null;

  const dayCells = (row) => {
    if (off === null) return [];
    const res = [];
    for (let k = 0; k < 7; k++) {
      const v = String(row[off + k] || '').trim();
      const m = /^(\d{1,2})(?![.,]\d)(?!\d)(.*)$/.exec(v);
      if (m && Number(m[1]) >= 1 && Number(m[1]) <= 31) res.push({ k: k, n: Number(m[1]), note: m[2].replace(/^[\s\-(]+|[\s)]+$/g, '') });
    }
    for (let i = 1; i < res.length; i++) {
      if (res[i].k !== res[i - 1].k + 1) return [];
      if (!(res[i].n === res[i - 1].n + 1 || (res[i].n === 1 && res[i - 1].n >= 28))) return [];
    }
    if (res.length >= 3) return res;
    if (res.length && expected !== null && res[0].n === expected && (res[0].k === 0 || res[res.length - 1].k === 6)) return res;
    if (res.length && res[0].n === 1 && res[res.length - 1].k === 6) return res;
    return [];
  };

  for (let r = 0; r < D.length; r++) {
    const row = D[r];
    // měsíc
    for (let c = 0; c < Math.min(3, row.length); c++) {
      const mm = monthFrom_(row[c]);
      if (mm) { month = mm; off = null; expected = 1; break; }
    }
    // hlavička Po–Ne
    for (let c = 0; c + 6 < row.length; c++) {
      if (norm_(row[c]).trim() === 'po' && norm_(row[c + 1]).trim() === 'ut' && norm_(row[c + 6]).trim() === 'ne') { off = c; break; }
    }
    if (!month || off === null) continue;

    const cells = dayCells(row);
    if (cells.length) {
      // data dnů (přechod do dalšího měsíce u 28, 29, 30, 31, 1)
      let mon = month;
      const keys = {};
      cells.forEach((c, i) => {
        if (i > 0 && c.n < cells[i - 1].n) mon = mon === 12 ? 1 : mon + 1;
        keys[c.k] = rosterKey_(yearFor_(mon, c.n, todayKey), mon, c.n);
        if (c.note && hasLetters(c.note)) add(keys[c.k], 'note', c.note);
      });
      expected = cells[cells.length - 1].n + 1;

      // řádky se jmény pod řádkem dnů
      let letterRows = 0;
      for (let rr = r + 1; rr <= r + 3 && rr < D.length; rr++) {
        const row2 = D[rr];
        const saved = expected;
        if (dayCells(row2).length) { expected = saved; break; }
        expected = saved;
        const label = norm_(row2[off - 1] || '').trim();
        const vals = Object.keys(keys).map(k => [keys[k], String(row2[off + Number(k)] || '').trim()]);
        if (!vals.some(v => hasLetters(v[1]))) continue;
        const role = label.indexOf('vypomoc') > -1 ? 'helper' : (label.indexOf('hlavni') > -1 ? 'main' : (letterRows ? 'extra' : 'main'));
        if (!/hlavni|vypomoc/.test(label) && letterRows >= 2) break;
        letterRows++;
        vals.forEach(v => { if (hasLetters(v[1])) add(v[0], role, v[1]); });
      }
    }

    // tabulka změn DEN | ZMĚNA | KDO
    for (let c = 0; c + 2 < row.length; c++) {
      if (norm_(row[c]).trim() === 'den' && norm_(row[c + 1]).trim() === 'zmena' && norm_(row[c + 2]).trim() === 'kdo') {
        for (let rr = r + 1; rr < D.length; rr++) {
          const dv = V && V[rr] ? V[rr][c] : null;
          let key = null;
          if (dv instanceof Date && !isNaN(dv)) key = dateKey_(dv);
          else {
            const m = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/.exec(String(D[rr][c] || ''));
            if (m) key = rosterKey_(Number(m[3]), Number(m[2]), Number(m[1]));
          }
          if (!key) { if (!String(D[rr][c] || '').trim()) break; continue; }
          add(key, 'change', [D[rr][c + 1], D[rr][c + 2]].map(x => String(x || '').trim()).filter(Boolean).join(' · '));
        }
      }
    }
  }
  return out;
}

// ---- zobrazení ---------------------------------------------------------------

function staffIndex_(cfg) {
  const list = [];
  (cfg.STAFF || []).forEach(p => [p.code].concat(p.aliases || []).forEach(a => { if (a) list.push({ token: a, p: p }); }));
  return list.sort((a, b) => b.token.length - a.token.length);
}

/** Zkratky z fermanu (AX, MA IB…) nahradí jménem a telefonem. */
function staffify_(text, cfg, hidePhones) {
  const idx = staffIndex_(cfg);
  if (!idx.length) return esc_(text);
  const escRe = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+');
  const re = new RegExp('(^|[^A-Za-zÀ-ž])(' + idx.map(x => escRe(x.token)).join('|') + ')(?![A-Za-zÀ-ž])', 'gi');
  let out = '', last = 0, m;
  while ((m = re.exec(text))) {
    const start = m.index + m[1].length;
    const hit = idx.find(x => new RegExp('^' + escRe(x.token) + '$', 'i').test(m[2]));
    out += esc_(text.slice(last, start));
    out += '<b style="font-family:' + SS.font + ';font-size:15px;color:' + SS.black + '">' + esc_(hit.p.name) + '</b>' +
      (hit.p.phone && !hidePhones ? phoneHtml_(hit.p.phone) : '');
    last = start + m[2].length;
  }
  return out + esc_(text.slice(last));
}

function contactHtml_(c) {
  return '<b>' + esc_(c.name) + '</b>' + (c.role ? ' (' + esc_(c.role) + ')' : '') + (c.phone ? phoneHtml_(c.phone) : '');
}

/** Kdo je v týdnu na recepci / v shopu (jména a telefony na jednom místě). */
function rosterLegend_(keys, cfg) {
  if (!cfg._roster) return '';
  const idx = staffIndex_(cfg);
  let h = '';
  (cfg.ROSTERS || []).forEach(src => {
    const counts = {};
    keys.forEach(k => {
      const list = ((cfg._roster.byDate[k] || {})[src.key] || []).filter(e => e.role !== 'note');
      const seen = {};
      list.forEach(e => idx.forEach(x => {
        const re = new RegExp('(^|[^A-Za-zÀ-ž])' + x.token.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+') + '(?![A-Za-zÀ-ž])', 'i');
        if (re.test(e.text) && !seen[x.p.name]) { seen[x.p.name] = 1; counts[x.p.name] = (counts[x.p.name] || 0) + 1; }
      }));
    });
    const names = Object.keys(counts);
    if (!names.length) {
      if (src.contact) h += '<div style="padding:12px 0 0 0">' + label_(src.label) + '<div style="padding:4px 0 0 0;font-family:' + SS.font +
        ';font-size:15px;line-height:1.6;color:' + SS.black + '">' + contactHtml_(src.contact) + '</div></div>';
      return;
    }
    h += '<div style="padding:12px 0 0 0">' + label_(src.label + ' tento týden') + '<div style="padding:4px 0 0 0;font-family:' + SS.font +
      ';font-size:15px;line-height:1.6;color:' + SS.black + '">' +
      names.map(n => {
        const p = (cfg.STAFF || []).find(x => x.name === n);
        return '<span style="white-space:nowrap;margin:0 14px 0 0"><b>' + esc_(n) + ' ' + counts[n] + '×</b>' +
          (p && p.phone && !src.hidePhones ? phoneHtml_(p.phone) : '') + '</span>';
      }).join(' ') + (src.contact ? '<br>kontakt: ' + contactHtml_(src.contact) : '') + '</div></div>';
  });
  return h;
}

/** Řádky Recepce / Shop / Space Break pro den. */
function rosterRows_(dayKey, cfg) {
  const day = cfg._roster && cfg._roster.byDate[dayKey];
  const rows = [];
  (cfg.ROSTERS || []).forEach(src => {
    const list = (day && day[src.key]) || [];
    if (!list.length) return;
    const closed = list.some(e => /zav[řr]eno/i.test(e.text) && e.role !== 'change' && e.role !== 'note');
    const main = list.filter(e => e.role === 'main' && !/zav[řr]eno/i.test(e.text)).map(e => staffify_(e.text, cfg, src.hidePhones));
    const extra = list.filter(e => e.role === 'extra' && !/zav[řr]eno/i.test(e.text)).map(e => staffify_(e.text, cfg, src.hidePhones));
    const helper = list.filter(e => e.role === 'helper').map(e => staffify_(e.text, cfg, src.hidePhones));
    const notes = list.filter(e => e.role === 'note').map(e => esc_(e.text));
    const changes = list.filter(e => e.role === 'change').map(e => staffify_(e.text, cfg, src.hidePhones));
    let h = main.concat(extra).join('<br>');
    if (helper.length) h += (h ? '<br>' : '') + 'výpomoc: ' + helper.join(', ');
    if (!h && closed) h = '<b>zavřeno</b>';
    if (notes.length) h += (h ? ' ' : '') + '<span style="font-weight:500">(' + notes.join(', ') + ')</span>';
    if (changes.length) h += (h ? '<br>' : '') + '<b>Změna:</b> ' + changes.join('<br>');
    if (h && src.contact) h += '<br>kontakt: ' + contactHtml_(src.contact);
    if (h) rows.push([src.label, dedupePhones_(h)]);
  });
  return rows;
}

// ============================================================================
// SMĚNY DO KALENDÁŘE
// ============================================================================

/** Směny člověka v daný den: [{role, start:'HH:MM', end:'HH:MM', nextDay, guessed}] */
function shiftsFor_(day, cfg, contact) {
  const pats = patternsFor_(contact, cfg.AUTO_FIRST_NAME);
  const has = t => { const n = norm_(t); return pats.some(p => n.indexOf(' ' + p + ' ') > -1); };
  const weekend = /^(SO|NE)/.test(longDate_(day.key));
  const out = [];
  [[cfg.PROVOZ_COL, 'provoz', 'Provoz'], [cfg.TECHNIK_COL, 'technik', 'Technik dne']].forEach(([col, kind, role]) => {
    const texts = cellsOf_(day, col).filter(x => !x.struck).map(x => x.text);
    if (!texts.some(has)) return;
    const def = String(((cfg.DEFAULT_SHIFTS || {})[kind] || {})[weekend ? 'weekend' : 'weekday'] || '09:00-20:30').split('-');
    let times = null;
    texts.forEach(t => t.split(/\s+a\s+|[,;\n]/).forEach(seg => {
      if (times || !has(seg)) return;
      const found = timesIn_(seg);
      if (found.length) times = found;
    }));
    const start = times ? times[0] : def[0];
    const end = times && times.length > 1 ? times[1] : def[1];
    out.push({ role: role, start: start, end: end, nextDay: end <= start, guessed: !times });
  });
  return out;
}

/** Časy v textu: „9:00“, „16.30“, „14h“ → ['09:00', '16:30', '14:00'] */
function timesIn_(t) {
  const re = /(\d{1,2})(?:[:.](\d{2})|\s*h\b)/gi;
  const out = [];
  let m;
  while ((m = re.exec(t))) {
    const hh = Number(m[1]), mm = Number(m[2] || 0);
    if (hh <= 24 && mm < 60) out.push(pad_(hh % 24) + ':' + pad_(mm));
  }
  return out;
}

function stamp_(key, hhmm, plusDay) {
  const k = plusDay ? addDays_(key, 1) : key;
  return k.replace(/-/g, '') + 'T' + hhmm.replace(':', '') + '00';
}

function shiftTitle_(sh, day, headers, cfg) {
  const ev = dayEvents_(day, headers, cfg).map(e => plain_(e.title.join(' · '))).filter(Boolean);
  return 'Signal Space: ' + sh.role + (ev.length ? ' (' + ev.join(', ') + ')' : '');
}

function shiftDetails_(sh, day, headers, cfg) {
  const lines = [sh.role + ' ' + sh.start + '–' + sh.end + (sh.guessed ? ' (výchozí čas, v kalendáři není uvedený)' : '')];
  dayEvents_(day, headers, cfg).forEach(e => {
    lines.push(plain_(e.title.join(' · ')) + (e.time.length ? ': ' + plain_(e.time.join(' · ')) : '') +
      ' [' + e.spaces.join(' / ') + ']');
  });
  return lines.join('\n');
}

function plain_(html) {
  return String(html).replace(/<br\s*\/?>/g, '; ').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').trim();
}

/** Odkaz „přidat do Google Kalendáře“ pro jednu směnu. */
function gcalLink_(sh, day, headers, cfg) {
  return gcalUrl_(shiftTitle_(sh, day, headers, cfg), day.key, { start: sh.start, end: sh.end, nextDay: sh.nextDay },
    shiftDetails_(sh, day, headers, cfg), cfg.LOCATION || '');
}

/** Pruh „Tvoje směna“ s tlačítkem do kalendáře (jen osobní report). */
function shiftBarHtml_(day, headers, cfg, me) {
  return shiftsFor_(day, cfg, me).map(sh =>
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:2px solid ' + SS.black + ';margin:0 0 6px 0"><tr>' +
    '<td valign="middle" style="padding:10px 12px;font-family:' + SS.font + ';color:' + SS.black + '">' +
    '<div style="font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px">Tvoje směna</div>' +
    '<div style="font-size:18px;font-weight:700;padding:2px 0 0 0">' + esc_(sh.role) + ' ' + esc_(sh.start) + '–' + esc_(sh.end) + '</div>' +
    (sh.guessed ? '<div style="font-size:13px;padding:2px 0 0 0">Výchozí čas, v kalendáři u tebe čas není.</div>' : '') +
    '</td><td valign="middle" align="right" style="padding:10px 12px">' +
    '<a href="' + esc_(gcalLink_(sh, day, headers, cfg)) + '" style="display:inline-block;background:' + SS.black + ';color:' + SS.white +
    ';font-family:' + SS.font + ';font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:0.8px;text-decoration:none;padding:10px 12px;white-space:nowrap">+ Do kalendáře</a>' +
    '</td></tr></table>'
  ).join('');
}

function calendarHintHtml_(icsName, count) {
  if (!count) return '';
  return '<div style="font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;color:' + SS.black + ';padding:10px 0 0 0">' +
    '<b>Do kalendáře:</b> všechny směny najednou přidáš z přílohy <b>' + esc_(icsName) + '</b> (stačí ji otevřít v telefonu nebo Outlooku). ' +
    'Jednotlivé směny přidáš tlačítkem <b>+ Do kalendáře</b> u každého dne.</div>';
}

/** iCalendar se všemi směnami (stálé UID, takže opakovaný import směny nezdvojí). */
function buildIcs_(shifts, contact, headers, cfg, sum) {
  const who = norm_(contact.name).trim().replace(/\s+/g, '-');
  return icsCalendar_('Signal Space ' + sum, shifts.map(sh => ({
    uid: sh.day.key + '-' + norm_(sh.role).trim().replace(/\s+/g, '-') + '-' + who,
    key: sh.day.key,
    slot: { start: sh.start, end: sh.end, nextDay: sh.nextDay },
    summary: shiftTitle_(sh, sh.day, headers, cfg),
    location: cfg.LOCATION || '',
    description: shiftDetails_(sh, sh.day, headers, cfg),
  })));
}

/** Obecný iCalendar. items: [{uid, key, slot:{allDay}|{start,end,nextDay}, summary, location, description}] */
function icsCalendar_(name, items) {
  const esc = t => String(t).split('\\').join('\\\\').split(';').join('\;').split(',').join('\\,').split('\n').join('\\n');
  const now = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Signal Space//Kalendar//CS', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
    'X-WR-CALNAME:' + esc(name),
    'BEGIN:VTIMEZONE', 'TZID:Europe/Prague',
    'BEGIN:DAYLIGHT', 'TZOFFSETFROM:+0100', 'TZOFFSETTO:+0200', 'TZNAME:CEST', 'DTSTART:19700329T020000', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU', 'END:DAYLIGHT',
    'BEGIN:STANDARD', 'TZOFFSETFROM:+0200', 'TZOFFSETTO:+0100', 'TZNAME:CET', 'DTSTART:19701025T030000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU', 'END:STANDARD',
    'END:VTIMEZONE'];
  items.forEach(it => {
    L.push('BEGIN:VEVENT', 'UID:' + it.uid + '@signalspace.com', 'DTSTAMP:' + now);
    if (it.slot.allDay) {
      L.push('DTSTART;VALUE=DATE:' + it.key.replace(/-/g, ''), 'DTEND;VALUE=DATE:' + addDays_(it.key, 1).replace(/-/g, ''));
    } else {
      L.push('DTSTART;TZID=Europe/Prague:' + stamp_(it.key, it.slot.start),
        'DTEND;TZID=Europe/Prague:' + stamp_(it.key, it.slot.end, it.slot.nextDay));
    }
    L.push('SUMMARY:' + esc(it.summary), 'LOCATION:' + esc(it.location), 'DESCRIPTION:' + esc(it.description), 'END:VEVENT');
  });
  L.push('END:VCALENDAR');
  return L.map(foldIcs_).join('\r\n') + '\r\n';
}

/** Odkaz do Google Kalendáře pro jednu událost. */
function gcalUrl_(summary, key, slot, details, location) {
  const dates = slot.allDay
    ? key.replace(/-/g, '') + '/' + addDays_(key, 1).replace(/-/g, '')
    : stamp_(key, slot.start) + '/' + stamp_(key, slot.end, slot.nextDay);
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE' +
    '&text=' + encodeURIComponent(summary) + '&dates=' + dates + '&ctz=' + encodeURIComponent(CONFIG.TZ) +
    '&details=' + encodeURIComponent(details) + '&location=' + encodeURIComponent(location || '');
}

// ---- Akce do kalendáře (office report) --------------------------------------

/** Čas akce z políčka Čas: nejdřívější začátek a nejpozdější konec; bez času = celodenní. */
function eventSlot_(ev, cfg) {
  const lines = plain_(ev.time.join('; ')).split(/;\s*/);
  const toMin = t => Number(t.slice(0, 2)) * 60 + Number(t.slice(3));
  const starts = [], ends = [];
  lines.forEach(l => {
    const ts = timesIn_(l);
    if (ts.length >= 2) {
      for (let i = 0; i + 1 < ts.length; i += 2) {
        const a = toMin(ts[i]); let b = toMin(ts[i + 1]); if (b <= a) b += 1440;
        starts.push(a); ends.push(b);
      }
    } else if (ts.length === 1) {
      if (/\bdo\s*\d/i.test(l)) ends.push(toMin(ts[0])); else starts.push(toMin(ts[0]));
    }
  });
  if (!starts.length) return { allDay: true };
  const start = Math.min.apply(null, starts);
  let end = ends.length ? Math.max.apply(null, ends.map(e => (e <= start ? e + 1440 : e))) : start + (cfg.DEFAULT_EVENT_HOURS || 2) * 60;
  const fmt = m => pad_(Math.floor((m % 1440) / 60)) + ':' + pad_(m % 60);
  return { start: fmt(start), end: fmt(end), nextDay: end >= 1440 };
}

function eventSummary_(ev) {
  return plain_(ev.title.join(' · ') || 'Akce') + ' (Signal Space: ' + ev.spaces.join(' / ') + ')';
}

function eventDetails_(ev, day, cfg) {
  const L = [];
  if (ev.time.length) L.push('Čas: ' + plain_(ev.time.join(' · ')));
  if (ev.people.length) L.push('Počet osob: ' + plain_(ev.people.join(' · ')));
  if (ev.contact.length) L.push('Kontakt: ' + plain_(ev.contact.join(' · ')));
  if (ev.note.length) L.push('Poznámka: ' + plain_(ev.note.join(' · ')));
  const provoz = cellsOf_(day, cfg.PROVOZ_COL).map(x => x.text).join(', ');
  const technik = cellsOf_(day, cfg.TECHNIK_COL).map(x => x.text).join(', ');
  L.push('Provoz: ' + (provoz || 'nezapsáno'), 'Technik dne: ' + (technik || 'nezapsáno'));
  return L.join('\n');
}

function eventGcal_(ev, day, cfg) {
  return gcalUrl_(eventSummary_(ev), day.key, eventSlot_(ev, cfg), eventDetails_(ev, day, cfg),
    (cfg.LOCATION || '') + ' (' + ev.spaces.join(' / ') + ')');
}

/** Všechny nezrušené akce v týdnu jako iCalendar. */
function buildEventsIcs_(days, headers, cfg, sum) {
  const items = [];
  days.forEach(day => dayEvents_(day, headers, cfg).forEach(ev => {
    if (ev.allStruck) return;
    items.push({
      uid: day.key + '-' + norm_(plain_(ev.title.join(' ')) + ' ' + ev.spaces.join(' ')).trim().replace(/\s+/g, '-').slice(0, 60),
      key: day.key,
      slot: eventSlot_(ev, cfg),
      summary: eventSummary_(ev),
      location: (cfg.LOCATION || '') + ' (' + ev.spaces.join(' / ') + ')',
      description: eventDetails_(ev, day, cfg),
    });
  }));
  return { count: items.length, content: icsCalendar_('Signal Space ' + sum + ' akce', items) };
}

/** Řádky iCalendar max. 75 bajtů (UTF-8), pokračování začíná mezerou. */
function foldIcs_(line) {
  const out = [];
  let cur = '', bytes = 0;
  for (const ch of line) {
    const b = unescape(encodeURIComponent(ch)).length;
    if (bytes + b > (out.length ? 74 : 75)) { out.push(cur); cur = ''; bytes = 0; }
    cur += ch; bytes += b;
  }
  out.push(cur);
  return out.join('\r\n ');
}

// ============================================================================
// ZMĚNY: SNÍMEK DNE A MAILY
// ============================================================================

function windowKeys_(todayKey, n) {
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(addDays_(todayKey, i));
  return keys;
}

/** Textový snímek dne pro porovnání: {staff: text M+N, lines: ['Provoz: …', 'Events: …', …]} */
function daySnapshot_(day, headers, cfg) {
  const lines = [];
  [cfg.PROVOZ_COL, cfg.TECHNIK_COL].forEach(c => {
    const cells = cellsOf_(day, c);
    if (cells.length) lines.push(cap_(headers[c] || c) + ': ' + cells.map(x => plainCell_(x.text, x)).join(' · '));
  });
  cfg.PROGRAM_COLS.forEach(c => {
    if ((cfg.CHANGE_IGNORE || cfg.CHANGE_IGNORE_COLS).indexOf(c) > -1) return;
    const parts = [];
    day.rows.forEach(r => {
      const cell = r.cells[c];
      if (cell) parts.push(plainProgramCell_(cell, r.label));
    });
    if (parts.length) lines.push(cap_(headers[c] || c) + ': ' + parts.join(' · '));
  });
  return { staff: staffTexts_(day, cfg).join(' '), lines: lines };
}

function plainProgramCell_(cell, label) {
  let t = cell.text;
  const l = norm_(label).trim();
  const num = /^\d+([.,]0+)?$/.test(t);
  if (l === 'pocet osob' && num) t = String(parseInt(t, 10)) + ' osob';
  else if (l === 'kontaktni osoba' && !/\d{1,2}[:.]\d{2}/.test(t)) t = 'kontakt: ' + t;
  return plainCell_(t, cell);
}

function plainCell_(t, cell) {
  if (cell.struck) t += ' (zrušeno)';
  if (cell.red) t += ' (nepotvrzeno)';
  return t;
}

/** changed: [{day, oldSnap, snap}] → {office, personal[], warnings[]} */
function buildChangeMails_(changed, cfg, testMode, url) {
  const warnings = [];
  const contacts = cfg.CONTACTS.map(c => ({
    name: c.name,
    hello: c.hello || String(c.name).split(/\s+/)[0],
    email: String(c.email || '').trim(),
    patterns: patternsFor_(c, cfg.AUTO_FIRST_NAME),
    items: [],
  }));

  changed.forEach(ch => {
    const staff = norm_(ch.oldSnap.staff + ' ' + ch.snap.staff);
    contacts.forEach(c => {
      if (c.patterns.some(p => staff.indexOf(' ' + p + ' ') > -1)) c.items.push(ch);
    });
  });

  const note = 'Automatické upozornění z kalendáře Signal Space. Odchází, až když se kalendář ' +
    cfg.CHANGE_QUIET_MINUTES + ' minut nezměnil, takže víc úprav najednou přijde v jednom mailu.';
  const cta = url ? { text: 'Otevřít kalendář', url: url } : null;

  const personal = [];
  contacts.forEach(c => {
    if (!c.items.length) return;
    if (!c.email) {
      warnings.push(c.name + ' má službu ve změněném dni, ale ve skriptu nemá e-mail.');
      if (!testMode) return;
    }
    const daysTxt = c.items.map(ch => longDate_(ch.day.key));
    personal.push({
      name: c.name, email: c.email,
      subject: 'Signal Space: změna v kalendáři (' + daysTxt.join(', ') + ')',
      html: mailHtml_({
        eyebrow: 'Změna v kalendáři',
        title: ['Pozor, změna', daysTxt.length === 1 ? daysTxt[0] : daysTxt.length + ' ' + plural_(daysTxt.length, 'den', 'dny', 'dní')],
        face: 'faceChange',
        intro: 'Ahoj ' + c.hello + ', v kalendáři se změnilo něco ve dnech, kdy máš službu (nebo jsi ji měl/a).',
        body: c.items.map(changeDayHtml_).join(''),
        outro: cfg.CONTACT_NOTE,
        cta: cta,
        note: note,
      }),
    });
  });

  const office = {
    subject: 'Signal Space: změny v kalendáři (' + changed.map(ch => longDate_(ch.day.key)).join(', ') + ')',
    html: mailHtml_({
      eyebrow: 'Změna v kalendáři',
      title: ['Změny v kalendáři', changed.length + ' ' + plural_(changed.length, 'den', 'dny', 'dní')],
      face: 'faceChange',
      intro: 'Ahoj, v kalendáři na nejbližší dva týdny se změnilo tohle:',
      body: changed.map(changeDayHtml_).join(''),
      cta: cta,
      note: note,
    }),
  };
  return { office: office, personal: personal, warnings: warnings };
}

/** Jeden den: co bylo a co je teď, spárované podle sloupce. */
function changeDayHtml_(ch) {
  const split = l => { const i = l.indexOf(': '); return i < 0 ? ['', l] : [l.slice(0, i), l.slice(i + 2)]; };
  const order = [];
  const map = {};
  const add = (l, side) => {
    const parts = split(l);
    if (!map[parts[0]]) { map[parts[0]] = { old: null, now: null }; order.push(parts[0]); }
    map[parts[0]][side] = parts[1];
  };
  ch.oldSnap.lines.filter(l => ch.snap.lines.indexOf(l) < 0).forEach(l => add(l, 'old'));
  ch.snap.lines.filter(l => ch.oldSnap.lines.indexOf(l) < 0).forEach(l => add(l, 'now'));

  const txt = 'font-family:' + SS.font + ';font-size:15px;line-height:1.5;font-weight:500;';
  return dayLabelHtml_(ch.day.key) +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse">' +
    order.map(k => {
      const m = map[k];
      const was = m.old !== null
        ? '<s>' + fmtChangeVal_(k, m.old, true) + '</s>'
        : 'nic';
      const now = m.now !== null
        ? '<b>' + fmtChangeVal_(k, m.now) + '</b>'
        : '<b style="color:' + SS.red + '">odstraněno</b>';
      return '<tr><td width="118" valign="top" style="padding:10px 0 10px 12px;border-bottom:1px solid ' + SS.line + '">' + label_(k) + '</td>' +
        '<td valign="top" style="' + txt + 'color:' + SS.black + ';padding:9px 12px 9px 6px;border-bottom:1px solid ' + SS.line + '">' +
        '<div style="padding:0 0 5px 0">' + tag_('bylo', SS.white, SS.black, true) + ' ' + was + '</div>' +
        '<div>' + tag_('nově', SS.black, SS.white) + ' ' + now + '</div></td></tr>';
    }).join('') + '</table>';
}

/** Ve změnách u Provozu a Technika obarví jména. */
function fmtChangeVal_(label, val, struck) {
  const l = norm_(label).trim();
  if (l !== 'provoz' && l !== 'technik dne') return esc_(val);
  const h = highlightStaff_(val, CONFIG, null);
  return struck ? strikeChips_(h) : h;
}

/** Přeškrtnutí i uvnitř barevných štítků (inline-block přeškrtnutí z okolí nedědí). */
function strikeChips_(html) {
  return html.split('<b style="').join('<b style="text-decoration:line-through;');
}

function plural_(n, one, few, many) {
  return n === 1 ? one : (n >= 2 && n <= 4 ? few : many);
}

// ============================================================================
// POMOCNÉ
// ============================================================================

function patternsFor_(c, autoFirst) {
  const list = [c.name].concat(c.aliases || []);
  if (autoFirst) list.push(String(c.name).trim().split(/\s+/)[0]);
  return Array.from(new Set(list.map(x => norm_(x).trim()).filter(x => x.length >= 3)));
}

/** malá písmena, bez diakritiky, vše kromě písmen a čísel → mezera, obalené mezerami */
function norm_(s) {
  return ' ' + String(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim() + ' ';
}

function isRed_(hex) {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(hex || ''));
  if (!m) return false;
  const r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
  return r >= 150 && g <= 90 && b <= 90;
}

function col_(letter) {
  return String(letter).toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
}

function dateKey_(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd');
}

function keyToDate_(key) {
  const p = key.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2], 12));
}

function addDays_(key, n) {
  const d = keyToDate_(key);
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

function shortDate_(key) {
  const d = keyToDate_(key);
  return d.getUTCDate() + '. ' + (d.getUTCMonth() + 1) + '.';
}

function longDate_(key) {
  const names = ['NE', 'PO', 'ÚT', 'ST', 'ČT', 'PÁ', 'SO'];
  return names[keyToDate_(key).getUTCDay()] + ' ' + shortDate_(key);
}

function pad_(n) {
  return ('0' + n).slice(-2);
}

function cap_(s) {
  s = String(s).trim().toLowerCase();
  return s.charAt(0).toUpperCase() + s.slice(1);
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// ============================================================================
// GRAFIKA (z podkladů Signal Space: logo a postavičky, PNG v base64)
// ============================================================================

const ASSETS = {
  ssLogo: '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',
  faceWeek: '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',
  faceMe: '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',
  faceChange: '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',
};