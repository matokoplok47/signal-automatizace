/**
 * ODZNAKY KUSTODŮ – Signal Space (verze 2: vše podle Sinch ID)
 *
 * Co dělá:
 *  - sbírá body do listu Log ze čtyř zdrojů:
 *      Aktivita  … docházka ze Sinch (list Docházka, plní se z API nebo ze vloženého exportu),
 *      Recenze   … report recenzí za směnu; body dostanou VŠICHNI, kdo na té směně podle Sinch opravdu byli,
 *      Znalosti  … měsíční test (Google Form) a reporty prohlídek,
 *      Speciální … formulář pro zástupce provozu (pochvala, pasivita…),
 *  - spočítá přehled (body a level v každé kategorii) a seznam „Změnit v Sinchu“.
 *
 * Osobní údaje: v tabulce je jen Sinch ID, jméno a e-mail (kvůli testu). Telefony ani nic dalšího.
 * Docházka i log jsou jen podle ID.
 *
 * Spuštění: menu Odznaky v tabulce. Návod je v README.md v repozitáři.
 * API klíč Sinch se NIKDY nepíše do kódu ani do tabulky: Nastavení projektu → Vlastnosti skriptu → SINCH_API_KEY.
 */

var SH = {
  PRAVIDLA: 'Pravidla', LIDE: 'Lidé', DOCHAZKA: 'Docházka', LOG: 'Log', PREHLED: 'Přehled',
  ZMENY: 'Změnit v Sinchu', NEZNAMI: 'Neznámí', BODY: 'IN_BODY', TESTY: 'IN_TESTY',
  RECENZE: 'IN_RECENZE', PROHLIDKY: 'IN_PROHLIDKY', EXPORT: 'IN_EXPORT'
};

var KATEGORIE = ['Znalosti', 'Aktivita', 'Recenze'];
var STAV = { 0: 'čeká', 1: 'přítomen', 2: 'pozdě', 3: 'nepřišel', 4: 'omluven' };

// ---------------------------------------------------------------- MENU

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Odznaky')
    .addItem('1. Stáhnout docházku ze Sinch (minulý měsíc)', 'stahnoutDochazkuMinulyMesic')
    .addItem('   Stáhnout docházku za vybraný měsíc…', 'stahnoutDochazkuDotaz')
    .addItem('   Převést vložený export do Docházky', 'prevestExport')
    .addItem('2. Přepočítat body', 'prepocitat')
    .addItem('   Upravit vzhled tabulky', 'upravitVzhled')
    .addSeparator()
    .addItem('Vytvořit formuláře (jen jednou)', 'vytvoritFormulare')
    .addItem('Aktualizovat seznamy ve formulářích', 'aktualizovatSeznamy')
    .addItem('Zapnout automatiku', 'zapnoutAutomat')
    .addToUi();
}

/** Každý den: seznamy ve formulářích + přepočet. 1. v měsíci navíc docházka za minulý měsíc. */
function denniBeh() {
  var tz = tz_(SpreadsheetApp.getActive());
  if (Utilities.formatDate(new Date(), tz, 'd') === '2' && klic_()) stahnoutDochazkuMinulyMesic();
  aktualizovatSeznamy();
  prepocitat();
}

// ---------------------------------------------------------------- DOCHÁZKA ZE SINCH (API)

function klic_() {
  return PropertiesService.getScriptProperties().getProperty('SINCH_API_KEY') || '';
}

function stahnoutDochazkuMinulyMesic() {
  var d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  stahnoutDochazku(Number(Utilities.formatDate(d, tz_(SpreadsheetApp.getActive()), 'yyyyMM')));
}

function stahnoutDochazkuDotaz() {
  var ui = SpreadsheetApp.getUi();
  var odp = ui.prompt('Za jaký měsíc?', 'Formát RRRR-MM, například 2026-11', ui.ButtonSet.OK_CANCEL);
  if (odp.getSelectedButton() !== ui.Button.OK) return;
  var m = odp.getResponseText().trim().match(/^(\d{4})-(\d{1,2})$/);
  if (!m) return ui.alert('Neplatný měsíc.');
  stahnoutDochazku(Number(m[1]) * 100 + Number(m[2]));
}

/**
 * Stáhne docházku za měsíc m (RRRRMM) a přepíše tím jeho řádky v listu Docházka.
 * Bere jen pozice, jejichž název nebo profese odpovídá „Kustod: pozice (regex)“ v Pravidlech.
 */
function stahnoutDochazku(m) {
  var ss = SpreadsheetApp.getActive();
  var cfg = nactiNastaveni_(ss).hodnoty;
  var key = klic_();
  if (!key) throw new Error('Chybí API klíč: Nastavení projektu → Vlastnosti skriptu → SINCH_API_KEY.');
  var base = String(cfg['Sinch: adresa'] || '').replace(/\/+$/, '');
  if (!base) throw new Error('V Pravidlech chybí „Sinch: adresa“ (např. https://signalspace1.demo.onsinch.com).');
  var tz = tz_(ss);
  var od = prvniDen_(m), doo = prvniDen_(m % 100 === 12 ? (Math.floor(m / 100) + 1) * 100 + 1 : m + 1);
  od.setHours(0); doo.setHours(0);

  var raw = [], page = 1, limit = 100, starsi = 0;
  while (page <= 200) {
    var url = base + '/api/v2/attendance?with=Position,Position__Shift&sort=id&direction=desc&limit=' + limit + '&page=' + page;
    var res = UrlFetchApp.fetch(url, { headers: { Authorization: 'apikey ' + key }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('Sinch API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
    var j = JSON.parse(res.getContentText());
    var list = Array.isArray(j) ? j : (j.data || j.items || []);
    if (!list.length) break;
    var vsechnyStarsi = true;
    list.forEach(function (a) {
      var p = a.Position || a.position || {};
      var zac = p.beginning ? new Date(p.beginning) : null;
      if (!zac || zac >= od) vsechnyStarsi = false;
      raw.push(a);
    });
    // seřazeno od nejnovějších; 3 stránky po sobě jen se staršími směnami = konec
    starsi = vsechnyStarsi ? starsi + 1 : 0;
    if (starsi >= 3 || list.length < limit) break;
    page++;
  }
  var rows = prevedAttendance(raw, m, cfg, tz);
  ulozDochazku_(ss, m, rows);
  oznam_('Docházka ' + m + ': ' + rows.length + ' záznamů kustodů. Teď spusť „Přepočítat body“.');
}

/** Čistá funkce (testovatelná): záznamy z API → řádky listu Docházka. */
function prevedAttendance(raw, m, cfg, tz) {
  var re = new RegExp(String(cfg['Kustod: pozice (regex)'] || 'kustod'), 'i');
  var poledne = Number(cfg['Odpolední směna začíná od (hodina)']) || 12;
  var out = [];
  raw.forEach(function (a) {
    var p = a.Position || a.position || {};
    if (!p.beginning) return;
    var zac = new Date(p.beginning);
    if (Number(Utilities.formatDate(zac, tz, 'yyyyMM')) !== m) return;
    var nazev = String(p.name || '') + ' ' + String((p.Shift && p.Shift.name) || '') + ' ' + String((p.Profession && p.Profession.name) || '');
    if (!re.test(nazev)) return;
    var hod = Number(Utilities.formatDate(zac, tz, 'H'));
    out.push([
      Utilities.formatDate(zac, tz, 'yyyy-MM-dd'),
      hod < poledne ? 'ranní' : 'odpolední',
      String(a.user_id || a.worker_id || ''),
      STAV[a.presence] || String(a.presence),
      Number(a.hours) || 0,
      String(p.name || ''),
      String(a.id || '')
    ]);
  });
  return out;
}

function ulozDochazku_(ss, m, rows) {
  var sh = ss.getSheetByName(SH.DOCHAZKA);
  // Řádky z jiných měsíců zůstanou. Simulovaná demo data (ID účasti „SIM-…“) se nikdy nepřepisují.
  var stare = hodnoty_(sh).slice(1).filter(function (r) {
    return r[0] !== '' && (mesicZRetezce_(r[0]) !== m || String(r[6]).indexOf('SIM-') === 0);
  });
  stare = stare.map(function (r) { return r.slice(0, 7); }); // sloupec H (Jméno) je vzorec
  var vse = stare.concat(rows).sort(function (a, b) { return String(a[0]).localeCompare(String(b[0])); });
  zapis_(sh, vse, 7);
}

/**
 * Záloha bez API: do listu IN_EXPORT vlož export účastí ze Sinch (šablona jen se sloupci
 * ID uživatele, Začátek, Pozice, Stav, Hodiny) a spusť tuto funkci.
 */
function prevestExport() {
  var ss = SpreadsheetApp.getActive();
  var tz = tz_(ss);
  var cfg = nactiNastaveni_(ss).hodnoty;
  var E = radky_(hodnoty_(ss.getSheetByName(SH.EXPORT)));
  if (!E.rows.length) return oznam_('List IN_EXPORT je prázdný.');
  var c = { id: sloupec_(E.head, ['id uzivatele', 'id']), zac: sloupec_(E.head, ['zacatek', 'datum']),
    poz: sloupec_(E.head, ['pozice']), st: sloupec_(E.head, ['stav', 'pritomnost']), ho: sloupec_(E.head, ['hodin']) };
  if (c.id < 0 || c.zac < 0) return oznam_('V exportu chybí sloupec „ID uživatele“ nebo „Začátek“.');
  var poledne = Number(cfg['Odpolední směna začíná od (hodina)']) || 12;
  var re = new RegExp(String(cfg['Kustod: pozice (regex)'] || 'kustod'), 'i');
  var poMesicich = {};
  E.rows.forEach(function (r) {
    var d = datum_(r[c.zac]); if (!d) return;
    if (c.poz >= 0 && !re.test(String(r[c.poz]))) return;
    var m = Number(Utilities.formatDate(d, tz, 'yyyyMM'));
    var st = normJmeno_(c.st >= 0 ? r[c.st] : 'pritomen');
    var stav = /pozd/.test(st) ? 'pozdě' : /neprisel|neprichod/.test(st) ? 'nepřišel' : /omluv/.test(st) ? 'omluven' : 'přítomen';
    (poMesicich[m] = poMesicich[m] || []).push([Utilities.formatDate(d, tz, 'yyyy-MM-dd'),
      Number(Utilities.formatDate(d, tz, 'H')) < poledne ? 'ranní' : 'odpolední',
      String(r[c.id]).trim(), stav, c.ho >= 0 ? Number(String(r[c.ho]).replace(',', '.')) || 0 : 0,
      c.poz >= 0 ? String(r[c.poz]) : '', '']);
  });
  Object.keys(poMesicich).forEach(function (m) { ulozDochazku_(ss, Number(m), poMesicich[m]); });
  oznam_('Převedeno: ' + Object.keys(poMesicich).join(', ') + '. Teď spusť „Přepočítat body“.');
}

// ---------------------------------------------------------------- PŘEPOČET

function prepocitat() {
  var ss = SpreadsheetApp.getActive();
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return;
  try {
    var tz = tz_(ss);
    var cfg = nactiNastaveni_(ss);
    var vstup = {
      cfg: cfg.hodnoty,
      pasmaTest: cfg.tabulka('Test: úspěšnost od'),
      pasmaSmeny: cfg.tabulka('Směny: počet od'),
      pasmaRecenze: cfg.tabulka('Recenze: osloveno od'),
      levely: cfg.tabulka('Level: body od'),
      akce: cfg.tabulka('Typ akce'),
      lide: hodnoty_(ss.getSheetByName(SH.LIDE)),
      dochazka: hodnoty_(ss.getSheetByName(SH.DOCHAZKA)),
      body: hodnoty_(ss.getSheetByName(SH.BODY)),
      testy: ss.getSheets().filter(function (sh) { return sh.getName().indexOf(SH.TESTY) === 0; }).map(hodnoty_),
      recenze: hodnoty_(ss.getSheetByName(SH.RECENZE)),
      prohlidky: hodnoty_(ss.getSheetByName(SH.PROHLIDKY)),
      sinchLevely: hodnoty_(ss.getSheetByName(SH.PREHLED)),
      dnes: new Date(),
      mesic: function (d) { return Number(Utilities.formatDate(d, tz, 'yyyyMM')); }
    };
    var v = spocitej(vstup);
    var jmena = {};
    radky_(vstup.lide).rows.forEach(function (r) { jmena[String(r[0])] = r[1]; });
    zapis_(ss.getSheetByName(SH.LOG), v.log.map(function (r) {
      return [jmena[String(r[0])] || '?', r[1], r[2], r[3], r[4], r[5], r[6], r[0]];
    }), 8);
    zapis_(ss.getSheetByName(SH.NEZNAMI), v.neznami, 4);
    zapis_(ss.getSheetByName(SH.PREHLED), v.prehled, v.prehled.length ? v.prehled[0].length : 1);
    zapis_(ss.getSheetByName(SH.ZMENY), v.zmeny, 4);
    cfg.nastav('Naposledy přepočteno', new Date());
    try { upravitVzhled(true); } catch (e) { Logger.log('Vzhled: ' + e); }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Jádro výpočtu bez přístupu k tabulkám (testuje se v Node).
 * Vrací {log, neznami, prehled, zmeny}. Všechno je podle Sinch ID.
 */
function spocitej(v) {
  var cfg = v.cfg, mesic = v.mesic;
  var log = [], neznami = [];
  var dnesMesic = mesic(v.dnes);

  // --- lidé: ID → {jmeno, email, nastup, odchod}
  var lide = {}, poEmailu = {}, poJmenu = {};
  radky_(v.lide).rows.forEach(function (r) {
    var id = String(r[0] === undefined ? '' : r[0]).trim();
    if (!id) return;
    lide[id] = { id: id, jmeno: String(r[1] || ''), nastup: datum_(r[3]), odchod: datum_(r[4]) };
    var e = normEmail_(r[2]); if (e) poEmailu[e] = id;
    poJmenu[normJmeno_(r[1])] = id;
  });
  /** Hodnota z formuláře → ID: „Jméno (ID 123)“, e-mail, nebo přesné jméno. */
  function najdi(x) {
    var s = String(x || '');
    var m = s.match(/\(ID\s*(\d+)\)\s*$/i); if (m && lide[m[1]]) return m[1];
    var e = normEmail_(s); if (e && poEmailu[e]) return poEmailu[e];
    var j = normJmeno_(s.replace(/\(.*\)\s*$/, '')); if (j && poJmenu[j]) return poJmenu[j];
    return null;
  }
  function pridej(id, d, kat, body, zdroj, detail) {
    if (!body) return;
    log.push([id, mesic(d), kat, body, zdroj, detail, d]);
  }
  function neznam(zdroj, hodnota, d, pozn) { neznami.push([zdroj, String(hodnota), d || '', pozn || '']); }
  function pasmo(pasma, hodnota) {
    var p = pasma.map(function (r) { return [Number(r[0]), Number(r[1])]; })
      .filter(function (r) { return !isNaN(r[0]); }).sort(function (a, b) { return b[0] - a[0]; });
    for (var i = 0; i < p.length; i++) if (hodnota >= p[i][0]) return p[i][1];
    return 0;
  }

  // --- docházka: řádky [datum, část, ID, stav, hodiny, pozice, id účasti]
  var naSmene = {};      // 'yyyy-MM-dd|část' → [ID, …] jen přítomní a pozdě
  var ucasti = {}, nepr = {}, pozdni = {}, mamSmenu = {};
  radky_(v.dochazka).rows.forEach(function (r) {
    var den = klicDne_(r[0]); if (!den) return;
    var id = String(r[2]).trim(); if (!id) return;
    var m = Number(den.slice(0, 4) + den.slice(5, 7));
    var stav = String(r[3]);
    var k = id + '|' + m;
    if (!lide[id]) return neznam('Docházka', id, den, 'ID není v listu Lidé (doplň jméno)');
    if (stav === 'přítomen' || stav === 'pozdě') {
      (naSmene[den + '|' + r[1]] = naSmene[den + '|' + r[1]] || []).push(id);
      ucasti[k] = (ucasti[k] || 0) + 1;
      mamSmenu[k] = true;
    }
    if (stav === 'pozdě') pozdni[k] = (pozdni[k] || 0) + 1;
    if (stav === 'nepřišel') nepr[k] = (nepr[k] || 0) + 1;
  });

  // Aktivita: počet směn, nepříchody (jen za skončené měsíce)
  Object.keys(ucasti).forEach(function (k) {
    var p = k.split('|'), m = Number(p[1]);
    if (m >= dnesMesic) return;
    pridej(p[0], prvniDen_(m), 'Aktivita', pasmo(v.pasmaSmeny, ucasti[k]), 'Směny', ucasti[k] + ' odpracovaných směn');
  });
  Object.keys(nepr).forEach(function (k) {
    var p = k.split('|'), m = Number(p[1]);
    if (m >= dnesMesic) return;
    pridej(p[0], prvniDen_(m), 'Aktivita', nepr[k] * (Number(cfg['Nepříchod na směnu']) || 0), 'Nepříchod', nepr[k] + '× nepřišel podle Sinch');
  });
  // Pozdní příchody: mínus jen když se opakují nad toleranci v okně N měsíců. 0 bodů = vypnuto.
  var okno = Number(cfg['Pozdní příchody: okno (měsíce)']) || 3;
  var tol = Number(cfg['Pozdní příchody: tolerance v okně']) || 0;
  var bodyPz = Number(cfg['Pozdní příchody: body']) || 0;
  if (bodyPz) {
    Object.keys(pozdni).forEach(function (k) {
      var p = k.split('|'), id = p[0], m = Number(p[1]), soucet = 0, mm = m;
      if (m >= dnesMesic) return;
      for (var i = 0; i < okno; i++) { soucet += pozdni[id + '|' + mm] || 0; mm = predchoziMesic_(mm); }
      if (soucet > tol) pridej(id, prvniDen_(m), 'Aktivita', bodyPz, 'Pozdní příchody',
        pozdni[k] + '× tento měsíc, ' + soucet + '× za ' + okno + ' měs. (tolerance ' + tol + ')');
    });
  }

  // --- report recenzí: jeden report za směnu → body všem, kdo na směně podle Sinch opravdu byli
  var R = radky_(v.recenze);
  if (R.rows.length) {
    var rTs = sloupec_(R.head, ['casova znacka', 'timestamp']);
    var rDat = sloupec_(R.head, ['datum smeny', 'datum']);
    var rCast = sloupec_(R.head, ['smena', 'cast']);
    var rOsl = sloupec_(R.head, ['osloveno', 'oslovil']);
    var rZis = sloupec_(R.head, ['ziskano', 'recenzi']);
    var hotovo = {};
    R.rows.forEach(function (r) {
      var d = datum_(r[rDat]) || datum_(r[rTs]); if (!d) return;
      var den = klicDne_(d), cast = /odpo/i.test(String(r[rCast])) ? 'odpolední' : 'ranní';
      var sk = den + '|' + cast;
      if (hotovo[sk]) return neznam('Report recenzí', den + ' ' + cast, d, 'Za tuto směnu už report je, počítá se první');
      hotovo[sk] = true;
      var kdo = naSmene[sk] || [];
      if (!kdo.length) return neznam('Report recenzí', den + ' ' + cast, d, 'V docházce Sinch na této směně nikdo není (směna neuzavřená nebo docházka nestažená?)');
      var n = Number(r[rOsl]) || 0, z = rZis >= 0 ? Number(r[rZis]) || 0 : null;
      var b = pasmo(v.pasmaRecenze, n);
      kdo.forEach(function (id) {
        pridej(id, d, 'Recenze', b, 'Report recenzí', cast + ' směna: ' + n + ' oslovených' + (z !== null ? ', ' + z + (z === 1 ? ' recenze' : z > 1 && z < 5 ? ' recenze' : ' recenzí') : '') + ', na směně ' + kdo.length + (kdo.length === 1 ? ' člověk' : kdo.length < 5 ? ' lidé' : ' lidí'));
      });
    });
  }

  // --- speciální body (formulář)
  var akce = {};
  v.akce.forEach(function (r) { if (r[0]) akce[String(r[0]).trim()] = { kat: String(r[1]).trim(), body: Number(r[2]) }; });
  var B = radky_(v.body);
  if (B.rows.length) {
    var bTs = sloupec_(B.head, ['casova znacka', 'timestamp']), bKus = sloupec_(B.head, ['kustod']);
    var bDat = sloupec_(B.head, ['datum']), bTyp = sloupec_(B.head, ['typ akce']), bDuv = sloupec_(B.head, ['duvod']);
    B.rows.forEach(function (r) {
      var id = najdi(r[bKus]), d = datum_(r[bDat]) || datum_(r[bTs]), a = akce[String(r[bTyp] || '').trim()];
      if (!d) return neznam('Speciální body', r[bKus], '', 'Chybí datum');
      if (!id) return neznam('Speciální body', r[bKus], d, 'Kustod není v listu Lidé');
      if (!a) return neznam('Speciální body', r[bTyp], d, 'Typ akce není v Pravidlech');
      pridej(id, d, a.kat, a.body, 'Speciální body', String(r[bTyp]) + ': ' + String(r[bDuv] || ''));
    });
  }

  // --- test: první pokus v měsíci; kdo měl směnu a test nevyplnil, dostane mínus
  var testMesice = {}, prvni = {};
  (v.testy || []).forEach(function (vals) {
    var T = radky_(vals); if (!T.rows.length) return;
    var tTs = sloupec_(T.head, ['casova znacka', 'timestamp']), tEm = sloupec_(T.head, ['e-mail', 'email']);
    var tSc = sloupec_(T.head, ['skore', 'score']), tJm = sloupec_(T.head, ['jmeno']);
    T.rows.forEach(function (r) {
      var d = datum_(r[tTs]); if (!d) return;
      testMesice[mesic(d)] = true;
      var id = najdi(r[tEm]) || (tJm >= 0 ? najdi(r[tJm]) : null);
      if (!id) return neznam('Test', r[tEm], d, 'E-mail není v listu Lidé');
      var k = id + '|' + mesic(d);
      if (!prvni[k] || prvni[k].d > d) prvni[k] = { d: d, score: r[tSc] };
    });
  });
  Object.keys(prvni).forEach(function (k) {
    var x = prvni[k], id = k.split('|')[0];
    var m = String(x.score).match(/([\d.,]+)\s*\/\s*([\d.,]+)/);
    if (!m) return neznam('Test', id, x.d, 'Nečitelné skóre: ' + x.score);
    var a = Number(m[1].replace(',', '.')), b = Number(m[2].replace(',', '.')), pct = b ? a / b : 0;
    pridej(id, x.d, 'Znalosti', pasmo(v.pasmaTest, pct), 'Test', 'Test ' + a + '/' + b + ' (' + Math.round(pct * 100) + ' %)');
  });
  var penal = Number(cfg['Test neodevzdán']) || 0;
  Object.keys(testMesice).forEach(function (mk) {
    var m = Number(mk); if (m >= dnesMesic) return;
    Object.keys(lide).forEach(function (id) {
      var p = lide[id], k = id + '|' + m;
      if (p.nastup && mesic(p.nastup) >= m) return;
      if (prvni[k] || !mamSmenu[k]) return;
      pridej(id, posledniDen_(m), 'Znalosti', penal, 'Test neodevzdán', 'Měl(a) směnu, test nevyplnil(a)');
    });
  });

  // --- report prohlídek
  var P = radky_(v.prohlidky);
  if (P.rows.length) {
    var pTs = sloupec_(P.head, ['casova znacka', 'timestamp']), pEm = sloupec_(P.head, ['e-mail', 'email']);
    var pJm = sloupec_(P.head, ['jmeno', 'pruvodce']), pDat = sloupec_(P.head, ['datum prohlidky', 'datum']);
    var pSk = sloupec_(P.head, ['skola', 'skupina']);
    P.rows.forEach(function (r) {
      var d = datum_(r[pDat]) || datum_(r[pTs]); if (!d) return;
      var id = najdi(r[pEm]) || (pJm >= 0 ? najdi(r[pJm]) : null);
      if (!id) return neznam('Report prohlídek', r[pEm] || r[pJm], d, 'Není v listu Lidé');
      pridej(id, d, 'Znalosti', Number(cfg['Body za prohlídku']) || 0, 'Prohlídka', 'Prohlídka: ' + (pSk >= 0 ? r[pSk] : ''));
    });
  }

  // Datum, pak kategorie a záznam (lidé ze stejné směny jsou pod sebou), pak ID
  log.sort(function (a, b) {
    return (a[6] - b[6]) || String(a[2]).localeCompare(String(b[2])) || String(a[5]).localeCompare(String(b[5])) ||
      (String(a[0]) < String(b[0]) ? -1 : 1);
  });

  // --- přehled: měsíční součet se stropem, kumulace, level
  var strop = Number(cfg['Měsíční strop (+/−)']) || 3;
  var soucty = {};
  log.forEach(function (r) {
    var k = r[0] + '|' + r[2] + '|' + r[1];
    soucty[k] = (soucty[k] || 0) + Number(r[3]);
  });
  var celkem = {};
  Object.keys(soucty).forEach(function (k) {
    var p = k.split('|');
    var b = Math.max(-strop, Math.min(strop, soucty[k]));
    celkem[p[0] + '|' + p[1]] = Math.max(0, (celkem[p[0] + '|' + p[1]] || 0) + b);
  });
  function level(body) {
    var l = 0;
    v.levely.map(function (r) { return [Number(r[0]), Number(r[1])]; }).filter(function (r) { return !isNaN(r[0]); })
      .sort(function (a, b) { return a[0] - b[0]; }).forEach(function (r) { if (body >= r[0]) l = r[1]; });
    return l;
  }
  // Co je teď v Sinchu (sloupce „… v Sinchu“ v listu Přehled vyplňuje člověk po přepsání odznaků)
  var vSinchu = {};
  var Sx = radky_(v.sinchLevely);
  if (Sx.rows.length) {
    var ci = KATEGORIE.map(function (k) { return sloupec_(Sx.head, [k.toLowerCase() + ' v sinchu']); });
    var cid = sloupec_(Sx.head, ['sinch id']); if (cid < 0) cid = 0;
    Sx.rows.forEach(function (r) { vSinchu[String(r[cid])] = ci.map(function (i) { return i < 0 ? '' : r[i]; }); });
  }
  var prehled = [], zmeny = [];
  Object.keys(lide).sort(function (a, b) { return lide[a].jmeno.localeCompare(lide[b].jmeno); }).forEach(function (id) {
    var p = lide[id];
    if (p.odchod && p.odchod <= v.dnes) return;
    var levely = [], body = [];
    var sinch = vSinchu[id] || ['', '', ''];
    KATEGORIE.forEach(function (kat, i) {
      var b = celkem[id + '|' + kat] || 0, l = level(b);
      levely.push(l); body.push(b);
      var s = sinch[i] === '' ? 0 : Number(sinch[i]);
      if (l !== s) zmeny.push([p.jmeno, kat, s + ' → ' + l, id]);
    });
    // Pořadí sloupců: nejdřív to, co člověk hledá (jméno a levely), Sinch ID až na konci.
    prehled.push([p.jmeno].concat(levely, body, sinch, [id]));
  });
  var hlav = ['Jméno'];
  KATEGORIE.forEach(function (k) { hlav.push(k + ' level'); });
  KATEGORIE.forEach(function (k) { hlav.push(k + ' body'); });
  KATEGORIE.forEach(function (k) { hlav.push(k + ' v Sinchu'); });
  hlav.push('Sinch ID');
  prehled.unshift(hlav);
  return { log: log, neznami: neznami, prehled: prehled, zmeny: zmeny };
}

// ---------------------------------------------------------------- VZHLED
// Černobílý styl podle Signal Grade. Barva = význam: levely, plus/mínus, žlutá = sem píšeš ty.
// Spouští se z menu (Odznaky → Upravit vzhled) a v lehké verzi po každém přepočtu.

var B = {
  INK: '#111111', SEDA: '#6b6b6b', PAPIR: '#f4f4f2', CARA: '#dcdcdc', BILA: '#ffffff',
  VSTUP: '#fff1c7', VSTUP_HLAV: '#f9dca4', PLUS: '#d6f0d4', MINUS: '#f9cfcf', POZOR: '#fbe3c4',
  L0: '#eeeeee', L1: '#f1d3b6', L2: '#dfe3ea', L3: '#f6d96b'
};
var PORADI = ['Start', SH.PREHLED, SH.ZMENY, SH.NEZNAMI, SH.LOG, SH.DOCHAZKA, SH.LIDE, SH.PRAVIDLA];

function upravitVzhled(lehce) {
  lehce = lehce === true;
  var ss = SpreadsheetApp.getActive();
  var listy = {};
  ss.getSheets().forEach(function (sh) { listy[sh.getName()] = sh; });

  // Docházka: doplnit jména podle Lidé (sloupec H, jen pro čtení)
  var jmena = {};
  radky_(hodnoty_(listy[SH.LIDE])).rows.forEach(function (r) { jmena[String(r[0])] = r[1]; });
  var doch = listy[SH.DOCHAZKA];
  if (doch && doch.getLastRow() > 1) {
    var ids = doch.getRange(2, 3, doch.getLastRow() - 1, 1).getValues();
    doch.getRange(1, 8).setValue('Jméno');
    doch.getRange(2, 8, ids.length, 1).setValues(ids.map(function (r) { return [r[0] === '' ? '' : (jmena[String(r[0])] || '?')]; }));
  }

  // Hlavičky listů, které plní skript (zapis_ hlavičku nepřepisuje)
  hlavicka_(listy[SH.LOG], ['Jméno', 'Měsíc', 'Kategorie', 'Body', 'Zdroj', 'Detail', 'Datum', 'Sinch ID']);
  hlavicka_(listy[SH.ZMENY], ['Jméno', 'Odznak', 'Level (Sinch → nový)', 'Sinch ID']);
  hlavicka_(listy[SH.NEZNAMI], ['Zdroj', 'Hodnota', 'Datum', 'Co s tím']);

  // Obecný styl tabulek
  [[SH.PREHLED, 0], [SH.ZMENY, 0], [SH.NEZNAMI, 0], [SH.LOG, 0], [SH.DOCHAZKA, 0], [SH.LIDE, 1]].forEach(function (x) {
    if (listy[x[0]]) styl_(listy[x[0]], x[1] === 1);
  });

  var sh;
  if ((sh = listy[SH.PREHLED])) {
    var n = Math.max(sh.getLastColumn(), 1), rows = Math.max(sh.getMaxRows() - 1, 1);
    var head = sh.getRange(1, 1, 1, n).getValues()[0].map(normJmeno_);
    var pravidla = [];
    head.forEach(function (h, i) {
      var col = sh.getRange(1, i + 1), data = sh.getRange(2, i + 1, rows, 1);
      if (h.indexOf('level') > -1) {
        col.setBackground(B.INK);
        data.setHorizontalAlignment('center').setFontWeight('bold');
        sh.setColumnWidth(i + 1, 120);
        var L = data.getA1Notation().replace(/[0-9:].*$/, '');
        // Vzorce bez oddělovačů argumentů, aby fungovaly v českém i anglickém nastavení tabulky
        [['=' + L + '2&""="0"', B.L0], ['=' + L + '2&""="1"', B.L1], ['=' + L + '2&""="2"', B.L2], ['=N(' + L + '2)>=3', B.L3]].forEach(function (p) {
          pravidla.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(p[0]).setBackground(p[1]).setRanges([data]).build());
        });
      } else if (h.indexOf('body') > -1) {
        col.setBackground('#444444');
        data.setHorizontalAlignment('center').setFontColor(B.SEDA);
        sh.setColumnWidth(i + 1, 110);
      } else if (h.indexOf('v sinchu') > -1) {
        col.setBackground(B.VSTUP_HLAV).setFontColor(B.INK);
        data.setBackground(B.VSTUP).setHorizontalAlignment('center');
        sh.setColumnWidth(i + 1, 130);
      } else if (h.indexOf('sinch id') > -1) {
        col.setBackground('#8a8a8a');
        data.setFontColor(B.SEDA).setHorizontalAlignment('center');
        sh.setColumnWidth(i + 1, 90);
      } else {
        sh.setColumnWidth(i + 1, 200);
        data.setFontWeight('bold');
      }
    });
    sh.setFrozenColumns(1);
    sh.setConditionalFormatRules(pravidla);
  }

  if ((sh = listy[SH.LOG])) {
    sirky_(sh, [170, 80, 100, 60, 150, 420, 100, 80]);
    var body = sh.getRange(2, 4, Math.max(sh.getMaxRows() - 1, 1), 1).setHorizontalAlignment('center').setFontWeight('bold');
    sh.getRange(2, 7, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('d. m. yyyy');
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground(B.PLUS).setRanges([body]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground(B.MINUS).setRanges([body]).build()
    ]);
  }

  if ((sh = listy[SH.DOCHAZKA])) {
    sirky_(sh, [100, 90, 80, 100, 70, 200, 120, 170]);
    var max = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(2, 1, max, 1).setNumberFormat('d. m. yyyy');
    var radky = sh.getRange(2, 1, max, 8);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$D2="nepřišel"').setBackground(B.MINUS).setRanges([radky]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$D2="pozdě"').setBackground(B.POZOR).setRanges([radky]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$D2="omluven"').setFontColor('#9a9a9a').setRanges([radky]).build()
    ]);
  }

  if ((sh = listy[SH.ZMENY])) {
    sirky_(sh, [200, 110, 170, 90]);
    sh.getRange(2, 3, Math.max(sh.getMaxRows() - 1, 1), 1).setFontWeight('bold').setHorizontalAlignment('center');
  }
  if ((sh = listy[SH.NEZNAMI])) {
    sirky_(sh, [130, 220, 100, 420]);
    sh.getRange(2, 4, Math.max(sh.getMaxRows() - 1, 1), 1).setWrap(true);
  }
  if ((sh = listy[SH.LIDE])) sirky_(sh, [90, 200, 240, 100, 100]);
  if ((sh = listy[SH.PRAVIDLA])) {
    sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).setBackground(B.INK).setFontColor(B.BILA).setFontWeight('bold');
    sh.getRange(2, 2, Math.max(sh.getMaxRows() - 1, 1), 1).setBackground(B.VSTUP);
    sh.setFrozenRows(1);
  }

  start_(ss, listy);

  if (!lehce) {
    // Barvy záložek, pořadí a skrytí vstupů z formulářů
    var barvy = {};
    barvy['Start'] = B.INK; barvy[SH.PREHLED] = B.INK; barvy[SH.ZMENY] = '#e8833a'; barvy[SH.NEZNAMI] = '#d64545';
    barvy[SH.LOG] = '#9e9e9e'; barvy[SH.DOCHAZKA] = '#9e9e9e'; barvy[SH.LIDE] = '#f2c14e'; barvy[SH.PRAVIDLA] = '#f2c14e';
    ss = SpreadsheetApp.getActive();
    PORADI.forEach(function (nazev, i) {
      var s = ss.getSheetByName(nazev); if (!s) return;
      s.setTabColor(barvy[nazev]);
      ss.setActiveSheet(s); ss.moveActiveSheet(i + 1);
    });
    ss.getSheets().forEach(function (s) { if (s.getName().indexOf('IN_') === 0) s.hideSheet(); });
    ss.setActiveSheet(ss.getSheetByName('Start'));
    oznam_('Vzhled upraven. Listy IN_… jsou skryté (Zobrazit → Skryté listy).');
  }
}

function hlavicka_(sh, h) { if (sh) sh.getRange(1, 1, 1, h.length).setValues([h]); }
function sirky_(sh, w) { w.forEach(function (x, i) { sh.setColumnWidth(i + 1, x); }); }

function styl_(sh, vstup) {
  var n = Math.max(sh.getLastColumn(), 1), max = sh.getMaxRows();
  sh.getBandings().forEach(function (b) { b.remove(); });
  var vse = sh.getRange(1, 1, max, n);
  vse.setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setFontColor(B.INK).setBackground(null);
  sh.getRange(1, 1, max, n).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(vstup ? B.VSTUP_HLAV : B.INK).setFirstRowColor(B.BILA).setSecondRowColor('#f7f7f5');
  sh.getRange(1, 1, 1, n).setFontColor(vstup ? B.INK : B.BILA).setFontWeight('bold').setFontSize(10)
    .setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
}

function start_(ss, listy) {
  var sh = listy['Start'] || ss.insertSheet('Start', 0);
  sh.clear(); sh.getRange('A1:H60').breakApart();
  sh.setHiddenGridlines(true);
  sh.getRange('A1:H60').setFontFamily('Arial').setFontColor(B.INK).setVerticalAlignment('middle');
  sirky_(sh, [24, 190, 190, 190, 190, 24]);

  var pocet = function (nazev) { var s = listy[nazev]; return s ? radky_(hodnoty_(s)).rows.length : 0; };
  var kustodu = pocet(SH.PREHLED), nez = pocet(SH.NEZNAMI), zm = pocet(SH.ZMENY);
  var nastaveni = {};
  if (listy[SH.PRAVIDLA]) hodnoty_(listy[SH.PRAVIDLA]).forEach(function (r) { nastaveni[String(r[0]).trim()] = r[1]; });
  var posl = nastaveni['Naposledy přepočteno'];
  var poslText = posl instanceof Date ? Utilities.formatDate(posl, tz_(ss), 'd. M. HH:mm') : '–';

  sh.getRange('B2').setValue('ODZNAKY KUSTODŮ').setFontSize(22).setFontWeight('bold');
  sh.getRange('B3').setValue('Signal Space · body se počítají samy, ty jen kontroluješ a přepisuješ odznaky v Sinch')
    .setFontColor(B.SEDA).setFontSize(10);
  sh.setRowHeight(2, 40);

  // Dlaždice
  var dl = [
    ['KUSTODŮ', kustodu, 'aktivních v Přehledu', null],
    ['KE KONTROLE', nez, 'záznamů v listu Neznámí', nez ? B.MINUS : null],
    ['PŘEPSAT V SINCH', zm, 'změn odznaků', zm ? B.POZOR : null],
    ['PŘEPOČTENO', poslText, 'automaticky denně v 5:00', null]
  ];
  dl.forEach(function (d, i) {
    var c = 2 + i, bg = d[3] || B.PAPIR;
    sh.getRange(5, c).setValue(d[0]).setFontSize(9).setFontWeight('bold').setFontColor(B.SEDA);
    sh.getRange(6, c).setValue(d[1]).setFontSize(i === 3 ? 18 : 28).setFontWeight('bold').setHorizontalAlignment('left');
    sh.getRange(7, c).setValue(d[2]).setFontSize(9).setFontColor(B.SEDA);
    sh.getRange(5, c, 3, 1).setBackground(bg);
  });
  sh.getRange('B5:E7').setBorder(true, true, true, true, true, false, B.BILA, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(6, 48);

  // Kde co najdu
  sekce_(sh, 9, 'KDE CO NAJDU');
  var mapa = [
    [SH.PREHLED, 'Levely a body všech kustodů. Žluté sloupce „v Sinchu“ vyplňuješ ty.', 'skript + ty'],
    [SH.ZMENY, 'Komu přepsat odznak v Sinch a na jaký level.', 'skript'],
    [SH.NEZNAMI, 'Co skript nedokázal přiřadit a proč.', 'skript'],
    [SH.LOG, 'Každý bod: komu, kolik, za co a kdy.', 'skript'],
    [SH.DOCHAZKA, 'Směny ze Sinch: kdo byl, kdo přišel pozdě, kdo nepřišel.', 'skript (Sinch API)'],
    [SH.LIDE, 'Sinch ID, jméno, e-mail pro test, nástup a odchod.', 'ty'],
    [SH.PRAVIDLA, 'Kolik bodů za co, levely a měsíční strop.', 'ty'],
    ['Formuláře (IN_…)', 'Odpovědi z formulářů. Skryté: Zobrazit → Skryté listy.', 'formuláře']
  ];
  sh.getRange(10, 2, 1, 4).setValues([['List', 'K čemu je', '', 'Kdo do něj píše']])
    .setFontWeight('bold').setFontSize(9).setFontColor(B.SEDA);
  mapa.forEach(function (m, i) {
    var r = 11 + i, cil = listy[m[0]];
    var odkaz = SpreadsheetApp.newRichTextValue().setText(m[0] + (cil ? '  →' : ''));
    if (cil) odkaz.setLinkUrl('#gid=' + cil.getSheetId());
    sh.getRange(r, 2).setRichTextValue(odkaz.build()).setFontWeight('bold');
    sh.getRange(r, 3, 1, 2).merge().setValue(m[1]).setWrap(true);
    sh.getRange(r, 5).setValue(m[2]).setFontColor(B.SEDA);
    if (m[2].indexOf('ty') === 0 || m[2].indexOf('+ ty') > -1) sh.getRange(r, 5).setBackground(B.VSTUP);
    sh.setRowHeight(r, 30);
  });
  sh.getRange(11, 2, mapa.length, 4).setBorder(null, null, true, null, null, true, B.CARA, SpreadsheetApp.BorderStyle.SOLID);

  // Měsíční postup
  var r0 = 11 + mapa.length + 1;
  sekce_(sh, r0, 'JEDNOU ZA MĚSÍC');
  [
    '1. Do konce měsíce uzavři v Sinch všechny směny a nastav stav (přítomen, pozdě, nepřišel, omluven).',
    '2. 2. den v měsíci se docházka stáhne sama. Ručně: menu Odznaky → 1. Stáhnout docházku.',
    '3. Otevři Neznámí a vyřeš, co skript nepřiřadil.',
    '4. Otevři Změnit v Sinchu, přepiš odznaky v Sinch a nový stav zapiš do žlutých sloupců v Přehledu.'
  ].forEach(function (t, i) {
    sh.getRange(r0 + 1 + i, 2, 1, 4).merge().setValue(t).setWrap(true);
    sh.setRowHeight(r0 + 1 + i, 26);
  });

  // Barvy
  var r1 = r0 + 6;
  sekce_(sh, r1, 'CO ZNAMENAJÍ BARVY');
  [['Level 0', B.L0], ['Level 1 · bronz', B.L1], ['Level 2 · stříbro', B.L2], ['Level 3 · zlato', B.L3]].forEach(function (x, i) {
    sh.getRange(r1 + 1, 2 + i).setValue(x[0]).setBackground(x[1]).setHorizontalAlignment('center').setFontWeight('bold');
  });
  [['Žlutá = sem píšeš ty', B.VSTUP], ['Zelená = plus body', B.PLUS], ['Oranžová = pozdě / ke změně', B.POZOR], ['Červená = mínus / nepřišel', B.MINUS]].forEach(function (x, i) {
    sh.getRange(r1 + 2, 2 + i).setValue(x[0]).setBackground(x[1]).setHorizontalAlignment('center').setFontSize(9);
  });
  sh.getRange(r1 + 1, 2, 2, 4).setBorder(true, true, true, true, true, true, B.BILA, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeights(r1 + 1, 2, 30);
}

function sekce_(sh, r, text) {
  sh.getRange(r, 2).setValue(text).setFontSize(11).setFontWeight('bold');
  sh.getRange(r, 2, 1, 4).setBorder(null, null, true, null, null, null, B.INK, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.setRowHeight(r, 30);
}

// ---------------------------------------------------------------- FORMULÁŘE

function vytvoritFormulare() {
  var ss = SpreadsheetApp.getActive();
  var cfg = nactiNastaveni_(ss);
  if (!cfg.hodnoty['ID formuláře bodů']) {
    var f = FormApp.create('Odznaky – speciální body');
    f.setDescription('Zapisuje jen zástupce provozu. Vždy uveď důvod a z jakého reportu bod je.');
    f.addListItem().setTitle('Kustod').setRequired(true).setChoiceValues(['(doplní se)']);
    f.addDateItem().setTitle('Datum události').setRequired(true);
    f.addListItem().setTitle('Typ akce').setRequired(true).setChoiceValues(['(doplní se)']);
    f.addParagraphTextItem().setTitle('Důvod (co se stalo, z jakého reportu)').setRequired(true);
    pripojit_(ss, f, SH.BODY);
    cfg.nastav('ID formuláře bodů', f.getId());
  }
  if (!cfg.hodnoty['ID formuláře recenzí']) {
    var r = FormApp.create('Report recenzí za směnu');
    r.setDescription('Vyplňuje JEDEN kustod za celou směnu. Body dostanou všichni, kdo na směně podle Sinch byli. ' +
      'Kdo na směně byl, se bere ze Sinch, nikoho nevypisuj.');
    r.addDateItem().setTitle('Datum směny').setRequired(true);
    r.addMultipleChoiceItem().setTitle('Směna').setChoiceValues(['ranní', 'odpolední']).setRequired(true);
    r.addTextItem().setTitle('Kolik návštěvníků jste oslovili').setRequired(true)
      .setValidation(FormApp.createTextValidation().requireNumber().build());
    r.addTextItem().setTitle('Kolik z nich slíbilo nebo napsalo recenzi')
      .setValidation(FormApp.createTextValidation().requireNumber().build());
    r.addParagraphTextItem().setTitle('Poznámka (nepovinné)');
    pripojit_(ss, r, SH.RECENZE);
    cfg.nastav('ID formuláře recenzí', r.getId());
  }
  if (!cfg.hodnoty['ID formuláře testu']) {
    var t = vytvorTest_(ss, 'Kustodský test');
    cfg.nastav('ID formuláře testu', t.getId());
  }
  aktualizovatSeznamy();
  var c2 = nactiNastaveni_(ss).hodnoty;
  ['bodů', 'recenzí', 'testu'].forEach(function (n) {
    cfg.nastav('Odkaz formuláře ' + n, FormApp.openById(c2['ID formuláře ' + n]).getPublishedUrl());
  });
  oznam_('Hotovo. Odkazy na formuláře jsou v listu Pravidla.');
}

function vytvorTest_(ss, nazev) {
  var t = FormApp.create(nazev);
  t.setIsQuiz(true);
  t.setDescription('Jeden pokus za měsíc, počítá se první odeslání. Termín: do konce měsíce.');
  try { t.setEmailCollectionType(FormApp.EmailCollectionType.VERIFIED); } catch (e) { t.setCollectEmail(true); }
  t.setShuffleQuestions(true);
  OTAZKY.forEach(function (q) {
    var it = Array.isArray(q.ok) ? t.addCheckboxItem() : t.addMultipleChoiceItem();
    it.setTitle(q.q).setPoints(q.b).setRequired(true);
    it.setChoices(q.a.map(function (txt, i) {
      var ok = Array.isArray(q.ok) ? q.ok.indexOf(i) > -1 : q.ok === i;
      return it.createChoice(txt, ok);
    }));
    if (q.proc) it.setFeedbackForIncorrect(FormApp.createFeedback().setText(q.proc).build());
  });
  pripojit_(ss, t, SH.TESTY);
  return t;
}

/** Ve formuláři bodů: „Jméno (ID 123)“ pro aktivní lidi, typy akcí z Pravidel. */
function aktualizovatSeznamy() {
  var ss = SpreadsheetApp.getActive();
  var cfg = nactiNastaveni_(ss);
  var id = cfg.hodnoty['ID formuláře bodů'];
  if (!id) return;
  var f = FormApp.openById(id);
  var dnes = new Date();
  var jmena = radky_(hodnoty_(ss.getSheetByName(SH.LIDE))).rows.filter(function (r) {
    var o = datum_(r[4]); return String(r[0]).trim() && !(o && o <= dnes);
  }).map(function (r) { return String(r[1]).trim() + ' (ID ' + String(r[0]).trim() + ')'; }).sort();
  var typy = cfg.tabulka('Typ akce').map(function (r) { return String(r[0]).trim(); }).filter(String);
  f.getItems(FormApp.ItemType.LIST).forEach(function (it) {
    if (it.getTitle() === 'Kustod' && jmena.length) it.asListItem().setChoiceValues(jmena);
    if (it.getTitle() === 'Typ akce' && typy.length) it.asListItem().setChoiceValues(typy);
  });
}

function zapnoutAutomat() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['prepocitat', 'denniBeh'].indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('denniBeh').timeBased().everyDays(1).atHour(5).create();
  ScriptApp.newTrigger('prepocitat').forSpreadsheet(ss).onFormSubmit().create();
  oznam_('Zapnuto: každý den v 5:00 přepočet, 2. v měsíci navíc docházka ze Sinch, a přepočet po každém formuláři.');
}

// ---------------------------------------------------------------- OTÁZKY TESTU
// ok = index správné odpovědi (od 0), u více správných pole indexů. b = body. proc = vysvětlení při chybě.

var OTAZKY = [
  { q: 'Do kdy se nejpozději můžeš odhlásit ze směny bez sankcí?', b: 1, ok: 1,
    a: ['24 hodin před začátkem', '48 hodin před začátkem', '72 hodin před začátkem', 'Kdykoli, stačí napsat do skupiny'],
    proc: 'Bez sankcí nejpozději 48 h před začátkem směny.' },
  { q: 'Během směny zjistíš poškozenou instalaci. Co uděláš jako první?', b: 1, ok: 1,
    a: ['Napíšu to do reportu na konci směny', 'Okamžitě to nahlásím a zajistím, aby se k místu nikdo nepřibližoval', 'Zkusím to opravit sám', 'Dojdu za technikem do office'],
    proc: 'Okamžité hlášení a zajištění místa.' },
  { q: 'Jaké je číslo zdravotnické záchranné služby?', b: 1, ok: 1,
    a: ['150', '155', '156', '158'], proc: '155 záchranka, 150 hasiči, 156 městská policie, 158 Policie ČR.' },
  { q: 'Co je v expozici při focení povoleno?', b: 1, ok: 0,
    a: ['Fotit mobilem bez blesku', 'Blesk, když je v místnosti tma', 'Selfie tyč', 'Gimbal na video'],
    proc: 'Zakázaný je blesk, stativy, selfie tyče, gimbaly a přídavná světla.' },
  { q: 'Návštěvník se ptá na něco, co nevíš. Co řekneš?', b: 1, ok: 3,
    a: ['To nevím.', 'Zkusím odhadnout odpověď', 'Podívejte se na web', 'Nevím, ale zjistím vám to'],
    proc: '„Nevím“ vždy spojit s „ale zjistím vám to“.' }
  // Plná sada otázek z původního skriptu se sem vloží při spuštění naostro (viz README).
];

// ---------------------------------------------------------------- POMOCNÉ

function nactiNastaveni_(ss) {
  var sh = ss.getSheetByName(SH.PRAVIDLA);
  var data = sh.getDataRange().getValues();
  var hodnoty = {}, radek = {};
  for (var i = 0; i < data.length; i++) {
    var k = String(data[i][0] || '').trim();
    if (k) { hodnoty[k] = data[i][1]; radek[k] = i + 1; }
  }
  return {
    hodnoty: hodnoty,
    nastav: function (k, v) {
      if (!radek[k]) { var r = 2; while (String(sh.getRange(r, 1).getValue()).trim()) r++; sh.getRange(r, 1).setValue(k); radek[k] = r; }
      sh.getRange(radek[k], 2).setValue(v);
    },
    tabulka: function (h) { return tabulka_(data, h); }
  };
}

function tabulka_(data, hlavicka) {
  for (var r = 0; r < data.length; r++) for (var c = 0; c < data[r].length; c++) {
    if (String(data[r][c]).trim() === hlavicka) {
      var out = [];
      for (var i = r + 1; i < data.length && data[i][c] !== '' && data[i][c] !== null; i++) out.push(data[i].slice(c, c + 4));
      return out;
    }
  }
  return [];
}

// Toast vpravo dole v tabulce: nečeká na kliknutí, takže běh z editoru se hned ukončí.
function oznam_(t) { Logger.log(t); try { SpreadsheetApp.getActive().toast(t, 'Odznaky', 10); } catch (e) { } }
// Vždy pražský čas. Časové pásmo tabulky může být nastavené jinak (např. tabulka nahraná z .xlsx má pásmo účtu)
// a pak by se odpolední směny počítaly jako ranní.
function tz_(ss) { return 'Europe/Prague'; }
function hodnoty_(sh) { return sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : []; }

function zapis_(sh, rows, sirka) {
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(sirka, sh.getLastColumn())).clearContent();
  if (!rows.length) return;
  if (sh.getName() === SH.PREHLED) { sh.getRange(1, 1, rows.length, sirka).setValues(rows); return; }
  sh.getRange(2, 1, rows.length, sirka).setValues(rows);
}

function pripojit_(ss, form, nazev) {
  var pred = ss.getSheets().map(function (s) { return s.getSheetId(); });
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  var novy = null;
  for (var pokus = 0; pokus < 10 && !novy; pokus++) {
    Utilities.sleep(1000);
    ss = SpreadsheetApp.openById(ss.getId());
    ss.getSheets().forEach(function (s) { if (pred.indexOf(s.getSheetId()) < 0) novy = novy || s; });
  }
  if (!novy) return;
  var stary = ss.getSheetByName(nazev);
  if (stary && stary.getSheetId() !== novy.getSheetId()) stary.setName(nazev + '_' + Utilities.formatDate(new Date(), tz_(ss), 'yyyyMMdd_HHmm'));
  novy.setName(nazev);
}

function radky_(values) {
  if (!values || values.length < 2) return { head: [], rows: [] };
  return {
    head: values[0].map(function (h) { return normJmeno_(h); }),
    rows: values.slice(1).filter(function (r) { return r.some(function (x) { return x !== '' && x !== null; }); })
  };
}

function sloupec_(head, klice) {
  for (var k = 0; k < klice.length; k++) {
    var key = normJmeno_(klice[k]); if (!key) continue;
    for (var i = 0; i < head.length; i++) if (head[i].indexOf(key) > -1) return i;
  }
  return -1;
}

function normEmail_(x) { var s = String(x || '').trim().toLowerCase(); return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s) ? s : ''; }
function normJmeno_(x) {
  return String(x === null || x === undefined ? '' : x).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
}
function datum_(x) {
  if (Object.prototype.toString.call(x) === '[object Date]') return isNaN(x.getTime()) ? null : x;
  var s = String(x || '').trim(); if (!s) return null;
  var m = s.match(/^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/); if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
  return null;
}
function klicDne_(x) {
  var d = datum_(x); if (!d) return '';
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function mesicZRetezce_(x) { var k = klicDne_(x); return k ? Number(k.slice(0, 4) + k.slice(5, 7)) : 0; }
function predchoziMesic_(m) { return m % 100 === 1 ? (Math.floor(m / 100) - 1) * 100 + 12 : m - 1; }
function prvniDen_(m) { return new Date(Math.floor(m / 100), (m % 100) - 1, 1, 12); }
function posledniDen_(m) { return new Date(Math.floor(m / 100), (m % 100), 0, 12); }
