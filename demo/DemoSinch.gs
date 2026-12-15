/**
 * JEN PRO DEMO: založí v demo Sinchi 6 směn (27.–29. 11. 2026, ranní + odpolední) a přiřadí na ně demo kustody.
 * Vlož jako druhý soubor do Apps Scriptu demo tabulky (+ → Skript → DemoSinch) a spusť demoZalozitSmeny jednou.
 * Používá SINCH_API_KEY z Vlastností skriptu a adresu z Pravidel. Na ostrý Sinch to nikdy nespouštěj.
 */

var DEMO_PLAN = [
  // [den, část, začátek, konec, [Sinch ID]]
  ['2026-11-27', 'ranní',     '09:45', '14:45', [13697, 13699, 13705]],
  ['2026-11-27', 'odpolední', '14:30', '20:00', [13702, 13707, 13700]],
  ['2026-11-28', 'ranní',     '09:45', '14:45', [13698, 13704, 13712]],
  ['2026-11-28', 'odpolední', '14:30', '20:00', [13708, 13710, 13711]],
  ['2026-11-29', 'ranní',     '09:45', '14:45', [13697, 13715, 13703]],
  ['2026-11-29', 'odpolední', '14:30', '20:00', [13713, 13714, 13716]],
];
var DEMO_PROFESE = 6; // Hostess v demo Sinchi

function demoApi_(method, path, body) {
  var cfg = nactiNastaveni_(SpreadsheetApp.getActive()).hodnoty;
  var base = String(cfg['Sinch: adresa'] || '').replace(/\/+$/, '');
  if (base.indexOf('demo') < 0) throw new Error('Demo skript běží jen proti demo Sinchi. Adresa v Pravidlech: ' + base);
  var opt = { method: method, headers: { Authorization: 'apikey ' + klic_() }, muteHttpExceptions: true, contentType: 'application/json' };
  if (body) opt.payload = JSON.stringify(body);
  var res = UrlFetchApp.fetch(base + '/api/v2' + path, opt);
  var txt = res.getContentText();
  Logger.log(method + ' ' + path + ' → ' + res.getResponseCode() + ' ' + txt.slice(0, 500));
  if (res.getResponseCode() >= 300) throw new Error(method + ' ' + path + ': ' + res.getResponseCode() + ' ' + txt.slice(0, 500));
  return JSON.parse(txt);
}

function demoZalozitSmeny() {
  var me = demoApi_('get', '/users/profile');
  var userId = (me.data && me.data.id) || me.id;
  var company = demoApi_('get', '/companies?limit=1').data[0];
  var place = demoApi_('get', '/places?limit=1').data[0];
  var shifts = DEMO_PLAN.filter(function (p) { return p[1] === 'ranní'; }).map(function (p) {
    return { name: 'DEMO KUSTODI | ' + p[0], profession_id: DEMO_PROFESE, size: p[4].length, place_id: place.id,
      beginning: p[0] + 'T' + p[2] + ':00+01:00', end: p[0] + 'T' + p[3] + ':00+01:00', hidden: false };
  });
  demoApi_('post', '/orders', [{ name: 'DEMO ODZNAKY | LISTOPAD 2026', company_id: company.id, user_id: userId,
    Job: { name: 'DEMO VŠEDNÍ DEN' }, Shift: shifts }]);

  // pozice nově vytvořených směn
  var pos = demoApi_('get', '/positions?with=Shift&sort=id&direction=desc&limit=100').data;
  var ranni = {}, shiftId = {};
  pos.forEach(function (p) {
    var s = p.Shift || {};
    if (String(s.name || '').indexOf('DEMO KUSTODI') !== 0) return;
    var den = String(p.beginning).slice(0, 10);
    shiftId[den] = p.shift_id || s.id;
    if (Number(p.role) === 0) ranni[den] = p.id;
  });
  // odpolední pozice do stejných směn
  var odpoPlan = DEMO_PLAN.filter(function (p) { return p[1] === 'odpolední'; });
  demoApi_('post', '/positions', odpoPlan.map(function (p) {
    return { shift_id: shiftId[p[0]], profession_id: DEMO_PROFESE, size: p[4].length, name: 'Kustod odpo',
      beginning: p[0] + 'T' + p[2] + ':00+01:00', end: p[0] + 'T' + p[3] + ':00+01:00' };
  }));
  var pos2 = demoApi_('get', '/positions?with=Shift&sort=id&direction=desc&limit=100').data;
  var odpo = {};
  pos2.forEach(function (p) {
    if (p.name === 'Kustod odpo' && String((p.Shift || {}).name || '').indexOf('DEMO KUSTODI') === 0) odpo[String(p.beginning).slice(0, 10)] = p.id;
  });
  // přiřazení lidí
  var att = [];
  DEMO_PLAN.forEach(function (p) {
    var posId = p[1] === 'ranní' ? ranni[p[0]] : odpo[p[0]];
    if (!posId) throw new Error('Nenašel jsem pozici pro ' + p[0] + ' ' + p[1]);
    p[4].forEach(function (uid) { att.push({ user_id: uid, position_id: posId, require_confirmation: false, force_create: true }); });
  });
  demoApi_('post', '/attendance', att);
  oznam_('Hotovo: 6 směn a ' + att.length + ' přiřazení v demo Sinchi. Teď je potřeba směny uzavřít (docházka).');
}

/**
 * Připraví demo tabulku na ukázku se Sinchem (spusť jednou, před demoZalozitSmeny):
 *  - simulovaná docházka dostane ID účasti „SIM-…“ (stažení ze Sinchu ji pak nepřepíše),
 *  - do IN_RECENZE přidá reporty za 6 směn 27.–29. 11., které jsou v demo Sinchi.
 */
function demoPripravitData() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Docházka');
  var n = sh.getLastRow() - 1;
  if (n > 0) {
    var g = sh.getRange(2, 7, n, 1).getValues().map(function (r) {
      var v = String(r[0]); return [v && v.indexOf('SIM-') !== 0 ? 'SIM-' + v : v];
    });
    sh.getRange(2, 7, n, 1).setValues(g);
  }
  var rec = ss.getSheetByName('IN_RECENZE');
  var uz = rec.getDataRange().getValues().some(function (r) { return String(r[5]) === 'směna v demo Sinchi'; });
  if (!uz) {
    [['2026-11-27', 'ranní', 18, 4], ['2026-11-27', 'odpolední', 27, 6], ['2026-11-28', 'ranní', 33, 7],
     ['2026-11-28', 'odpolední', 41, 9], ['2026-11-29', 'ranní', 12, 2], ['2026-11-29', 'odpolední', 25, 5]].forEach(function (x) {
      var p = x[0].split('-').map(Number);
      rec.appendRow([new Date(p[0], p[1] - 1, p[2], x[1] === 'ranní' ? 14 : 20, 10), new Date(p[0], p[1] - 1, p[2], 12),
        x[1], x[2], x[3], 'směna v demo Sinchi']);
    });
  }
  oznam_('Demo data připravená. Teď spusť demoZalozitSmeny.');
}

/** Stáhne docházku za listopad 2026 z demo Sinchu a přepočítá body (spusť z editoru). */
function demoStahnoutAPrepocitat() {
  stahnoutDochazku(202611);
  prepocitat();
}
