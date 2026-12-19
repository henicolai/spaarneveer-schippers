// RESERVEKOPIE van het Google Apps Script 'Spaarneveer schippersrooster'.
// De echte codes zijn hier weggelaten (deze repository is openbaar).
// Bij herinstallatie: vul SCHIPPERSCODE en BEHEERCODE in, en het Sheet-ID bij openById.

/**
 * Spaarneveer schippersrooster — opslag in de Google Sheet 'Spaarneveer wijzigingen'.
 * Na een wijziging: Implementeren > Implementaties beheren > potlood > Nieuwe versie > Implementeren.
 */

const SCHIPPERSCODE = 'VUL_HIER_DE_SCHIPPERSCODE_IN';   // code die alle schippers krijgen
const BEHEERCODE    = 'VUL_HIER_DE_BEHEERCODE_IN';  // alleen voor de beheerder

const PAGINA_URL = 'https://rooster.spaarneveer.nl/';
const BEHEERDER_EMAIL = 'hnicolai@gmail.com';   // afzender/ontvanger van de mails (schippers in BCC)
const TAB_WIJZ = 'Wijzigingen';
const TAB_BER  = 'Mededelingen';

function sheet_(naam, kop) {
  const ss = SpreadsheetApp.openById('10Yq7jPnUFWJdhryzoRmuHbk5UqX-b92Ylvf4fbk-esg');  // Sheet 'Spaarneveer wijzigingen'
  let sh = ss.getSheetByName(naam);
  if (!sh) { sh = ss.insertSheet(naam); sh.appendRow(kop); sh.setFrozenRows(1); }
  return sh;
}
const schippersSheet_ = () => sheet_('Schippers', ['naam', 'email', 'mail (ja/nee)']);
const roosterSheet_ = () => sheet_('Rooster', ['datum', '1a', '1b', '2a', '2b', '3a', '3b', 'opmerking', 'tijden']);
const wijzSheet_ = () => sheet_(TAB_WIJZ, ['sleutel', 'naam', 'aangeboden', 'vorige', 'tijd', 'aan']);
const berSheet_  = () => sheet_(TAB_BER,  ['id', 'tekst', 'tijd']);
const passSheet_ = () => sheet_('Passagiers', ['dienst', 'aantal', 'ingevuld door', 'tijd']);

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function lees_() {
  const wijz = {};
  wijzSheet_().getDataRange().getValues().slice(1).forEach(r => {
    if (r[0]) wijz[String(r[0])] = { naam: String(r[1] || ''), aangeboden: r[2] === true || r[2] === 'TRUE', vorige: String(r[3] || ''), ts: Number(r[4]) || 0, aan: String(r[5] || '') };
  });
  const berichten = berSheet_().getDataRange().getValues().slice(1)
    .filter(r => r[0]).map(r => ({ id: String(r[0]), text: String(r[1]), ts: Number(r[2]) || 0 }));
  const rooster = {};
  const tz = Session.getScriptTimeZone();
  roosterSheet_().getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    const ds = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]).replace(/^'/, '');
    rooster[ds] = { p: r.slice(1, 7).map(x => String(x || '')), opm: String(r[7] || ''), tijden: String(r[8] || '') };
  });
  const passagiers = {};
  passSheet_().getDataRange().getValues().slice(1).forEach(r => { if (r[0] !== '' && r[1] !== '') passagiers[String(r[0])] = Number(r[1]); });
  const namen = schippersSheet_().getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()).filter(Boolean);
  return { ok: true, wijzigingen: wijz, berichten, rooster, passagiers, namen };
}


const DAGEN_ = ['zondag','maandag','dinsdag','woensdag','donderdag','vrijdag','zaterdag'];
const MAANDEN_ = ['januari','februari','maart','april','mei','juni','juli','augustus','september','oktober','november','december'];
function dienstTekst_(key) {
  const [ds, pos] = key.split('_');
  const [y, m, d] = ds.split('-').map(Number);
  const dt = new Date(y, m - 1, d);
  const weekend = dt.getDay() === 0 || dt.getDay() === 6;
  const tijden = weekend ? ['9.00–12.00', '12.00–15.00', '15.00–18.00'] : ['7.30–11.00', '11.00–14.30', '14.30–18.00'];
  const n = Number(pos[0]);
  const afw = String(afwijkendeTijden_()[ds] || '').split(';')[n - 1];   // bv. "12.00-14.00"
  const mt = afw && afw.trim().match(/^(\d{1,2})[.:](\d{2})\s*[-–]\s*(\d{1,2})[.:](\d{2})$/);
  if (mt) tijden[n - 1] = Number(mt[1]) + '.' + mt[2] + '–' + Number(mt[3]) + '.' + mt[4];
  return DAGEN_[dt.getDay()] + ' ' + d + ' ' + MAANDEN_[m - 1] + ', dienst ' + n + ' (' + tijden[n - 1] + ')';
}
// Afwijkende diensttijden uit kolom I (tijden) van tab Rooster, één keer per uitvoering gelezen
let _afw = null;
function afwijkendeTijden_() {
  if (_afw) return _afw;
  _afw = {};
  try {
    const tz = Session.getScriptTimeZone();
    roosterSheet_().getDataRange().getValues().slice(1).forEach(r => {
      if (!r[0] || !r[8]) return;
      _afw[r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]).replace(/^'/, '')] = String(r[8]);
    });
  } catch (e) {}
  return _afw;
}
function adresVan_(naam) {
  const norm = v => String(v || '').trim().toLowerCase();
  const rijen = schippersSheet_().getDataRange().getValues().slice(1);
  const r = rijen.find(x => norm(x[0]) === norm(naam) && geldigAdres_(x[1]));
  if (!r) console.warn('Geen e-mailadres gevonden voor ' + naam + '. Namen in tab Schippers: ' + rijen.map(x => '[' + x[0] + '|' + (String(x[1] || '').includes('@') ? 'mail' : 'geen') + ']').join(' '));
  return r ? [String(r[1]).trim()] : [];
}
// Een ongeldig adres (bv. met een spatie) laat de hele mail mislukken: zulke adressen overslaan en melden.
const geldigAdres_ = a => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(a || '').trim());
function ontvangerRijen_(behalveNaam) {
  return schippersSheet_().getDataRange().getValues().slice(1)
    .filter(r => r[1] && String(r[1]).includes('@') && String(r[2] || 'ja').toLowerCase() !== 'nee' && String(r[0]) !== behalveNaam)
    .filter(r => geldigAdres_(r[1]) || (console.warn('Ongeldig e-mailadres overgeslagen voor ' + r[0] + ': ' + r[1]), false));
}
function mailOntvangers_(behalveNaam) {
  return ontvangerRijen_(behalveNaam).map(r => String(r[1]).trim());
}
function ontvangerNamen_(behalveNaam) {
  return ontvangerRijen_(behalveNaam).map(r => String(r[0]).trim());
}
// Eén collega: rechtstreeks Aan die collega (zichtbaar in Verzonden). Iedereen: Aan beheerder, schippers in BCC, met namenlijst onderaan.
function verstuur_(lijst, eenPersoon, behalveNaam, opts) {
  if (eenPersoon) {
    opts.to = lijst.join(',');
  } else {
    const namen = ontvangerNamen_(behalveNaam);
    opts.to = BEHEERDER_EMAIL;
    opts.bcc = lijst.join(',');
    opts.body += '\n\nVerstuurd aan ' + namen.length + ' schippers: ' + namen.join(', ');
  }
  MailApp.sendEmail(opts);
}
function stuurAanbodMail_(key, naam, aan, reden) {
  try {
    const lijst = aan ? adresVan_(aan) : mailOntvangers_(naam);
    if (!lijst.length) return 0;
    if (MailApp.getRemainingDailyQuota() < lijst.length) { console.warn('Mailquotum op, geen mail voor ' + key); return -1; }
    const wat = dienstTekst_(key);
    verstuur_(lijst, aan, naam, {
      subject: 'Spaarneveer: dienst ter overname – ' + wat,
      body: (aan ? 'Hoi ' + aan + ',\n\n' + naam + ' kan niet varen en vraagt of jij deze dienst wilt overnemen:\n\n' : naam + ' kan niet varen en biedt deze dienst ter overname aan:\n\n') + wat + '\n\n' +
            (reden ? 'Mededeling van ' + naam + ': ' + reden + '\n\n' : '') +
            'Kun jij? Tik op deze link en dan op Overnemen:\n' + PAGINA_URL + '#d-' + key + '\n\n' +
            '(Wie het eerst overneemt, vaart. Geen mail meer ontvangen? Laat het de beheerder weten.)',
      name: 'Spaarneveer schippersrooster'
    });
    return lijst.length;
  } catch (err) { console.error('Mail mislukt: ' + err); return -2; }
}
// Mail naar iedereen zodra een aangeboden dienst is overgenomen.
function stuurOvernameMail_(key, naam, vorigeNaam, alleen) {
  try {
    const lijst = alleen ? adresVan_(alleen) : mailOntvangers_(naam);
    if (!lijst.length) return;
    if (MailApp.getRemainingDailyQuota() < lijst.length) { console.warn('Mailquotum op, overnamemail blijft wachten: ' + key); return -1; }
    const wat = dienstTekst_(key);
    verstuur_(lijst, alleen, naam, {
      subject: 'Spaarneveer: dienst overgenomen – ' + wat,
      body: naam + ' heeft deze dienst overgenomen' + (vorigeNaam ? ' van ' + vorigeNaam : '') + ':\n\n' + wat + '\n\n' +
            'De dienst is niet meer beschikbaar; je hoeft niets te doen.\n' + PAGINA_URL + '#d-' + key + '\n\n' +
            '(Geen mail meer ontvangen? Laat het de beheerder weten.)',
      name: 'Spaarneveer schippersrooster'
    });
  } catch (err) { console.error('Overnamemail mislukt: ' + err); }
}
// ---- Wachtrij: aanbiedingen bundelen (elke 5 minuten één mail per aanbieder) ----
const wachtSheet_ = () => sheet_('Wachtrij', ['sleutel', 'naam', 'aan', 'tijd', 'reden']);
function inWachtrij_(key, naam, aan, reden) {
  wachtSheet_().appendRow([key, naam, aan || '', new Date(), reden || '']);
  const lijst = aan ? adresVan_(aan) : mailOntvangers_(naam);
  return lijst.length;
}
function uitWachtrij_(key) {
  const sh = wachtSheet_(); const v = sh.getDataRange().getValues();
  if (v.length < 2) return false;
  const rest = v.slice(1).filter(r => String(r[0]) !== key);
  if (rest.length === v.length - 1) return false;
  sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
  if (rest.length) sh.getRange(2, 1, rest.length, v[0].length).setValues(rest);
  return true;
}
// ---- Logboek van alle wijzigingen + dagelijks overzicht voor de beheerder ----
const logSheet_ = () => sheet_('Logboek', ['tijd', 'sleutel', 'wijziging']);
function log_(key, tekst) {
  try { logSheet_().appendRow([new Date(), key || '', tekst]); } catch (e) { console.error('Logboek mislukt: ' + e); }
}
// Naam uit het vaarrooster (tab Rooster) voor een dienst, bv. 2026-12-15_2b
function roosterNaam_(key) {
  try {
    const [ds, pos] = key.split('_');
    const kol = (Number(pos[0]) - 1) * 2 + (pos[1] === 'a' ? 0 : 1);
    const tz = Session.getScriptTimeZone();
    const r = roosterSheet_().getDataRange().getValues().slice(1).find(x => x[0] && (x[0] instanceof Date ? Utilities.formatDate(x[0], tz, 'yyyy-MM-dd') : String(x[0]).replace(/^'/, '')) === ds);
    return r ? String(r[1 + kol] || '') : '';
  } catch (e) { return ''; }
}
// Elke ochtend na 7.00 uur (eerste ronde van verwerkWachtrij) een overzicht van alle wijzigingen sinds het vorige overzicht.
function dagOverzicht_() {
  const props = PropertiesService.getScriptProperties();
  const tz = Session.getScriptTimeZone(), nu = new Date();
  const vandaag = Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  if (Number(Utilities.formatDate(nu, tz, 'H')) < 7 || props.getProperty('overzichtDatum') === vandaag) return;
  const vanaf = Number(props.getProperty('overzichtTot') || 0);
  const rijen = logSheet_().getDataRange().getValues().slice(1)
    .filter(r => r[0] instanceof Date && r[0].getTime() > vanaf && r[0].getTime() <= nu.getTime());
  if (rijen.length) {
    if (MailApp.getRemainingDailyQuota() < 1) return;   // volgende ronde opnieuw
    const regels = rijen.map(r => '- ' + Utilities.formatDate(r[0], tz, 'd-M HH:mm') + '  ' +
      (r[1] ? dienstTekst_(String(r[1])) + ' (' + String(r[1]).slice(-2) + '): ' : '') + r[2]).join('\n');
    MailApp.sendEmail({
      to: BEHEERDER_EMAIL,
      subject: 'Spaarneveer: dagoverzicht wijzigingen (' + rijen.length + ')',
      body: 'Wijzigingen in het schippersrooster sinds het vorige overzicht:\n\n' + regels +
            '\n\nRechtstreekse wijzigingen in de Sheet staan hier niet bij.\n' + PAGINA_URL,
      name: 'Spaarneveer schippersrooster'
    });
  }
  props.setProperty('overzichtTot', String(nu.getTime()));
  props.setProperty('overzichtDatum', vandaag);
}
function verwerkWachtrij() {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = wachtSheet_(); const v = sh.getDataRange().getValues();
    const ov = overnameSheet_().getDataRange().getValues();
    const heeftRij = rows => rows.slice(1).some(r => r[0]);
    try { dagOverzicht_(); } catch (e) { console.error('Dagoverzicht mislukt: ' + e); }
    if (!heeftRij(v) && !heeftRij(ov)) return;
    if (v.length > 1) sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
    const wijz = {};
    wijzSheet_().getDataRange().getValues().slice(1).forEach(r => { if (r[0]) wijz[String(r[0])] = { naam: String(r[1] || ''), aangeboden: r[2] === true || r[2] === 'TRUE' }; });
    const groepen = {};
    v.slice(1).forEach(r => {
      const key = String(r[0] || ''), naam = String(r[1] || ''), aan = String(r[2] || ''), reden = String(r[4] || '');
      const w = wijz[key];
      if (!key || !w || !w.aangeboden || w.naam !== naam) return;   // intussen ingetrokken of overgenomen
      const g = naam + '|' + aan;
      (groepen[g] = groepen[g] || { naam, aan, keys: [], redenen: {} });
      if (groepen[g].keys.indexOf(key) < 0) groepen[g].keys.push(key);
      if (reden) groepen[g].redenen[key] = reden;
    });
    Object.keys(groepen).forEach(g => {
      const gr = groepen[g];
      if (stuurAanbodBundel_(gr.naam, gr.aan, gr.keys.sort(), gr.redenen) === -1)   // mail-limiet: volgende ronde opnieuw proberen
        gr.keys.forEach(k => sh.appendRow([k, gr.naam, gr.aan, new Date(), gr.redenen[k] || '']));
    });
    verwerkOvernames_(wijz);
  } finally { lock.releaseLock(); }
}
// ---- Overnamemails bundelen (zelfde 5-minutenronde) ----
const overnameSheet_ = () => sheet_('Overnames', ['sleutel', 'naam', 'vorige', 'alleen', 'tijd']);
function inOvernameRij_(key, naam, vorigeNaam, alleen) {
  overnameSheet_().appendRow([key, naam, vorigeNaam || '', alleen || '', new Date()]);
}
function verwerkOvernames_(wijz) {
  const sh = overnameSheet_(); const v = sh.getDataRange().getValues();
  if (!v.slice(1).some(r => r[0])) return;
  sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
  const groepen = {};
  v.slice(1).forEach(r => {
    const key = String(r[0] || ''), naam = String(r[1] || ''), vorige = String(r[2] || ''), alleen = String(r[3] || '');
    const w = wijz[key];
    if (!key || !w || w.aangeboden || w.naam !== naam) return;   // intussen weer gewijzigd
    const g = naam + '|' + alleen;
    (groepen[g] = groepen[g] || { naam, alleen, items: [] });
    if (!groepen[g].items.some(x => x.key === key)) groepen[g].items.push({ key, vorige });
  });
  Object.keys(groepen).forEach(g => {
    const gr = groepen[g];
    if (stuurOvernameBundel_(gr.naam, gr.alleen, gr.items.sort((a, b) => a.key < b.key ? -1 : 1)) === -1)   // mail-limiet: volgende ronde opnieuw
      gr.items.forEach(x => sh.appendRow([x.key, gr.naam, x.vorige, gr.alleen, new Date()]));
  });
}
function stuurOvernameBundel_(naam, alleen, items) {
  if (items.length === 1) return stuurOvernameMail_(items[0].key, naam, items[0].vorige, alleen);
  try {
    const lijst = alleen ? adresVan_(alleen) : mailOntvangers_(naam);
    if (!lijst.length) return;
    if (MailApp.getRemainingDailyQuota() < lijst.length) { console.warn('Mailquotum op, overnamebundel blijft wachten: ' + naam); return -1; }
    const regels = items.map(x => '- ' + dienstTekst_(x.key) + (x.vorige ? ' (van ' + x.vorige + ')' : '')).join('\n');
    verstuur_(lijst, alleen, naam, {
      subject: 'Spaarneveer: ' + items.length + ' diensten overgenomen – ' + naam,
      body: naam + ' heeft deze diensten overgenomen:\n\n' + regels + '\n\n' +
            'Deze diensten zijn niet meer beschikbaar; je hoeft niets te doen.\n' + PAGINA_URL + '\n\n' +
            '(Geen mail meer ontvangen? Laat het de beheerder weten.)',
      name: 'Spaarneveer schippersrooster'
    });
  } catch (err) { console.error('Overnamebundel mislukt: ' + err); }
}
function stuurAanbodBundel_(naam, aan, keys, redenen) {
  redenen = redenen || {};
  if (keys.length === 1) return stuurAanbodMail_(keys[0], naam, aan, redenen[keys[0]]);
  try {
    const lijst = aan ? adresVan_(aan) : mailOntvangers_(naam);
    if (!lijst.length) return 0;
    if (MailApp.getRemainingDailyQuota() < lijst.length) { console.warn('Mailquotum op, geen bundelmail voor ' + naam); return -1; }
    const regels = keys.map(k => '- ' + dienstTekst_(k) + (redenen[k] ? '\n  Mededeling: ' + redenen[k] : '') + '\n  ' + PAGINA_URL + '#d-' + k).join('\n\n');
    verstuur_(lijst, aan, naam, {
      subject: 'Spaarneveer: ' + keys.length + ' diensten ter overname – ' + naam,
      body: (aan ? 'Hoi ' + aan + ',\n\n' + naam + ' kan niet varen en vraagt of jij deze diensten wilt overnemen:\n\n' : naam + ' kan niet varen en biedt deze diensten ter overname aan:\n\n') + regels + '\n\n' +
            'Kun jij er een of meer? Tik op de link en dan op Overnemen.\n\n' +
            '(Wie het eerst overneemt, vaart. Geen mail meer ontvangen? Laat het de beheerder weten.)',
      name: 'Spaarneveer schippersrooster'
    });
    return lijst.length;
  } catch (err) { console.error('Bundelmail mislukt: ' + err); return -2; }
}
// Eenmalig uitvoeren vanuit de editor: zet de 5-minuten-trigger voor de wachtrij aan.
function zetWachtrijTriggerAan() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'verwerkWachtrij').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('verwerkWachtrij').timeBased().everyMinutes(5).create();
}
// Eenmalig uitvoeren vanuit de editor om toestemming voor e-mail te geven.
function testMail() {
  MailApp.sendEmail(BEHEERDER_EMAIL, 'Spaarneveer: test e-mail', 'Het schippersrooster kan nu e-mails versturen.\n' + PAGINA_URL);
}

function doGet() {
  return json_(lees_());
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, fout: 'Ongeldig verzoek' }); }
  const beheer = req.code === BEHEERCODE;
  if (req.actie === 'check') return json_({ ok: req.code === SCHIPPERSCODE || beheer, beheer });
  if (req.code !== SCHIPPERSCODE && !beheer) return json_({ ok: false, fout: 'Onjuiste schipperscode' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (req.actie === 'zet' || req.actie === 'wis') {
      const key = String(req.sleutel || '');
      if (!/^\d{4}-\d{2}-\d{2}_[123][ab]$/.test(key)) return json_({ ok: false, fout: 'Ongeldige dienst' });
      const sh = wijzSheet_();
      const rows = sh.getDataRange().getValues();
      let idx = rows.findIndex((r, i) => i > 0 && String(r[0]) === key);
      // controle: is de dienst intussen door iemand anders veranderd?
      const huidig = idx > 0 ? String(rows[idx][1] || '') : null;
      if ('verwacht' in req && huidig !== req.verwacht) {
        return json_({ ok: false, fout: 'Deze dienst is net door iemand anders gewijzigd. Ververs de pagina.', ...lees_() });
      }
      let gemaild = null;
      const via = beheer ? ' (via beheer)' : '';
      if (req.actie === 'wis') {
        if (idx > 0) sh.deleteRow(idx + 1);
        const terug = roosterNaam_(key);
        log_(key, (huidig || '?') + ' verwijderd, terug naar rooster: ' + (terug || 'open plek') + via);
      } else {
        const naam = String(req.naam || '').slice(0, 40);
        const wasAangeboden = idx > 0 && (rows[idx][2] === true || rows[idx][2] === 'TRUE');
        const vorigAan = idx > 0 ? String(rows[idx][5] || '') : '';
        const aan = req.aangeboden ? String(req.aan || '').slice(0, 40) : '';
        const rij = [key, naam, !!req.aangeboden, String(req.vorige || '').slice(0, 40), Date.now(), aan];
        if (idx > 0) sh.getRange(idx + 1, 1, 1, 6).setValues([rij]); else sh.appendRow(rij);
        const stil = beheer && req.stil === true;   // beheerwijziging zonder e-mail
        if (!stil && req.aangeboden && !wasAangeboden) gemaild = inWachtrij_(key, naam, aan, String(req.reden || '').trim().slice(0, 300));
        const vorigeNaam = idx > 0 ? String(rows[idx][1] || '') : '';
        const nogInWachtrij = wasAangeboden && !req.aangeboden ? uitWachtrij_(key) : false;   // aanbod was nog niet gemaild
        if (!stil && !nogInWachtrij && wasAangeboden && !req.aangeboden && naam && naam !== vorigeNaam) inOvernameRij_(key, naam, vorigeNaam, vorigAan ? vorigeNaam : '');
        const was = idx > 0 ? vorigeNaam : roosterNaam_(key);
        const reden = String(req.reden || '').trim();
        let tekst;
        if (req.aangeboden && !wasAangeboden) tekst = naam + (aan ? ' vraagt ' + aan + ' de dienst over te nemen' : ' biedt de dienst aan iedereen aan') + (reden ? ' (mededeling: ' + reden + ')' : '');
        else if (wasAangeboden && !req.aangeboden && naam === vorigeNaam) tekst = naam + ' trekt het aanbod in';
        else if (wasAangeboden && !req.aangeboden) tekst = naam + ' neemt over van ' + vorigeNaam;
        else tekst = (naam || 'leeg') + ' ingevuld (was: ' + (was || 'open plek') + ')';
        log_(key, tekst + via + (stil ? ', zonder mail' : ''));
      }
      let mailLimiet = false;
      try { if (gemaild > 0 && MailApp.getRemainingDailyQuota() < gemaild) mailLimiet = true; } catch (e) {}
      return json_(Object.assign(lees_(), { gemaild, mailLimiet }));
    }
    if (req.actie === 'rooster' && beheer) {
      const dagen = req.dagen || {};
      const sh = roosterSheet_();
      sh.getRange('A:A').setNumberFormat('@');
      const rows = sh.getDataRange().getValues();
      const idx = {};
      rows.forEach((r, i) => { if (i > 0 && r[0]) idx[r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[0])] = i + 1; });
      const nieuw = [];
      Object.keys(dagen).sort().forEach(ds => {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(ds)) return;
        const d = dagen[ds] || {};
        const p = (Array.isArray(d.p) ? d.p : []).slice(0, 6).map(x => String(x || '').slice(0, 40));
        while (p.length < 6) p.push('');
        const rij = [ds].concat(p, [String(d.opm || '').slice(0, 80), String(d.tijden || '').slice(0, 80)]);
        if (!('tijden' in d) && idx[ds]) rij[8] = String(rows[idx[ds] - 1][8] || '');   // oude pagina: tijden laten staan
        if (idx[ds]) sh.getRange(idx[ds], 1, 1, 9).setValues([rij]); else nieuw.push(rij);
      });
      if (nieuw.length) sh.getRange(sh.getLastRow() + 1, 1, nieuw.length, 9).setValues(nieuw);
      if (!sh.getRange(1, 9).getValue()) sh.getRange(1, 9).setValue('tijden');
      const ds_ = Object.keys(dagen).sort();
      if (ds_.length) log_('', 'Rooster bijgewerkt via beheer: ' + ds_.length + ' dag(en), ' + ds_[0] + ' t/m ' + ds_[ds_.length - 1]);
      return json_(lees_());
    }
    if (req.actie === 'schippers' && beheer) {
      const sh = schippersSheet_();
      const bekend = sh.getDataRange().getValues().slice(1).map(r => String(r[0]));
      const nieuw = (req.namen || []).map(String).filter(n => n && bekend.indexOf(n) < 0).map(n => [n.slice(0, 40), '', 'ja']);
      if (nieuw.length) sh.getRange(sh.getLastRow() + 1, 1, nieuw.length, 3).setValues(nieuw);
      return json_({ ok: true, toegevoegd: nieuw.length });
    }
    if (req.actie === 'passagiers') {
      const key = String(req.sleutel || '');
      if (!/^\d{4}-\d{2}-\d{2}_[123]$/.test(key)) return json_({ ok: false, fout: 'Ongeldige dienst' });
      const v = String(req.aantal === undefined ? '' : req.aantal).trim();
      if (v !== '' && !/^\d{1,4}$/.test(v)) return json_({ ok: false, fout: 'Ongeldig aantal' });
      const sh = passSheet_();
      sh.getRange('A:A').setNumberFormat('@');
      const rows = sh.getDataRange().getValues();
      const idx = rows.findIndex((r, i) => i > 0 && String(r[0]) === key);
      if (v === '') { if (idx > 0) sh.deleteRow(idx + 1); }
      else {
        const rij = [key, Number(v), String(req.naam || '').slice(0, 40), new Date()];
        if (idx > 0) sh.getRange(idx + 1, 1, 1, 4).setValues([rij]); else sh.appendRow(rij);
      }
      return json_(lees_());
    }
    if (req.actie === 'hernoem' && beheer) {
      // naam van een schipper overal in de Sheet vervangen (Rooster, Wijzigingen, Schippers)
      const oud = String(req.oud || '').trim(), nieuw = String(req.nieuw || '').trim().slice(0, 40);
      if (!oud || !nieuw) return json_({ ok: false, fout: 'Oude en nieuwe naam nodig' });
      const aantal = {};
      [['Rooster', [1, 2, 3, 4, 5, 6]], [TAB_WIJZ, [1, 3, 5]], ['Schippers', [0]]].forEach(([tab, kol]) => {
        const sh = sheet_(tab, []); const v = sh.getDataRange().getValues(); let n = 0;
        for (let i = 1; i < v.length; i++) kol.forEach(k => { if (k < v[i].length && String(v[i][k]).trim() === oud) { sh.getRange(i + 1, k + 1).setValue(nieuw); n++; } });
        aantal[tab] = n;
      });
      log_('', 'Naam ' + oud + ' overal vervangen door ' + nieuw + ' (via beheer)');
      return json_(Object.assign(lees_(), { hernoemd: aantal }));
    }
    if (req.actie === 'verwijderschipper' && beheer) {
      // schipper uit tabblad Schippers halen (rooster blijft ongewijzigd)
      const naam = String(req.naam || '').trim(); if (!naam) return json_({ ok: false, fout: 'Naam nodig' });
      const sh = schippersSheet_(); const v = sh.getDataRange().getValues(); let n = 0;
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]).trim() === naam) { sh.deleteRow(i + 1); n++; }
      if (n) log_('', 'Schipper ' + naam + ' verwijderd uit tab Schippers (via beheer)');
      return json_(Object.assign(lees_(), { verwijderd: n }));
    }
    if (req.actie === 'bericht' && beheer) {
      const t = String(req.tekst || '').trim().slice(0, 2000);
      if (t) berSheet_().appendRow(['b' + Date.now(), t, Date.now()]);
      return json_(lees_());
    }
    if (req.actie === 'wisbericht' && beheer) {
      const sh = berSheet_(); const rows = sh.getDataRange().getValues();
      const idx = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(req.id));
      if (idx > 0) sh.deleteRow(idx + 1);
      return json_(lees_());
    }
    return json_({ ok: false, fout: 'Niet toegestaan' });
  } finally {
    lock.releaseLock();
  }
}
