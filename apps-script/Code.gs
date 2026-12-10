/**
 * RSVP-Backend für denia-und-dominik.de
 *
 * Einrichtung bzw. Update:
 * 1. Diesen Code komplett ins Apps Script des Sheets einfügen und speichern.
 * 2. Funktion „setup“ ausführen. Sie legt fehlende Tabs an und überführt bestehende Zeilen
 *    ins aktuelle Spaltenformat (nichts wird gelöscht). Mehrfaches Ausführen schadet nicht.
 * 3. Bereitstellen → Bereitstellungen verwalten → Web-App → Stift → Version: Neue Version.
 */

const CONFIG = {
  NOTIFY: ['denia.und.dominik@gmail.com'],   // Benachrichtigung bei jeder Antwort
  REPLY_TO: 'denia.und.dominik@gmail.com',   // Antworten der Gäste auf die Bestätigungsmail gehen hierhin
  SENDER_NAME: 'Denia & Dominik',
  SITE: 'https://denia-und-dominik.de'
};

/* ================= Struktur ================= */
// Reihenfolge = Reihenfolge der Tabs. Zuerst, was man am Handy braucht.
const SH = { UEBERSICHT: 'Übersicht', ERINNERN: 'Erinnern', KUCHEN: 'Kuchen', ALLE: 'Alle Gäste', GAESTE: 'Gästeliste',
  MANUELL: 'Manuell', ANTWORTEN: 'Antworten', PERSONEN: 'Personen' };

const HEAD = {};
HEAD[SH.UEBERSICHT] = ['Kennzahl', 'Wert'];
HEAD[SH.ERINNERN] = ['Erreichbar über', 'Einladung (Haushalt)', 'Eingeladene Personen', 'E-Mail', 'Telefon', 'Einlegeblatt (Abend)', 'Notiz'];
HEAD[SH.KUCHEN] = ['Kuchen', 'Von', 'Quelle', 'Telefon', 'E-Mail'];
HEAD[SH.ALLE] = ['Quelle', 'Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'E-Mail', 'Telefon', 'Notiz', 'Hinweis', 'Antwort-ID'];
HEAD[SH.GAESTE] = ['Einladung (Haushalt)', 'Eingeladene Personen', 'Einlegeblatt (Abend)', 'Nachname für Abgleich', 'E-Mail', 'Telefon',
  'Status (automatisch)', 'Zugesagte Personen', 'Status manuell', 'Notiz'];
HEAD[SH.MANUELL] = ['Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'E-Mail', 'Telefon', 'Notiz'];
HEAD[SH.ANTWORTEN] = ['Antwort-ID', 'Erstellt', 'Geändert', 'Status', 'Personen', 'Erwachsene', 'Kinder', 'Namen', 'Kuchen',
  'Welcher Kuchen', 'E-Mail', 'Telefon', 'Telefon prüfen', 'Nachricht', 'Daten (JSON)'];
HEAD[SH.PERSONEN] = ['Antwort-ID', 'Zeitpunkt', 'Status', 'Vorname', 'Nachname', 'Typ', 'Alter'];

// Automatisch erzeugt: Bearbeiten löst eine Warnung aus.
const GENERATED = [SH.UEBERSICHT, SH.ERINNERN, SH.KUCHEN, SH.ALLE, SH.ANTWORTEN, SH.PERSONEN];
const DUP = 'Mögliche Dublette';
const PHONE_CHECK = 'Telefon prüfen';

/* ================= Einrichtung und Umzug ================= */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = Object.keys(SH).map(k => SH[k]);
  names.forEach(n => migrate_(ss, n));

  const list = vals => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(false).build();
  const col = (n, h) => HEAD[n].indexOf(h) + 1;
  const colRange = (s, n, h) => s.getRange(2, col(n, h), Math.max(s.getMaxRows() - 1, 1), 1);

  const m = ss.getSheetByName(SH.MANUELL);
  colRange(m, SH.MANUELL, 'Status').setDataValidation(list(['Zusage', 'Absage']));
  colRange(m, SH.MANUELL, 'Typ').setDataValidation(list(['Erwachsen', 'Kind']));
  m.getRange('A1').setNote('Zu- und Absagen per Telefon, WhatsApp oder persönlich: eine Zeile pro Person. Kuchen, E-Mail und Telefon reichen bei einer Person pro Haushalt. Telefonnummern werden automatisch als +49 … geschrieben.');

  const g = ss.getSheetByName(SH.GAESTE);
  colRange(g, SH.GAESTE, 'Einlegeblatt (Abend)').setDataValidation(list(['ja', 'nein']));
  colRange(g, SH.GAESTE, 'Status manuell').setDataValidation(list(['Zugesagt', 'Abgesagt', 'Offen']));
  g.getRange('A1').setNote('Pro eingeladenem Haushalt eine Zeile. Antworten werden über Nachname, E-Mail oder Telefon zugeordnet. Passt der automatische Status nicht, „Status manuell“ setzen.');
  g.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Offen').setBackground('#FCE8E6')
      .setRanges([colRange(g, SH.GAESTE, 'Status (automatisch)')]).build()
  ]);
  // Telefon als Text, sonst verschluckt Sheets die führende 0
  colRange(g, SH.GAESTE, 'Telefon').setNumberFormat('@');
  colRange(m, SH.MANUELL, 'Telefon').setNumberFormat('@');

  const all = ss.getSheetByName(SH.ALLE);
  all.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextContains(DUP).setBackground('#FEF7E0')
      .setRanges([all.getRange(2, col(SH.ALLE, 'Hinweis'), Math.max(all.getMaxRows() - 1, 1), 1)]).build()
  ]);

  const a = ss.getSheetByName(SH.ANTWORTEN);
  a.hideColumns(col(SH.ANTWORTEN, 'Daten (JSON)'));

  ss.getSheets().forEach(s => {
    s.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => { if (p.getDescription() === 'RSVP') p.remove(); });
    s.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => { if (p.getDescription() === 'RSVP') p.remove(); });
  });
  GENERATED.forEach(n => ss.getSheetByName(n).protect().setDescription('RSVP').setWarningOnly(true));
  g.getRange(1, col(SH.GAESTE, 'Status (automatisch)'), g.getMaxRows(), 2).protect().setDescription('RSVP').setWarningOnly(true);

  names.forEach((n, i) => {
    const s = ss.getSheetByName(n);
    s.getRange(1, 1, 1, HEAD[n].length).setFontWeight('bold').setBackground('#F1F3F4');
    s.setFrozenRows(1);
    ss.setActiveSheet(s); ss.moveActiveSheet(i + 1);
  });
  ss.getSheets().forEach(s => { if (names.indexOf(s.getName()) < 0 && s.getLastRow() <= 1) ss.deleteSheet(s); });
  ss.setActiveSheet(ss.getSheetByName(SH.UEBERSICHT));
  refresh_();
}

/* Überführt eine bestehende Tabelle ins aktuelle Spaltenformat: Spalten werden über ihre Überschrift
   zugeordnet, alte Spalten umbenannt oder aufgeteilt, nichts geht verloren. */
function migrate_(ss, name) {
  let s = ss.getSheetByName(name);
  if (!s) s = ss.insertSheet(name);
  const head = HEAD[name];
  if (GENERATED.indexOf(name) >= 0 && name !== SH.ANTWORTEN && name !== SH.PERSONEN) {
    s.clearContents();
    s.getRange(1, 1, 1, head.length).setValues([head]);
    return;
  }
  const objs = readObjs_(s, name === SH.GAESTE);   // Gästeliste: Zeilenpositionen behalten
  objs.forEach(o => upgradeRow_(name, o));
  s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).clearDataValidations();
  s.clearContents();
  s.getRange(1, 1, 1, head.length).setValues([head]);
  if (objs.length) s.getRange(2, 1, objs.length, head.length).setValues(objs.map(o => head.map(h => cell_(o[h]))));
}

function upgradeRow_(name, o) {
  // Alte gemeinsame Spalte „Kontakt“ aufteilen
  if (o['Kontakt'] !== undefined && o['Kontakt'] !== '') {
    const k = String(o['Kontakt']);
    const m = k.match(/[^\s\/;,]+@[^\s\/;,]+/);
    const rest = (m ? k.replace(m[0], '') : k).replace(/^[\s\/;,]+|[\s\/;,]+$/g, '');
    if (m && !o['E-Mail']) o['E-Mail'] = m[0];
    if (rest && !o['Telefon']) o['Telefon'] = rest;
  }
  if (o['E-Mail'] !== undefined) o['E-Mail'] = normEmail_(o['E-Mail']);
  if (o['Telefon'] !== undefined && o['Telefon'] !== '') {
    const p = normPhone_(o['Telefon']);
    o['Telefon'] = p.value;
    if (name === SH.ANTWORTEN) o['Telefon prüfen'] = p.ok ? '' : 'ja';
  }
  if (name === SH.ANTWORTEN && o['Daten (JSON)']) {
    try {
      const d = JSON.parse(o['Daten (JSON)']);
      d.email = o['E-Mail'] || ''; d.phone = o['Telefon'] || '';
      o['Daten (JSON)'] = JSON.stringify(d);
    } catch (e) { /* unverändert lassen */ }
  }
}

/* ================= Web-App ================= */

function doGet(e) {
  const id = e && e.parameter && e.parameter.id;
  if (!id) return json_({ ok: true });
  const a = SpreadsheetApp.getActive().getSheetByName(SH.ANTWORTEN);
  const o = readObjs_(a).filter(x => x['Antwort-ID'] === id)[0];
  if (!o) return json_({ ok: false, error: 'not-found' });
  return json_({ ok: true, data: JSON.parse(o['Daten (JSON)']) });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad-request' }); }
  if (d.website) return json_({ ok: true, id: 'x' }); // Spam-Falle

  const err = check_(d);
  if (err) return json_({ ok: false, error: err });
  const clean = sanitize_(d);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, isUpdate = false;
  try {
    const ss = SpreadsheetApp.getActive();
    const a = ss.getSheetByName(SH.ANTWORTEN);
    const p = ss.getSheetByName(SH.PERSONEN);
    const now = Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy HH:mm');

    const answers = readObjs_(a, true);              // leere Zeilen mitzählen, damit die Zeilennummer stimmt
    let idx = -1;
    if (d.id) {
      idx = answers.findIndex(x => x['Antwort-ID'] === d.id);
      if (idx < 0) return json_({ ok: false, error: 'not-found' });
      id = d.id; isUpdate = true;
    } else {
      id = newId_();
    }

    const yes = clean.attending === 'yes';
    const adults = clean.persons.filter(x => x.kind === 'adult').length;
    const o = {
      'Antwort-ID': id, 'Erstellt': isUpdate ? answers[idx]['Erstellt'] : now, 'Geändert': isUpdate ? now : '',
      'Status': yes ? 'Zusage' : 'Absage', 'Personen': clean.persons.length, 'Erwachsene': adults,
      'Kinder': clean.persons.length - adults,
      'Namen': yes ? clean.persons.map(x => x.first + ' ' + x.last).join(', ') : clean.absName,
      'Kuchen': clean.cake ? 'ja' : 'nein', 'Welcher Kuchen': clean.cakeKind, 'E-Mail': clean.email, 'Telefon': clean.phone,
      'Telefon prüfen': clean.phoneOk ? '' : 'ja', 'Nachricht': clean.message, 'Daten (JSON)': JSON.stringify(publicData_(clean))
    };
    const rowVals = HEAD[SH.ANTWORTEN].map(h => cell_(o[h]));
    if (idx >= 0) a.getRange(idx + 2, 1, 1, rowVals.length).setValues([rowVals]);
    else a.getRange(a.getLastRow() + 1, 1, 1, rowVals.length).setValues([rowVals]);

    // Personen dieser Antwort ersetzen
    const pv = p.getDataRange().getValues();
    for (let i = pv.length - 1; i >= 1; i--) if (pv[i][0] === id) p.deleteRow(i + 1);
    let add;
    if (yes) {
      add = clean.persons.map(x => [id, now, 'Zusage', x.first, x.last, x.kind === 'child' ? 'Kind' : 'Erwachsen', x.kind === 'child' ? x.age : '']);
    } else {
      add = [[id, now, 'Absage', clean.absName, lastName_(clean.absName), '', '']];
    }
    p.getRange(p.getLastRow() + 1, 1, add.length, add[0].length).setValues(add.map(r => r.map(cell_)));
    refresh_();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try { notifyCouple_(clean, id, isUpdate); } catch (err) { console.error(err); }
  try { if (clean.email) confirmGuest_(clean, id, isUpdate); } catch (err) { console.error(err); }
  return json_({ ok: true, id: id });
}

/* ================= Menü und Bearbeitungen von Hand ================= */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('RSVP').addItem('Neu berechnen', 'neuBerechnen').addToUi();
}
function neuBerechnen() { refresh_(); }

function onEdit(e) {
  if (!e || !e.range) return;
  const s = e.range.getSheet();
  const name = s.getName();
  if (name === SH.MANUELL || name === SH.GAESTE) {
    // Telefonnummern und E-Mails direkt beim Eintippen vereinheitlichen
    const head = HEAD[name];
    const pc = head.indexOf('Telefon') + 1, ec = head.indexOf('E-Mail') + 1;
    if (e.range.getNumRows() === 1 && e.range.getNumColumns() === 1 && e.range.getRow() > 1) {
      if (e.range.getColumn() === pc && e.range.getValue() !== '') {
        const p = normPhone_(e.range.getValue());
        if (p.value !== e.range.getValue()) e.range.setValue(p.value);   // Spalte ist als Text formatiert
      }
      if (e.range.getColumn() === ec && e.range.getValue() !== '') {
        const v = normEmail_(e.range.getValue());
        if (v !== e.range.getValue()) e.range.setValue(v);
      }
    }
  }
  if (name === SH.MANUELL || name === SH.GAESTE || name === SH.ANTWORTEN || name === SH.PERSONEN) refresh_();
}

/* ================= Berechnung ================= */

const SUMMARY = ['Zugesagte Personen', 'davon Erwachsene', 'davon Kinder', 'davon auch abends (laut Gästeliste)',
  'Absagen (Antworten und Einträge)', 'Kuchen zugesagt', 'Einladungen ohne Antwort', 'davon per E-Mail erreichbar',
  'davon nur per Telefon', 'davon ohne Kontakt', 'Mögliche Dubletten (Zeilen)', 'Antworten ohne Haushalt in der Gästeliste', 'Telefonnummern zu prüfen',
  'Personen per Formular', 'Personen von Hand eingetragen', 'Zuletzt berechnet'];

/* Rechnet alles neu und schreibt die erzeugten Tabs. Gibt die Kennzahlen als Objekt zurück. */
function refresh_() {
  const ss = SpreadsheetApp.getActive();
  const norm = v => String(v == null ? '' : v).toLowerCase().replace(/\s+/g, ' ').trim();

  const answers = readObjs_(ss.getSheetByName(SH.ANTWORTEN));
  const byId = {};
  answers.forEach(x => { byId[x['Antwort-ID']] = x; });
  const persons = readObjs_(ss.getSheetByName(SH.PERSONEN));
  const manual = readObjs_(ss.getSheetByName(SH.MANUELL));

  // ---- Alle Gäste: eine Zeile pro Person; Kontakt und Kuchen kommen aus der Antwort (Haushalt)
  const firstOfAnswer = {};
  const all = [];
  persons.forEach(p => {
    const a = byId[p['Antwort-ID']] || {};
    const first = !firstOfAnswer[p['Antwort-ID']];
    firstOfAnswer[p['Antwort-ID']] = true;
    all.push({ Quelle: 'Formular', Status: p['Status'], Vorname: p['Vorname'], Nachname: p['Nachname'], Typ: p['Typ'],
      Alter: p['Alter'], Kuchen: first && a['Kuchen'] === 'ja' ? (a['Welcher Kuchen'] || 'ja') : '',
      'E-Mail': a['E-Mail'] || '', Telefon: a['Telefon'] || '', Notiz: first ? (a['Nachricht'] || '') : '',
      phoneBad: a['Telefon prüfen'] === 'ja', key: p['Antwort-ID'], 'Antwort-ID': p['Antwort-ID'] });
  });
  // Manuell: E-Mail/Telefon gelten auch für die folgenden Zeilen mit gleichem Nachnamen (ein Haushalt)
  let prev = null;
  manual.forEach(m => {
    if (prev && norm(prev['Nachname']) === norm(m['Nachname']) && !m['E-Mail'] && !m['Telefon']) {
      m._mail = prev._mail; m._tel = prev._tel;
    } else { m._mail = m['E-Mail']; m._tel = m['Telefon']; }
    prev = m;
  });
  manual.forEach((m, i) => {
    const ph = m._tel ? normPhone_(m._tel) : { value: '', ok: true };
    all.push({ Quelle: 'Von Hand', Status: m['Status'], Vorname: m['Vorname'], Nachname: m['Nachname'], Typ: m['Typ'],
      Alter: m['Alter'], Kuchen: norm(m['Kuchen']) === 'nein' ? '' : m['Kuchen'], 'E-Mail': normEmail_(m._mail),
      Telefon: ph.value, Notiz: m['Notiz'], phoneBad: !ph.ok, key: 'manuell-' + i, 'Antwort-ID': '' });
  });

  const groups = {};
  const nameKey = r => norm(r.Vorname) + '|' + norm(r.Nachname);
  all.forEach(r => { if (nameKey(r) !== '|') (groups[nameKey(r)] = groups[nameKey(r)] || new Set()).add(r.key); });
  all.forEach(r => {
    const h = [];
    if (groups[nameKey(r)] && groups[nameKey(r)].size > 1) h.push(DUP);
    if (r.phoneBad) h.push(PHONE_CHECK);
    r.Hinweis = h.join(', ');
  });
  all.sort((x, y) => norm(x.Nachname).localeCompare(norm(y.Nachname), 'de') || norm(x.Vorname).localeCompare(norm(y.Vorname), 'de'));

  // ---- Gästeliste: Zuordnung über Nachname, E-Mail oder Telefon
  const g = ss.getSheetByName(SH.GAESTE);
  const guests = readObjs_(g, true);
  const yesAll = all.filter(r => r.Status === 'Zusage');
  let evening = 0;
  const open = [];
  const inputFilled = h => ['Einladung (Haushalt)', 'Eingeladene Personen', 'Nachname für Abgleich', 'E-Mail', 'Telefon']
    .some(c => String(h[c] == null ? '' : h[c]).trim() !== '');
  // Jede Person wird höchstens einem Haushalt zugeordnet: zuerst über E-Mail/Telefon, sonst über den Namen
  // (Nachname eindeutig in der Gästeliste, oder Nachname + Vorname steht bei „Eingeladene Personen“).
  const H = guests.map((h, idx) => ({ idx, h, filled: inputFilled(h), mail: normEmail_(h['E-Mail']),
    tel: h['Telefon'] ? normPhone_(h['Telefon']).value : '', last: norm(h['Nachname für Abgleich']),
    invited: String(h['Eingeladene Personen'] || '').split(/[,;&+]|\bund\b/).map(norm).filter(String), persons: [] })).filter(x => x.filled);
  const lastCount = {};
  H.forEach(x => { if (x.last) lastCount[x.last] = (lastCount[x.last] || 0) + 1; });
  all.forEach(r => {
    let cand = H.filter(x => (x.mail && r['E-Mail'] === x.mail) || (x.tel && r.Telefon === x.tel));
    if (cand.length !== 1) {
      const ln = norm(r.Nachname), fn = norm(r.Vorname);
      cand = H.filter(x => x.last === ln && (lastCount[ln] === 1 || x.invited.indexOf(fn) >= 0));
    }
    if (cand.length === 1) cand[0].persons.push(r); else r.unassigned = true;
  });
  const statusOut = guests.map(() => ['', '']);
  H.forEach(x => {
    const h = x.h, mine = x.persons;
    const yesN = mine.filter(r => r.Status === 'Zusage').length;
    const auto = yesN > 0 ? 'Zugesagt' : (mine.some(r => r.Status === 'Absage') ? 'Abgesagt' : 'Offen');
    const final = h['Status manuell'] || auto;
    if (final === 'Zugesagt' && norm(h['Einlegeblatt (Abend)']) === 'ja') evening += yesN;
    if (final === 'Offen') {
      const via = x.mail ? 'E-Mail' : (x.tel ? 'nur Telefon' : 'kein Kontakt');
      open.push({ 'Erreichbar über': via, 'Einladung (Haushalt)': h['Einladung (Haushalt)'], 'Eingeladene Personen': h['Eingeladene Personen'],
        'E-Mail': x.mail, Telefon: x.tel, 'Einlegeblatt (Abend)': h['Einlegeblatt (Abend)'], Notiz: h['Notiz'] });
    }
    statusOut[x.idx] = [auto, mine.length ? yesN : ''];
  });
  if (statusOut.length) g.getRange(2, HEAD[SH.GAESTE].indexOf('Status (automatisch)') + 1, statusOut.length, 2).setValues(statusOut);
  if (H.length) all.forEach(r => { if (r.unassigned) r.Hinweis = (r.Hinweis ? r.Hinweis + ', ' : '') + 'Kein Haushalt in der Gästeliste'; });
  writeObjs_(ss.getSheetByName(SH.ALLE), HEAD[SH.ALLE], all);

  // ---- Erinnern
  const order = { 'E-Mail': 0, 'nur Telefon': 1, 'kein Kontakt': 2 };
  open.sort((x, y) => order[x['Erreichbar über']] - order[y['Erreichbar über']] ||
    norm(x['Einladung (Haushalt)']).localeCompare(norm(y['Einladung (Haushalt)']), 'de'));
  writeObjs_(ss.getSheetByName(SH.ERINNERN), HEAD[SH.ERINNERN], open);

  // ---- Kuchen
  const cakes = [];
  answers.filter(a => a['Status'] === 'Zusage' && a['Kuchen'] === 'ja').forEach(a => cakes.push({
    Kuchen: a['Welcher Kuchen'] || '(noch offen)', Von: a['Namen'], Quelle: 'Formular', Telefon: a['Telefon'], 'E-Mail': a['E-Mail'] }));
  all.filter(r => r.Quelle === 'Von Hand' && r.Status === 'Zusage' && String(r.Kuchen).trim()).forEach(r => cakes.push({
    Kuchen: r.Kuchen, Von: (r.Vorname + ' ' + r.Nachname).trim(), Quelle: 'Von Hand', Telefon: r.Telefon, 'E-Mail': r['E-Mail'] }));
  cakes.sort((x, y) => norm(x.Kuchen).localeCompare(norm(y.Kuchen), 'de'));
  writeObjs_(ss.getSheetByName(SH.KUCHEN), HEAD[SH.KUCHEN], cakes);

  // ---- Übersicht
  const kids = yesAll.filter(r => r.Typ === 'Kind').length;
  const k = {
    'Zugesagte Personen': yesAll.length,
    'davon Erwachsene': yesAll.length - kids,
    'davon Kinder': kids,
    'davon auch abends (laut Gästeliste)': guests.some(inputFilled) ? evening : 'Gästeliste noch leer',
    'Absagen (Antworten und Einträge)': answers.filter(a => a['Status'] === 'Absage').length + manual.filter(m => m['Status'] === 'Absage').length,
    'Kuchen zugesagt': cakes.length,
    'Einladungen ohne Antwort': open.length,
    'davon per E-Mail erreichbar': open.filter(o => o['Erreichbar über'] === 'E-Mail').length,
    'davon nur per Telefon': open.filter(o => o['Erreichbar über'] === 'nur Telefon').length,
    'davon ohne Kontakt': open.filter(o => o['Erreichbar über'] === 'kein Kontakt').length,
    'Mögliche Dubletten (Zeilen)': all.filter(r => r.Hinweis.indexOf(DUP) >= 0).length,
    'Antworten ohne Haushalt in der Gästeliste': H.length ? all.filter(r => r.unassigned).length : 'Gästeliste noch leer',
    'Telefonnummern zu prüfen': all.filter(r => r.Hinweis.indexOf(PHONE_CHECK) >= 0).length,
    'Personen per Formular': all.filter(r => r.Quelle === 'Formular').length,
    'Personen von Hand eingetragen': all.filter(r => r.Quelle === 'Von Hand').length,
    'Zuletzt berechnet': Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy HH:mm')
  };
  writeObjs_(ss.getSheetByName(SH.UEBERSICHT), HEAD[SH.UEBERSICHT], SUMMARY.map(l => ({ Kennzahl: l, Wert: k[l] })));
  return k;
}

/* ================= Tabellen-Hilfen ================= */

/* Liest eine Tabelle als Objekte, Schlüssel = Überschrift. withEmpty: leere Zeilen behalten (für die Gästeliste). */
function readObjs_(s, withEmpty) {
  if (!s || s.getLastRow() < 2) return [];
  const lastCol = Math.max(s.getLastColumn(), 1);
  const v = s.getRange(1, 1, s.getLastRow(), lastCol).getValues();
  const head = v[0].map(h => String(h).trim());
  const out = [];
  v.slice(1).forEach(r => {
    const filled = r.some(c => c !== '' && c !== null);
    if (!filled && !withEmpty) return;
    const o = { _filled: filled };
    head.forEach((h, i) => { if (h) o[h] = r[i]; });
    out.push(o);
  });
  return out;
}

function writeObjs_(s, head, objs) {
  if (!s) return;
  if (s.getLastRow() >= 2) s.getRange(2, 1, s.getLastRow() - 1, Math.max(s.getLastColumn(), head.length)).clearContent();
  if (objs.length) s.getRange(2, 1, objs.length, head.length).setValues(objs.map(o => head.map(h => cell_(o[h]))));
}

/* Eingaben nie als Formel speichern: führende = + - @ bekommen ein Apostroph (bleibt unsichtbar). */
function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v !== 'string') return v;
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

/* ================= Prüfen und Vereinheitlichen ================= */

function check_(d) {
  if (d.attending !== 'yes' && d.attending !== 'no') return 'attending';
  if (d.attending === 'yes') {
    if (!Array.isArray(d.persons) || !d.persons.length || d.persons.length > 20) return 'persons';
    for (const x of d.persons) if (!str_(x.first) || !str_(x.last)) return 'name';
    if (!str_(d.email) && !str_(d.phone)) return 'contact';
  } else if (!str_(d.absName)) return 'name';
  return null;
}

function sanitize_(d) {
  const yes = d.attending === 'yes';
  const ph = str_(d.phone, 50) ? normPhone_(str_(d.phone, 50)) : { value: '', ok: true };
  return {
    attending: yes ? 'yes' : 'no',
    persons: yes ? d.persons.slice(0, 20).map(x => ({
      first: str_(x.first, 80), last: str_(x.last, 80),
      kind: x.kind === 'child' ? 'child' : 'adult',
      age: x.kind === 'child' ? Math.max(0, Math.min(17, parseInt(x.age, 10) || 0)) : ''
    })) : [],
    cake: yes && !!d.cake,
    cakeKind: yes && d.cake ? str_(d.cakeKind, 120) : '',
    absName: yes ? '' : str_(d.absName, 200),
    email: normEmail_(str_(d.email, 200)),
    phone: ph.value,
    phoneOk: ph.ok,
    message: str_(d.message, 2000)
  };
}

/* Was das Formular beim erneuten Öffnen wieder anzeigt */
function publicData_(c) {
  return { attending: c.attending, persons: c.persons, cake: c.cake, cakeKind: c.cakeKind, absName: c.absName,
    email: c.email, phone: c.phone, message: c.message };
}

function normEmail_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

/* Deutsche Telefonnummern einheitlich als „+49 …“. ok=false: nicht eindeutig, Original bleibt stehen. */
function normPhone_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return { value: '', ok: true };
  let d = s.replace(/\(0\)/g, '').replace(/[\s\-\/().]/g, '');
  if (/[^+\d]/.test(d) || d.lastIndexOf('+') > 0) return { value: s, ok: false };
  if (d.indexOf('00') === 0) d = '+' + d.slice(2);
  else if (d[0] === '0') d = '+49' + d.slice(1);
  else if (d[0] !== '+') return { value: s, ok: false };          // ohne Vorwahl/Ländercode: nicht eindeutig
  const digits = d.slice(1);
  if (digits.length < 8 || digits.length > 15) return { value: s, ok: false };
  if (digits.indexOf('49') === 0) {
    const rest = digits.slice(2);
    if (rest[0] === '0' || rest.length < 6) return { value: s, ok: false };
    return { value: '+49 ' + rest, ok: true };
  }
  return { value: '+' + digits, ok: true };                         // Ausland: nur bereinigt
}

function lastName_(s) { const p = String(s).trim().split(/\s+/); return p[p.length - 1]; }
function str_(v, max) { return String(v == null ? '' : v).trim().slice(0, max || 500); }
function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ================= Mails ================= */

function totals_() {
  const k = refresh_();
  return k['Zugesagte Personen'] + ' Personen zugesagt (' + k['davon Erwachsene'] + ' Erwachsene, ' + k['davon Kinder'] + ' Kinder) · ' +
    k['Absagen (Antworten und Einträge)'] + ' Absagen · ' + k['Kuchen zugesagt'] + ' Kuchen';
}

function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function ageText_(a) { return a === 0 ? 'unter 1 Jahr' : a + (a === 1 ? ' Jahr' : ' Jahre'); }
function personLine_(x) { return esc_(x.first + ' ' + x.last) + (x.kind === 'child' ? ' · Kind, ' + ageText_(x.age) : ''); }


function wrap_(inner, bg) {
  return '<div style="background:#EFE9E6;padding:24px 12px;font-family:Helvetica,Arial,sans-serif;color:#2B2220">' +
    '<div style="max-width:560px;margin:0 auto;background:' + (bg || '#FFF4EF') + ';border-radius:10px;padding:32px 28px;font-size:16px;line-height:1.5">' +
    inner + '</div></div>';
}
const H1 = 'font-family:Georgia,serif;font-weight:bold;font-size:28px;line-height:1.2;color:#D8261D;margin:0 0 16px';
const BTN = 'display:block;text-align:center;background:#C8231A;color:#ffffff;text-decoration:none;font-weight:bold;font-size:17px;padding:15px;border-radius:12px;margin:8px 0 20px';

function confirmGuest_(d, id, isUpdate) {
  const yes = d.attending === 'yes';
  const link = CONFIG.SITE + '/rsvp?id=' + id;
  const first = yes ? d.persons[0].first : d.absName.split(/\s+/)[0];
  let body = '<h1 style="' + H1 + '">' + (yes ? 'Danke, ' + esc_(first) + '!' : 'Danke fürs Bescheidgeben') + '</h1>';
  if (yes) {
    body += '<p style="margin:0 0 16px">' + (isUpdate ? 'Eure Änderungen sind bei uns angekommen.' : 'Wir haben eure Antwort bekommen und freuen uns riesig, dass ihr dabei seid.') + '</p>' +
      '<div style="background:#ffffff;border:1px solid #EBD8CF;border-radius:12px;padding:14px 18px;margin:0 0 16px;font-size:15px">' +
      '<div style="font-weight:bold;color:#8A1710;margin-bottom:6px">Eure Angaben</div>' +
      d.persons.map(x => '<div>' + personLine_(x) + '</div>').join('') +
      '<div>Kuchen: ' + (d.cake ? esc_(d.cakeKind || 'ja') : 'nein') + '</div></div>' +
      '<p style="margin:0 0 16px;font-size:15px"><b>Samstag, 29. Mai 2027</b><br>Einlass 10:30 Uhr, Beginn 11:00 Uhr<br>K3 Kirche Schwelm, Sedanstraße 12, 58332 Schwelm</p>' +
      '<p style="margin:0">Etwas hat sich geändert? Über diesen Link könnt ihr eure Angaben jederzeit anpassen:</p>' +
      '<a href="' + link + '" style="' + BTN + '">Angaben ändern</a>';
  } else {
    body += '<p style="margin:0 0 16px">Schade, dass ihr nicht dabei sein könnt – wir werden an euch denken.</p>' +
      '<p style="margin:0">Falls sich doch noch etwas ändert, könnt ihr über diesen Link jederzeit nachträglich zusagen:</p>' +
      '<a href="' + link + '" style="' + BTN + '">Doch zusagen</a>';
  }
  body += '<p style="margin:0 0 12px;font-size:14px;color:#5A4A45">Lieber telefonisch? Denia +49 172 6743037 · Dominik +49 1520 6423680</p>' +
    '<p style="margin:0">Liebe Grüße<br>Denia &amp; Dominik</p>';
  MailApp.sendEmail({
    to: d.email,
    subject: yes ? (isUpdate ? 'Eure geänderte Zusage zur Hochzeit von Denia & Dominik' : 'Eure Zusage zur Hochzeit von Denia & Dominik') : 'Eure Rückmeldung zur Hochzeit von Denia & Dominik',
    htmlBody: wrap_(body),
    name: CONFIG.SENDER_NAME,
    replyTo: CONFIG.REPLY_TO
  });
}

function notifyCouple_(d, id, isUpdate) {
  const yes = d.attending === 'yes';
  const names = yes ? d.persons.map(x => x.first + ' ' + x.last) : [d.absName];
  const kind = (isUpdate ? 'Geändert – ' : '') + (yes ? 'Zusage' : 'Absage');
  const subject = kind + ': ' + (yes ? shortNames_(d.persons) : d.absName);
  const tag = yes ? '<span style="background:#DDF0E2;color:#1E5B30;font-weight:bold;font-size:12px;padding:3px 9px;border-radius:99px">' + kind.toUpperCase() + '</span>'
    : '<span style="background:#FCE3DE;color:#8A1710;font-weight:bold;font-size:12px;padding:3px 9px;border-radius:99px">' + kind.toUpperCase() + '</span>';
  const nameHtml = yes
    ? d.persons.map(x => '<div style="font-family:Georgia,serif;font-weight:bold;font-size:26px;line-height:1.25;color:#D8261D">' + esc_(x.first + ' ' + x.last) +
      (x.kind === 'child' ? ' <span style="font-family:Helvetica,Arial,sans-serif;font-weight:normal;font-size:16px;color:#5A4A45">(Kind, ' + ageText_(x.age) + ')</span>' : '') + '</div>').join('')
    : '<div style="font-family:Georgia,serif;font-weight:bold;font-size:26px;line-height:1.25;color:#D8261D">' + esc_(d.absName) + '</div>';
  const cell = (l, v) => '<td style="background:#FFF4EF;border-radius:8px;padding:10px 12px;width:50%;vertical-align:top"><div style="font-size:12px;color:#5A4A45">' + l + '</div><div style="font-weight:bold;font-size:15px">' + v + '</div></td>';
  let body = '<div style="margin-bottom:10px">' + tag + '</div>' + nameHtml +
    '<table role="presentation" cellspacing="8" style="width:100%;margin:14px -8px 6px;border-collapse:separate">';
  if (yes) {
    const kids = d.persons.filter(x => x.kind === 'child').length;
    body += '<tr>' + cell('Kuchen', d.cake ? esc_(d.cakeKind || 'ja') : '–') + cell('Personen', (d.persons.length - kids) + ' Erwachsene, ' + kids + ' Kinder') + '</tr>';
  }
  body += '<tr>' + cell('E-Mail', esc_(d.email || '–')) + cell('Telefon', esc_(d.phone || '–')) + '</tr></table>';
  if (d.message) body += '<div style="font-size:12px;color:#5A4A45;margin-top:6px">Nachricht</div><div style="font-style:italic;margin-bottom:12px">„' + esc_(d.message).replace(/\n/g, '<br>') + '“</div>';
  body += '<div style="border-top:1px solid #EBD8CF;padding-top:12px;margin-top:8px;font-size:14px;color:#5A4A45">Stand gesamt: ' + totals_() + '</div>' +
    '<a href="' + SpreadsheetApp.getActive().getUrl() + '" style="display:block;text-align:center;background:#2B2220;color:#ffffff;text-decoration:none;font-weight:bold;padding:13px;border-radius:10px;margin-top:16px">Google Sheet öffnen</a>';
  MailApp.sendEmail({
    to: CONFIG.NOTIFY.join(','),
    subject: subject,
    htmlBody: wrap_(body, '#ffffff'),
    name: 'RSVP-Formular',
    replyTo: d.email || CONFIG.REPLY_TO
  });
}

function shortNames_(persons) {
  const byLast = {};
  persons.forEach(x => (byLast[x.last] = byLast[x.last] || []).push(x.first));
  return Object.keys(byLast).map(l => {
    const f = byLast[l];
    return (f.length > 1 ? f.slice(0, -1).join(', ') + ' & ' + f[f.length - 1] : f[0]) + ' ' + l;
  }).join(', ');
}
