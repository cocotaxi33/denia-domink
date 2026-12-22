/**
 * RSVP-Backend für denia-und-dominik.de
 *
 * Einrichtung bzw. Update:
 * 1. Diesen Code komplett ins Apps Script des Sheets einfügen und speichern.
 * 2. Funktion „setup“ ausführen. Sie legt fehlende Tabs an und überführt bestehende Zeilen
 *    ins aktuelle Spaltenformat (nichts wird gelöscht). Mehrfaches Ausführen schadet nicht.
 * 3. Bereitstellen → Bereitstellungen verwalten → Web-App → Stift → Version: Neue Version.
 *    (Zurück geht es an derselben Stelle: dort einfach die vorherige Version auswählen.)
 * 4. Einmalig: Trigger (Wecker-Symbol) → Trigger hinzufügen → Funktion „nachholen“, zeitgesteuert,
 *    Minuten-Timer, alle 5 Minuten. Sicherheitsnetz, falls ein Gast die Seite sofort schließt.
 */

const CONFIG = {
  NOTIFY: ['denia.und.dominik@gmail.com'],   // Benachrichtigung bei jeder Antwort
  REPLY_TO: 'denia.und.dominik@gmail.com',   // Antworten der Gäste auf die Bestätigungsmail gehen hierhin
  SENDER_NAME: 'Denia & Dominik',
  SITE: 'https://denia-und-dominik.de'
};

/* ================= Struktur ================= */
// Reihenfolge = Reihenfolge der Tabs. Zuerst, was man am Handy braucht.
/* ================= Struktur ================= */
// Reihenfolge = Reihenfolge der Tabs.
const SH = { UEBERSICHT: 'Übersicht', ALLE: 'Alle Gäste', KUCHEN: 'Kuchen', MANUELL: 'Manuell', ANTWORTEN: 'Antworten' };
const OBSOLETE = ['Erinnern', 'Gästeliste', 'Personen'];   // frühere Tabs, werden beim setup entfernt

const HEAD = {};
HEAD[SH.UEBERSICHT] = ['Kennzahl', 'Wert'];
HEAD[SH.ALLE] = ['Quelle', 'Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'E-Mail', 'Telefon', 'Nachricht / Notiz',
  'Unsere Notiz', 'Hinweis', 'Antwort-ID'];
HEAD[SH.KUCHEN] = ['Kuchen', 'Von', 'Quelle', 'Telefon', 'E-Mail'];
HEAD[SH.MANUELL] = ['Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'E-Mail', 'Telefon', 'Notiz'];
HEAD[SH.ANTWORTEN] = ['Antwort-ID', 'Erstellt', 'Geändert', 'Status', 'Personen', 'Erwachsene', 'Kinder', 'Namen', 'Kuchen',
  'Welcher Kuchen', 'E-Mail', 'Telefon', 'Telefon prüfen', 'Nachricht', 'Daten (JSON)'];

const GENERATED = [SH.UEBERSICHT, SH.ALLE, SH.KUCHEN, SH.ANTWORTEN];   // Bearbeiten löst eine Warnung aus
const OWN_NOTE = 'Unsere Notiz';                                       // in „Alle Gäste“ frei beschreibbar, bleibt erhalten
const DUP = 'Mögliche Dublette';
const PHONE_CHECK = 'Telefon prüfen';

/* ================= Einrichtung und Umzug ================= */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = Object.keys(SH).map(k => SH[k]);

  // Notizen aus „Alle Gäste“ vor dem Umbau sichern
  const notes = readNotes_(ss.getSheetByName(SH.ALLE));
  names.forEach(n => migrate_(ss, n));

  const list = vals => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(false).build();
  const col = (n, h) => HEAD[n].indexOf(h) + 1;
  const colRange = (s, n, h) => s.getRange(2, col(n, h), Math.max(s.getMaxRows() - 1, 1), 1);

  const m = ss.getSheetByName(SH.MANUELL);
  colRange(m, SH.MANUELL, 'Status').setDataValidation(list(['Zusage', 'Absage']));
  colRange(m, SH.MANUELL, 'Typ').setDataValidation(list(['Erwachsen', 'Kind']));
  colRange(m, SH.MANUELL, 'Telefon').setNumberFormat('@');   // sonst verschluckt Sheets die führende 0
  m.getRange('A1').setNote('Zu- und Absagen per Telefon, WhatsApp oder persönlich: eine Zeile pro Person. Kuchen, E-Mail und Telefon reichen bei der ersten Person eines Haushalts; die folgenden Zeilen mit gleichem Nachnamen übernehmen sie. Telefonnummern werden automatisch als +49 … geschrieben.');

  const all = ss.getSheetByName(SH.ALLE);
  all.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextContains(DUP).setBackground('#FEF7E0')
      .setRanges([colRange(all, SH.ALLE, 'Hinweis')]).build()
  ]);
  all.getRange(1, col(SH.ALLE, OWN_NOTE)).setNote('Hier können Denia & Dominik zu jedem Gast etwas notieren, auch bei Antworten aus dem Formular. Bleibt beim Neuberechnen erhalten.');

  const a = ss.getSheetByName(SH.ANTWORTEN);
  a.hideColumns(col(SH.ANTWORTEN, 'Daten (JSON)'));
  a.getRange('A1').setNote('Eine Zeile pro Antwort aus dem Formular. Ändert ein Gast seine Angaben über den Link, wird seine Zeile überschrieben.');

  // Alte Tabs entfernen (Inhalte stecken in „Antworten“ bzw. werden nicht mehr gebraucht)
  OBSOLETE.forEach(n => {
    const s = ss.getSheetByName(n);
    if (!s) return;
    if (n === 'Gästeliste' && s.getLastRow() > 1) s.setName('Gästeliste (alt)');   // eingetragene Daten nie löschen
    else ss.deleteSheet(s);
  });

  ss.getSheets().forEach(s => {
    s.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => { if (p.getDescription() === 'RSVP') p.remove(); });
    s.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => { if (p.getDescription() === 'RSVP') p.remove(); });
  });
  GENERATED.forEach(n => {
    const p = ss.getSheetByName(n).protect().setDescription('RSVP').setWarningOnly(true);
    if (n === SH.ALLE) p.setUnprotectedRanges([colRange(all, SH.ALLE, OWN_NOTE)]);
  });

  names.forEach((n, i) => {
    const s = ss.getSheetByName(n);
    s.getRange(1, 1, 1, HEAD[n].length).setFontWeight('bold').setBackground('#F1F3F4');
    s.setFrozenRows(1);
    ss.setActiveSheet(s); ss.moveActiveSheet(i + 1);
  });
  all.getRange(1, col(SH.ALLE, OWN_NOTE)).setBackground('#E6F4EA');
  ss.getSheets().forEach(s => { if (names.indexOf(s.getName()) < 0 && s.getLastRow() <= 1) ss.deleteSheet(s); });
  ss.setActiveSheet(ss.getSheetByName(SH.UEBERSICHT));
  refresh_(notes);
}

/* Überführt eine bestehende Tabelle ins aktuelle Spaltenformat (Zuordnung über die Überschrift). */
function migrate_(ss, name) {
  let s = ss.getSheetByName(name);
  if (!s) s = ss.insertSheet(name);
  const head = HEAD[name];
  const keepRows = name === SH.ANTWORTEN || name === SH.MANUELL;
  const objs = keepRows ? readObjs_(s) : [];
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
  const data = JSON.parse(o['Daten (JSON)']);
  delete data.rid;
  return json_({ ok: true, data: data });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad-request' }); }
  if (d.action === 'nachholen') { nachholen(); return json_({ ok: true }); }   // Anstoß der Website nach dem Speichern
  if (d.website) return json_({ ok: true, id: 'x' }); // Spam-Falle

  const err = check_(d);
  if (err) return json_({ ok: false, error: err });
  const clean = sanitize_(d);
  const defer = d.defer === true;        // neue Website: nur speichern, Listen und Mails laufen danach
  const rid = str_(d.rid, 64);           // Kennung des Absendens: erneutes Senden legt keine zweite Antwort an

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, isUpdate = false, stats = null;
  try {
    const ss = SpreadsheetApp.getActive();
    const a = ss.getSheetByName(SH.ANTWORTEN);
    const now = Utilities.formatDate(new Date(), 'Europe/Berlin', 'dd.MM.yyyy HH:mm');

    const answers = readObjs_(a, true);              // leere Zeilen mitzählen, damit die Zeilennummer stimmt
    let idx = -1;
    if (d.id) {
      idx = answers.findIndex(x => x['Antwort-ID'] === d.id);
      if (idx < 0) return json_({ ok: false, error: 'not-found' });
      id = d.id; isUpdate = true;
    } else {
      idx = rid ? answers.findIndex(x => ridOf_(x) === rid) : -1;
      if (idx >= 0) {
        id = answers[idx]['Antwort-ID'];
        const before = JSON.parse(answers[idx]['Daten (JSON)']);
        delete before.rid;
        if (JSON.stringify(before) === JSON.stringify(publicData_(clean))) return json_({ ok: true, id: id, pending: defer });
        isUpdate = true;                 // zwischen den Versuchen wurde etwas geändert
      } else {
        id = newId_();
      }
    }
    const data = publicData_(clean);
    const keepRid = idx >= 0 ? ridOf_(answers[idx]) : rid;
    if (keepRid) data.rid = keepRid;

    const yes = clean.attending === 'yes';
    const adults = clean.persons.filter(x => x.kind === 'adult').length;
    const o = {
      'Antwort-ID': id, 'Erstellt': isUpdate ? answers[idx]['Erstellt'] : now, 'Geändert': isUpdate ? now : '',
      'Status': yes ? 'Zusage' : 'Absage', 'Personen': clean.persons.length, 'Erwachsene': adults,
      'Kinder': clean.persons.length - adults,
      'Namen': yes ? clean.persons.map(x => x.first + ' ' + x.last).join(', ') : clean.absName,
      'Kuchen': clean.cake ? 'ja' : 'nein', 'Welcher Kuchen': clean.cakeKind, 'E-Mail': clean.email, 'Telefon': clean.phone,
      'Telefon prüfen': clean.phoneOk ? '' : 'ja', 'Nachricht': clean.message, 'Daten (JSON)': JSON.stringify(data)
    };
    const rowVals = HEAD[SH.ANTWORTEN].map(h => cell_(o[h]));
    if (idx >= 0) a.getRange(idx + 2, 1, 1, rowVals.length).setValues([rowVals]);
    else a.getRange(a.getLastRow() + 1, 1, 1, rowVals.length).setValues([rowVals]);
    if (defer) addJob_(id, isUpdate);
    else stats = refresh_();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (defer) return json_({ ok: true, id: id, pending: true });

  try { notifyCouple_(clean, id, isUpdate, stats); } catch (err) { console.error(err); }
  try { if (clean.email) confirmGuest_(clean, id, isUpdate); } catch (err) { console.error(err); }
  return json_({ ok: true, id: id });
}

function ridOf_(answer) {
  try { return JSON.parse(answer['Daten (JSON)']).rid || ''; } catch (e) { return ''; }
}

/* ================= Nacharbeiten: Listen neu aufbauen, Mails verschicken ================= */
// Offene Aufträge liegen in den Skript-Eigenschaften (job_<Antwort-ID>), bis beide Mails verschickt sind.
const JOB = 'job_';
const JOB_RETRY_MS = 10 * 60 * 1000;   // hängen gebliebene Aufträge frühestens nach 10 Minuten erneut versuchen
const JOB_MAX_TRIES = 5;

function addJob_(id, isUpdate) {
  const props = PropertiesService.getScriptProperties();
  const old = props.getProperty(JOB + id);
  // Wartet die erste Zusage noch, bleibt es für die Mail eine neue Antwort und keine Änderung
  if (old) { const o = JSON.parse(old); if (!o.claimed) isUpdate = o.update; }
  props.setProperty(JOB + id, JSON.stringify({ key: newId_(), update: isUpdate, tries: 0 }));
}

/* Wird von der Website angestoßen und zusätzlich vom Zeit-Trigger. Mehrfaches Ausführen schadet nicht. */
function nachholen() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getKeys().some(k => k.indexOf(JOB) === 0)) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  const jobs = [];
  let stats, answers;
  try {
    const all = props.getProperties(), now = Date.now();
    Object.keys(all).filter(k => k.indexOf(JOB) === 0).forEach(k => {
      const j = JSON.parse(all[k]);
      if (j.claimed && now - j.claimed < JOB_RETRY_MS) return;
      if (j.tries >= JOB_MAX_TRIES) { console.error('Auftrag aufgegeben: ' + k); props.deleteProperty(k); return; }
      j.claimed = now; j.tries++;
      props.setProperty(k, JSON.stringify(j));
      jobs.push({ prop: k, id: k.slice(JOB.length), job: j });
    });
    if (!jobs.length) return;
    stats = refresh_();
    answers = readObjs_(SpreadsheetApp.getActive().getSheetByName(SH.ANTWORTEN));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  jobs.forEach(x => {
    const a = answers.filter(r => r['Antwort-ID'] === x.id)[0];
    let ok = true;
    if (a) {                              // Zeile inzwischen von Hand gelöscht: nichts zu tun
      const d = JSON.parse(a['Daten (JSON)']);
      const step = (name, fn) => {
        if (x.job[name]) return;          // schon verschickt
        try { fn(); x.job[name] = true; } catch (err) { ok = false; console.error(err); }
      };
      step('couple', () => notifyCouple_(d, x.id, x.job.update, stats));
      if (d.email) step('guest', () => confirmGuest_(d, x.id, x.job.update));
    }
    const cur = props.getProperty(x.prop);
    if (!cur || JSON.parse(cur).key !== x.job.key) return;   // inzwischen neu geändert: eigener Auftrag
    if (ok) props.deleteProperty(x.prop); else props.setProperty(x.prop, JSON.stringify(x.job));
  });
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
  if (name === SH.MANUELL) {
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
  if (name === SH.MANUELL || name === SH.ANTWORTEN) refresh_();
}

/* ================= Berechnung ================= */

const SUMMARY = ['Zugesagte Personen', 'davon Erwachsene', 'davon Kinder', 'Absagen (Antworten und Einträge)', 'Kuchen zugesagt',
  'Mögliche Dubletten (Zeilen)', 'Telefonnummern zu prüfen', 'Personen per Formular', 'Personen von Hand eingetragen', 'Zuletzt berechnet'];

const noteKey_ = r => [r.Quelle, r['Antwort-ID'], r.Vorname, r.Nachname].map(v => String(v == null ? '' : v).toLowerCase().trim()).join('|');

/* „Unsere Notiz“ aus „Alle Gäste“ lesen, damit sie das Neuberechnen übersteht */
function readNotes_(s) {
  const map = {};
  readObjs_(s).forEach(r => { if (String(r[OWN_NOTE] || '').trim()) map[noteKey_(r)] = r[OWN_NOTE]; });
  return map;
}

/* Rechnet alles neu und schreibt die erzeugten Tabs. Gibt die Kennzahlen als Objekt zurück. */
function refresh_(savedNotes) {
  const ss = SpreadsheetApp.getActive();
  const norm = v => String(v == null ? '' : v).toLowerCase().replace(/\s+/g, ' ').trim();
  const notes = savedNotes || readNotes_(ss.getSheetByName(SH.ALLE));

  const answers = readObjs_(ss.getSheetByName(SH.ANTWORTEN));
  const manual = readObjs_(ss.getSheetByName(SH.MANUELL));

  // ---- Alle Gäste: Personen aus den Formular-Antworten + Einträge von Hand
  const all = [];
  answers.forEach(a => {
    let d = {};
    try { d = JSON.parse(a['Daten (JSON)'] || '{}'); } catch (e) { /* defekte Zeile überspringen */ }
    const base = { Quelle: 'Formular', 'E-Mail': a['E-Mail'] || '', Telefon: a['Telefon'] || '', phoneBad: a['Telefon prüfen'] === 'ja',
      'Antwort-ID': a['Antwort-ID'] };
    if (a['Status'] === 'Zusage') {
      (d.persons || []).forEach((p, i) => all.push(Object.assign({}, base, { Status: 'Zusage', Vorname: p.first, Nachname: p.last,
        Typ: p.kind === 'child' ? 'Kind' : 'Erwachsen', Alter: p.kind === 'child' ? p.age : '',
        Kuchen: i === 0 && a['Kuchen'] === 'ja' ? (a['Welcher Kuchen'] || 'ja') : '', 'Nachricht / Notiz': i === 0 ? (a['Nachricht'] || '') : '' })));
    } else {
      const name = String(a['Namen'] || '');
      all.push(Object.assign({}, base, { Status: 'Absage', Vorname: name.replace(/\s*\S+$/, '') || name, Nachname: lastName_(name),
        Typ: '', Alter: '', Kuchen: '', 'Nachricht / Notiz': a['Nachricht'] || '' }));
    }
  });

  // Manuell: E-Mail/Telefon gelten auch für die folgenden Zeilen mit gleichem Nachnamen (ein Haushalt)
  let prev = null;
  manual.forEach(m => {
    if (prev && norm(prev['Nachname']) === norm(m['Nachname']) && !m['E-Mail'] && !m['Telefon']) {
      m._mail = prev._mail; m._tel = prev._tel;
    } else { m._mail = m['E-Mail']; m._tel = m['Telefon']; }
    prev = m;
  });
  manual.forEach(m => {
    const ph = m._tel ? normPhone_(m._tel) : { value: '', ok: true };
    all.push({ Quelle: 'Von Hand', Status: m['Status'], Vorname: m['Vorname'], Nachname: m['Nachname'], Typ: m['Typ'], Alter: m['Alter'],
      Kuchen: norm(m['Kuchen']) === 'nein' ? '' : m['Kuchen'], 'E-Mail': normEmail_(m._mail), Telefon: ph.value,
      'Nachricht / Notiz': m['Notiz'], phoneBad: !ph.ok, 'Antwort-ID': '' });
  });

  // Hinweise: Dubletten (gleicher Name in verschiedenen Antworten bzw. Zeilen) und unklare Telefonnummern
  const groups = {};
  const nameKey = r => norm(r.Vorname) + '|' + norm(r.Nachname);
  all.forEach((r, i) => { if (nameKey(r) !== '|') (groups[nameKey(r)] = groups[nameKey(r)] || new Set()).add(r['Antwort-ID'] || 'hand-' + i); });
  all.forEach(r => {
    const h = [];
    if (groups[nameKey(r)] && groups[nameKey(r)].size > 1) h.push(DUP);
    if (r.phoneBad) h.push(PHONE_CHECK);
    r.Hinweis = h.join(', ');
    r[OWN_NOTE] = notes[noteKey_(r)] || '';
  });
  all.sort((x, y) => norm(x.Nachname).localeCompare(norm(y.Nachname), 'de') || norm(x.Vorname).localeCompare(norm(y.Vorname), 'de'));
  writeObjs_(ss.getSheetByName(SH.ALLE), HEAD[SH.ALLE], all);

  // ---- Kuchen
  // Jeder Kuchen eine eigene Zeile (mehrere im Formular mit " · " getrennt, von Hand auch mit Komma oder Semikolon)
  const cakes = [];
  all.filter(r => r.Status === 'Zusage' && String(r.Kuchen).trim()).forEach(r => {
    const von = r.Quelle === 'Formular' ? (answers.filter(a => a['Antwort-ID'] === r['Antwort-ID'])[0] || {})['Namen'] : (r.Vorname + ' ' + r.Nachname).trim();
    const sorts = r.Kuchen === 'ja' ? ['(Sorte noch offen)'] : String(r.Kuchen).split(/\s*(?:·|,|;)\s*/).filter(Boolean);
    sorts.forEach(k => cakes.push({ Kuchen: k, Von: von, Quelle: r.Quelle, Telefon: r.Telefon, 'E-Mail': r['E-Mail'] }));
  });
  cakes.sort((x, y) => norm(x.Kuchen).localeCompare(norm(y.Kuchen), 'de'));
  writeObjs_(ss.getSheetByName(SH.KUCHEN), HEAD[SH.KUCHEN], cakes);

  // ---- Übersicht
  const yesAll = all.filter(r => r.Status === 'Zusage');
  const kids = yesAll.filter(r => r.Typ === 'Kind').length;
  const k = {
    'Zugesagte Personen': yesAll.length,
    'davon Erwachsene': yesAll.length - kids,
    'davon Kinder': kids,
    'Absagen (Antworten und Einträge)': all.filter(r => r.Status === 'Absage').length,
    'Kuchen zugesagt': cakes.length,
    'Mögliche Dubletten (Zeilen)': all.filter(r => r.Hinweis.indexOf(DUP) >= 0).length,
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

function totals_(k) {
  k = k || refresh_();   // Zahlen aus der gerade gelaufenen Berechnung, sonst neu rechnen
  return k['Zugesagte Personen'] + ' Personen zugesagt (' + k['davon Erwachsene'] + ' Erwachsene, ' + k['davon Kinder'] + ' Kinder) · ' +
    k['Absagen (Antworten und Einträge)'] + ' Absagen · ' + k['Kuchen zugesagt'] + ' Kuchen';
}

function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function ageText_(a) { return a === 0 ? 'unter 1 Jahr' : a + (a === 1 ? ' Jahr' : ' Jahre'); }
function personLine_(x) { return esc_(x.first + ' ' + x.last) + (x.kind === 'child' ? ' · Kind, ' + ageText_(x.age) : ''); }


/* Reine Textfassung der Mail. Mails ohne sie landen eher im Spam. */
function plain_(html) {
  return html
    .replace(/<a [^>]*href="([^"]*)"[^>]*>(.*?)<\/a>/g, '$2: $1\n\n')
    .replace(/<br\s*\/?>|<\/(div|tr|h1)>/g, '\n').replace(/<\/p>/g, '\n\n').replace(/<\/td>/g, '  ')
    .replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
    .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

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
    body: plain_(body),
    htmlBody: wrap_(body),
    name: CONFIG.SENDER_NAME,
    replyTo: CONFIG.REPLY_TO
  });
}

function notifyCouple_(d, id, isUpdate, stats) {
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
  body += '<div style="border-top:1px solid #EBD8CF;padding-top:12px;margin-top:8px;font-size:14px;color:#5A4A45">Stand gesamt: ' + totals_(stats) + '</div>' +
    '<a href="' + SpreadsheetApp.getActive().getUrl() + '" style="display:block;text-align:center;background:#2B2220;color:#ffffff;text-decoration:none;font-weight:bold;padding:13px;border-radius:10px;margin-top:16px">Google Sheet öffnen</a>';
  MailApp.sendEmail({
    to: CONFIG.NOTIFY.join(','),
    subject: subject,
    body: plain_(body),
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
