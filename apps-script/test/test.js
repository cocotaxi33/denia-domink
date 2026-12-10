// Automatischer Test: Umzug, Telefonnummern und Simulation mit 150 Gästen
const { makeEnv, table } = require('./mock');
let fails = 0, checks = 0;
function eq(label, got, want) {
  checks++;
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if (!ok) { fails++; console.log('  FEHLER', label, '→ ist', JSON.stringify(got), 'soll', JSON.stringify(want)); }
  return ok;
}

// ---------- 1. Telefonnummern ----------
console.log('1. Telefonnummern');
{
  const { api } = makeEnv();
  const cases = [
    ['0172 1234567', '+49 1721234567', true], ['+49 172 1234567', '+49 1721234567', true], ['0049 172 1234567', '+49 1721234567', true],
    ['(0172) 123-4567', '+49 1721234567', true], ['+49 (0) 172 1234567', '+49 1721234567', true], ['0172/1234567', '+49 1721234567', true],
    ['02336 123456', '+49 2336123456', true], ['+43 664 1234567', '+436641234567', true],
    ['172 1234567', '172 1234567', false], ['1234', '1234', false], ['0172 123 abc', '0172 123 abc', false], ['+49 0172 1234567', '+49 0172 1234567', false]
  ];
  cases.forEach(([inp, val, ok]) => { const r = api.normPhone_(inp); eq('normPhone ' + inp, [r.value, r.ok], [val, ok]); });
}

// ---------- 2. Umzug aus dem heutigen Format ----------
console.log('2. Umzug bestehender Zeilen');
{
  const { ss, api } = makeEnv();
  const put = (name, rows) => { const s = ss.insertSheet(name); rows.forEach((r, i) => r.forEach((v, j) => s.set(i + 1, j + 1, v))); };
  const json = d => JSON.stringify(d);
  put('Antworten', [
    ['Antwort-ID', 'Erstellt', 'Geändert', 'Status', 'Personen', 'Erwachsene', 'Kinder', 'Namen', 'Kuchen', 'Welcher Kuchen', 'E-Mail', 'Telefon', 'Nachricht', 'Daten (JSON)'],
    ['a1', '10.12.2026', '', 'Zusage', 2, 1, 1, 'Lena Prüfung, Ole Prüfung', 'ja', 'Apfel', 'Lena@Test.DE', '0172 1234567', 'Hallo',
      json({ attending: 'yes', persons: [{ first: 'Lena', last: 'Prüfung', kind: 'adult', age: '' }, { first: 'Ole', last: 'Prüfung', kind: 'child', age: 4 }], cake: true, cakeKind: 'Apfel', absName: '', email: 'Lena@Test.DE', phone: '0172 1234567', message: 'Hallo' })]
  ]);
  put('Personen', [
    ['Antwort-ID', 'Zeitpunkt', 'Quelle', 'Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'Kontakt', ''],
    ['a1', '10.12.2026', 'Formular', 'Zusage', 'Lena', 'Prüfung', 'Erwachsen', '', 'Apfel', 'lena@test.de / +49 1721234567', ''],
    ['a1', '10.12.2026', 'Formular', 'Zusage', 'Ole', 'Prüfung', 'Kind', 4, '', '', '']
  ]);
  put('Manuell', [
    ['Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'Kontakt', 'Notiz'],
    ['Zusage', 'Oma', 'Heins', 'Erwachsen', '', 'Marmor', '02336 / 123456', 'angerufen'],
    ['Absage', 'Karl', 'Weg', 'Erwachsen', '', '', 'karl@web.de', '']
  ]);
  put('Gästeliste', [
    ['Einladung (Haushalt)', 'Eingeladene Personen', 'Einlegeblatt (Abend)', 'Nachname für Abgleich', 'Status (automatisch)', 'Zugesagte Personen', 'Status manuell', 'Notiz'],
    ['Familie Prüfung', 'Lena, Ole', 'ja', 'Prüfung', '#ERROR!', '#ERROR!', '', 'n1'],
    ['Oma Heins', 'Oma', 'nein', 'Heins', '', '', '', '']
  ]);
  put('Alle Gäste', [['Quelle', 'Status'], ['x', 'y']]);
  api.setup();
  const A = table(ss.getSheetByName('Antworten'))[0];
  eq('Antwort E-Mail klein', A['E-Mail'], 'lena@test.de');
  eq('Antwort Telefon +49', A['Telefon'], '+49 1721234567');
  eq('Antwort JSON aktualisiert', JSON.parse(A['Daten (JSON)']).phone, '+49 1721234567');
  eq('Antwort Nachricht erhalten', A['Nachricht'], 'Hallo');
  eq('Personen-Spalten', ss.getSheetByName('Personen').getRange(1, 1, 1, 7).getValues()[0], api.HEAD['Personen']);
  eq('Personen behalten', table(ss.getSheetByName('Personen')).length, 2);
  const M = table(ss.getSheetByName('Manuell'));
  eq('Manuell Kontakt → Telefon', [M[0]['Telefon'], M[0]['E-Mail']], ['+49 2336123456', '']);
  eq('Manuell Kontakt → E-Mail', [M[1]['E-Mail'], M[1]['Telefon']], ['karl@web.de', '']);
  eq('Manuell Notiz erhalten', M[0]['Notiz'], 'angerufen');
  const G = table(ss.getSheetByName('Gästeliste'));
  eq('Gästeliste Notiz an neuer Stelle', G[0]['Notiz'], 'n1');
  eq('Gästeliste Status neu berechnet', [G[0]['Status (automatisch)'], G[0]['Zugesagte Personen']], ['Zugesagt', 2]);
  eq('Gästeliste Oma per Manuell', [G[1]['Status (automatisch)'], G[1]['Zugesagte Personen']], ['Zugesagt', 1]);
  eq('Alle Gäste Kontakt je Haushalt', table(ss.getSheetByName('Alle Gäste')).map(r => [r.Vorname, r.Telefon]),
    [['Oma', '+49 2336123456'], ['Lena', '+49 1721234567'], ['Ole', '+49 1721234567'], ['Karl', '']]);
  eq('Tab-Reihenfolge', ss.getSheets().map(s => s.n), ['Übersicht', 'Erinnern', 'Kuchen', 'Alle Gäste', 'Gästeliste', 'Manuell', 'Antworten', 'Personen']);
  eq('geschützte Tabs', ss.getSheets().filter(s => s.prot.some(p => p.type === 'SHEET' && p.warn)).map(s => s.n),
    ['Übersicht', 'Erinnern', 'Kuchen', 'Alle Gäste', 'Antworten', 'Personen']);
  api.setup();  // zweimal ausführen darf nichts kaputt machen
  eq('setup zweimal: Antworten unverändert', table(ss.getSheetByName('Antworten')).length, 1);
  eq('setup zweimal: Manuell unverändert', table(ss.getSheetByName('Manuell')).length, 2);
}

// ---------- 3. Simulation mit 150 Gästen ----------
console.log('3. Simulation mit 150 Gästen');
{
  let seed = +(process.env.SEED || 7);
  const rnd = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648;
  const pick = a => a[Math.floor(rnd() * a.length)];
  const { ss, api, mails } = makeEnv();
  api.setup();

  const SUR = ['Müller', 'Schmidt', 'Schneider', 'Fischer', 'Weber', 'Meyer', 'Wagner', 'Becker', 'Schulz', 'Hoffmann', 'Koch', 'Richter',
    'Klein', 'Wolf', 'Schröder', 'Neumann', 'Schwarz', 'Zimmermann', 'Braun', 'Krüger', 'Hofmann', 'Hartmann', 'Lange', 'Werner',
    'Krause', 'Lehmann', 'Köhler', 'Walter', 'Mayer', 'Peters', 'Möller', 'Jung', 'Heins', 'Lewandowski', 'Exner', 'Böhm', 'Kaiser', 'Fuchs'];
  const SUR2 = ['Roth', 'Beck', 'Lorenz', 'Baumann', 'Franke', 'Albrecht', 'Schuster', 'Simon', 'Ludwig', 'Böttcher', 'Winter', 'Kraus', 'Martin', 'Schumacher', 'Krämer', 'Vogt', 'Stein', 'Jäger', 'Otto', 'Sommer', 'Groß', 'Seidel', 'Heinrich', 'Brandt', 'Haas', 'Schreiber', 'Graf', 'Schulte', 'Dietrich', 'Ziegler', 'Kuhn', 'Pohl', 'Engel', 'Horn', 'Busch', 'Bergmann', 'Thomas', 'Voigt', 'Sauer', 'Arnold'];
  const FIRST = ['Anna', 'Jonas', 'Mia', 'Leon', 'Emma', 'Paul', 'Lena', 'Finn', 'Lea', 'Ben', 'Marie', 'Tim', 'Sophie', 'Noah', 'Clara', 'Elias'];
  const fmt = n => pick([n => '0' + n, n => '+49 ' + n, n => '0049' + n, n => '(0' + n.slice(0, 3) + ') ' + n.slice(3)])(n);

  // Haushalte bis 150 Personen; zwei Nachnamen absichtlich doppelt
  const H = []; let total = 0, i = 0;
  while (total < 150) {
    const size = Math.min(150 - total, 1 + Math.floor(rnd() * 4));
    const last = i === 40 ? 'Müller' : i === 41 ? 'Schmidt' : (i < SUR.length ? SUR[i] : SUR2[i - SUR.length]);
    const dupName = i === 40 || i === 41 || i === 0 || i === 1;
    const people = [];
    for (let k = 0; k < size; k++) {
      const child = k >= 2 || (k === 1 && rnd() < 0.2);
      people.push({ first: FIRST[((i === 40 || i === 41) ? 8 : 0) + k], last, kind: child ? 'child' : 'adult', age: child ? Math.floor(rnd() * 15) : '' });
    }
    const num = '17' + String(10000000 + i * 7919).slice(-8);
    const hasMail = rnd() < 0.6, hasTel = dupName || rnd() < 0.7;   // doppelte Nachnamen brauchen einen Kontakt
    H.push({ i, last, people, email: hasMail ? (people[0].first + '.' + last + i + '@example.de').toLowerCase() : '',
      telNum: num, tel: hasTel ? fmt(num) : '', abend: rnd() < 0.6, answers: [] });
    total += size; i++;
  }
  eq('150 Gäste erzeugt', H.reduce((s, h) => s + h.people.length, 0), 150);

  // Gästeliste füllen (wie von Hand)
  const gl = ss.getSheetByName('Gästeliste');
  H.forEach((h, r) => {
    const row = { 'Einladung (Haushalt)': 'Familie ' + h.last + ' ' + h.i, 'Eingeladene Personen': h.people.map(p => p.first).join(', '),
      'Einlegeblatt (Abend)': h.abend ? 'ja' : 'nein', 'Nachname für Abgleich': h.last, 'E-Mail': h.email ? h.email.toUpperCase() : '', 'Telefon': h.tel };
    api.HEAD['Gästeliste'].forEach((col, c) => { if (row[col] !== undefined) gl.set(r + 2, c + 1, row[col]); });
  });

  const post = d => api.doPost({ postData: { contents: JSON.stringify(d) } });
  const manualRows = [];
  const bad = { yes: 0 };
  H.forEach(h => {
    const r = rnd();
    const contact = () => {
      const c = { email: '', phone: '' };
      if (h.email && rnd() < 0.8) c.email = h.email;
      if (h.tel || !c.email) c.phone = rnd() < 0.08 ? h.telNum.slice(1) : fmt(h.telNum);   // 8 % ohne Vorwahl → „Telefon prüfen“
      if (!h.tel && !h.email) c.phone = fmt(h.telNum);
      return c;
    };
    if (r < 0.55) {                                       // Zusage per Formular
      const persons = h.people.filter(() => rnd() < 0.9);
      if (!persons.length) persons.push(h.people[0]);
      const cake = rnd() < 0.3;
      const d = { attending: 'yes', persons, cake, cakeKind: cake ? pick(['Apfel', 'Käse', 'Marmor', '']) : '', absName: '', message: '', website: '', ...contact() };
      const res = post(d); eq('Zusage angenommen', res.ok, true);
      const ans = { id: res.id, d };
      h.answers.push(ans);
      if (rnd() < 0.2) {                                  // spätere Änderung über den Link
        const d2 = { ...d, id: res.id, persons: persons.slice(0, Math.max(1, persons.length - 1)), cake: !cake, cakeKind: !cake ? 'Zitrone' : '' };
        eq('Änderung angenommen', post(d2).ok, true); ans.d = d2;
      }
      if (rnd() < 0.15) {                                 // Partner sagt separat noch einmal zu → Dublette
        const d3 = { ...d, persons: [persons[0]], cake: false, cakeKind: '', id: undefined };
        const r3 = post(d3); h.answers.push({ id: r3.id, d: d3 });
      }
      if (rnd() < 0.1) {                                  // Zusage später zurückgezogen
        const dn = { attending: 'no', persons: [], cake: false, cakeKind: '', absName: persons.map(p => p.first).join(' und ') + ' ' + h.last,
          email: ans.d.email, phone: ans.d.phone, message: '', id: ans.id };
        eq('Absage über Link', post(dn).ok, true); ans.d = dn;
      }
    } else if (r < 0.65) {                                // Absage per Formular
      const d = { attending: 'no', persons: [], cake: false, cakeKind: '', absName: h.people[0].first + ' ' + h.last, message: '', website: '', ...contact() };
      const res = post(d); h.answers.push({ id: res.id, d });
    } else if (r < 0.8) {                                 // telefonisch, von Hand in „Manuell“
      const yes = rnd() < 0.8;
      h.people.forEach((p, k) => manualRows.push({ Status: yes ? 'Zusage' : 'Absage', Vorname: p.first, Nachname: p.last,
        Typ: p.kind === 'child' ? 'Kind' : 'Erwachsen', Alter: p.kind === 'child' ? p.age : '', Kuchen: yes && k === 0 && rnd() < 0.3 ? 'Streusel' : '',
        'E-Mail': '', Telefon: k === 0 ? (h.tel || fmt(h.telNum)) : '', Notiz: 'angerufen', _h: h }));
      h.manual = yes ? 'yes' : 'no';
    }                                                     // sonst: keine Antwort
  });
  const ms = ss.getSheetByName('Manuell');
  manualRows.forEach((m, r) => api.HEAD['Manuell'].forEach((col, c) => ms.set(r + 2, c + 1, m[col])));
  api.neuBerechnen();

  // ---- unabhängige Zählung aus den Testdaten
  const finals = H.flatMap(h => h.answers.map(a => ({ ...a, h })));
  const yesFinal = finals.filter(a => a.d.attending === 'yes');
  const manYes = manualRows.filter(m => m.Status === 'Zusage');
  const truthPersons = yesFinal.flatMap(a => a.d.persons).length + manYes.length;
  const truthKids = yesFinal.flatMap(a => a.d.persons).filter(p => p.kind === 'child').length + manYes.filter(m => m.Typ === 'Kind').length;
  const truthAbs = finals.filter(a => a.d.attending === 'no').length + manualRows.filter(m => m.Status === 'Absage').length;
  const truthCake = yesFinal.filter(a => a.d.cake).length + manYes.filter(m => m.Kuchen).length;
  const answered = h => h.answers.length > 0 || h.manual;
  const truthOpen = H.filter(h => !answered(h));
  const truthEvening = H.filter(h => h.abend).reduce((s, h) => s + h.answers.filter(a => a.d.attending === 'yes').reduce((x, a) => x + a.d.persons.length, 0)
    + (h.manual === 'yes' ? h.people.length : 0), 0);
  const nameKeys = {};
  yesFinal.concat(finals.filter(a => a.d.attending === 'no')).forEach(a => {
    const ps = a.d.attending === 'yes' ? a.d.persons : [{ first: a.d.absName.split(' ').slice(0, -1).join(' '), last: a.d.absName.split(' ').slice(-1)[0], full: a.d.absName }];
    ps.forEach(p => { const k = ((p.full ? p.full : p.first) + '|' + p.last).toLowerCase(); (nameKeys[k] = nameKeys[k] || new Set()).add(a.id); });
  });
  manualRows.forEach((m, idx) => { const k = (m.Vorname + '|' + m.Nachname).toLowerCase(); (nameKeys[k] = nameKeys[k] || new Set()).add('m' + idx); });
  const truthDupRows = Object.values(nameKeys).filter(s => s.size > 1).reduce((s, set) => s + set.size, 0);
  const isBadPhone = ph => ph && !/^(\+|0)/.test(ph.replace(/[\s()]/g, ''));
  const truthPhoneBad = finals.reduce((s, a) => s + (isBadPhone(a.d.phone) ? (a.d.attending === 'yes' ? a.d.persons.length : 1) : 0), 0);

  const U = Object.fromEntries(table(ss.getSheetByName('Übersicht')).map(r => [r.Kennzahl, r.Wert]));
  eq('Zugesagte Personen', U['Zugesagte Personen'], truthPersons);
  eq('davon Kinder', U['davon Kinder'], truthKids);
  eq('davon Erwachsene', U['davon Erwachsene'], truthPersons - truthKids);
  eq('davon auch abends', U['davon auch abends (laut Gästeliste)'], truthEvening);
  eq('Absagen', U['Absagen (Antworten und Einträge)'], truthAbs);
  eq('Kuchen zugesagt', U['Kuchen zugesagt'], truthCake);
  eq('Einladungen ohne Antwort', U['Einladungen ohne Antwort'], truthOpen.length);
  eq('ohne Antwort per E-Mail', U['davon per E-Mail erreichbar'], truthOpen.filter(h => h.email).length);
  eq('ohne Antwort nur Telefon', U['davon nur per Telefon'], truthOpen.filter(h => !h.email && h.tel).length);
  eq('ohne Antwort ohne Kontakt', U['davon ohne Kontakt'], truthOpen.filter(h => !h.email && !h.tel).length);
  eq('Dubletten-Zeilen', U['Mögliche Dubletten (Zeilen)'], truthDupRows);
  eq('Telefon prüfen', U['Telefonnummern zu prüfen'], truthPhoneBad);
  eq('Personen per Formular', U['Personen per Formular'], yesFinal.flatMap(a => a.d.persons).length + finals.filter(a => a.d.attending === 'no').length);
  eq('Personen von Hand', U['Personen von Hand eingetragen'], manualRows.length);

  const E = table(ss.getSheetByName('Erinnern'));
  eq('Erinnern: richtige Haushalte', E.map(r => r['Einladung (Haushalt)']).sort(), truthOpen.map(h => 'Familie ' + h.last + ' ' + h.i).sort());
  eq('Erinnern: E-Mail zuerst', E.map(r => r['Erreichbar über']).join(',') === E.map(r => r['Erreichbar über']).slice().sort((a, b) =>
    ({ 'E-Mail': 0, 'nur Telefon': 1, 'kein Kontakt': 2 })[a] - ({ 'E-Mail': 0, 'nur Telefon': 1, 'kein Kontakt': 2 })[b]).join(','), true);
  eq('Erinnern: Telefon einheitlich', E.filter(r => r.Telefon).every(r => /^\+49 \d+$/.test(r.Telefon)), true);
  eq('Kuchen-Tab Zeilen', table(ss.getSheetByName('Kuchen')).length, truthCake);
  const AG = table(ss.getSheetByName('Alle Gäste'));
  eq('Alle Gäste Zeilen', AG.length, yesFinal.flatMap(a => a.d.persons).length + finals.filter(a => a.d.attending === 'no').length + manualRows.length);
  eq('Alle Gäste: Kontakt bei jedem Formular-Gast', AG.filter(r => r.Quelle === 'Formular').every(r => r['E-Mail'] || r.Telefon), true);
  eq('Alle Gäste sortiert', AG.map(r => r.Nachname.toLowerCase()).join() === AG.map(r => r.Nachname.toLowerCase()).slice().sort((a, b) => a.localeCompare(b, 'de')).join(), true);
  const GL = table(ss.getSheetByName('Gästeliste'));
  eq('Gästeliste: E-Mail vereinheitlicht beim Abgleich', GL.filter(r => r['Status (automatisch)'] === 'Offen').length, truthOpen.length);

  // geänderte Antwort wieder laden
  const changed = finals.find(a => a.d.id);
  if (changed) eq('Laden über ID liefert letzte Fassung', api.doGet({ parameter: { id: changed.id } }).data.persons.length, changed.d.persons.length);
  eq('Mails verschickt', mails.length > 0, true);
  console.log('   Haushalte', H.length, '| Antworten', finals.length, '| von Hand', manualRows.length, '| ohne Antwort', truthOpen.length,
    '| Dubletten-Zeilen', truthDupRows, '| Telefon prüfen', truthPhoneBad);
  console.log('   Übersicht:', JSON.stringify(U));
}

// ---------- 4. Eingaben von Hand und Grenzfälle ----------
console.log('4. Eingaben von Hand und Grenzfälle');
{
  const { ss, api } = makeEnv();
  api.setup();
  const ms = ss.getSheetByName('Manuell'), gl = ss.getSheetByName('Gästeliste');
  const hc = (n, h) => api.HEAD[n].indexOf(h) + 1;
  // Telefonnummer am Handy eintippen → wird sofort vereinheitlicht
  ms.set(2, hc('Manuell', 'Status'), 'Zusage'); ms.set(2, hc('Manuell', 'Vorname'), 'Rosi'); ms.set(2, hc('Manuell', 'Nachname'), 'Kern');
  ms.set(2, hc('Manuell', 'Telefon'), '0151 234 56789');
  api.onEdit({ range: ms.getRange(2, hc('Manuell', 'Telefon')) });
  eq('Telefon beim Eintippen vereinheitlicht', ms.get(2, hc('Manuell', 'Telefon')), '+49 15123456789');
  // zweite Person ohne Kontakt erbt die Nummer
  ms.set(3, hc('Manuell', 'Status'), 'Zusage'); ms.set(3, hc('Manuell', 'Vorname'), 'Udo'); ms.set(3, hc('Manuell', 'Nachname'), 'Kern');
  api.onEdit({ range: ms.getRange(3, hc('Manuell', 'Nachname')) });
  const AG = table(ss.getSheetByName('Alle Gäste'));
  eq('Kontakt für ganzen Haushalt', AG.map(r => r.Telefon), ['+49 15123456789', '+49 15123456789']);
  // Gästeliste mit zwei Haushalten gleichen Nachnamens, ohne Kontakt
  [['Familie Kern A', 'Rosi, Udo', 'ja', 'Kern'], ['Familie Kern B', 'Eva', 'nein', 'Kern'], ['Familie Lux', 'Max', 'ja', 'Lux']].forEach((r, i) =>
    r.forEach((v, j) => gl.set(i + 2, j + 1, v)));
  api.neuBerechnen();
  const G = table(gl);
  eq('Gleicher Nachname: Zuordnung über Vorname', [G[0]['Status (automatisch)'], G[0]['Zugesagte Personen'], G[1]['Status (automatisch)']], ['Zugesagt', 2, 'Offen']);
  const U = Object.fromEntries(table(ss.getSheetByName('Übersicht')).map(r => [r.Kennzahl, r.Wert]));
  eq('Abendzahl nur Einlegeblatt = ja', U['davon auch abends (laut Gästeliste)'], 2);
  eq('ohne Kontakt gezählt', U['davon ohne Kontakt'], 2);
  // Antwort, die keinem Haushalt zugeordnet werden kann
  const r = api.doPost({ postData: { contents: JSON.stringify({ attending: 'yes', persons: [{ first: 'Eva', last: 'Kern', kind: 'adult' }, { first: 'Tom', last: 'Kern', kind: 'adult' }], cake: false, email: 'eva@x.de', phone: '', message: '' }) } });
  const AG2 = table(ss.getSheetByName('Alle Gäste'));
  eq('Eva Kern über Vorname zugeordnet', AG2.find(x => x.Vorname === 'Eva').Hinweis, '');
  eq('Tom Kern ohne Haushalt markiert', AG2.find(x => x.Vorname === 'Tom').Hinweis, 'Kein Haushalt in der Gästeliste');
  eq('Formeln nirgends', ss.getSheets().every(s => s.d.every(row => !row || row.every(v => typeof v !== 'string' || v[0] !== '='))), true);
  // Status manuell überschreibt
  gl.set(4, hc('Gästeliste', 'Status manuell'), 'Abgesagt'); api.neuBerechnen();
  eq('Status manuell zählt', Object.fromEntries(table(ss.getSheetByName('Übersicht')).map(r => [r.Kennzahl, r.Wert]))['Einladungen ohne Antwort'], 0);
}

console.log(fails ? `\n${fails} von ${checks} Prüfungen FEHLGESCHLAGEN` : `\nAlle ${checks} Prüfungen bestanden`);
process.exit(fails ? 1 : 0);
