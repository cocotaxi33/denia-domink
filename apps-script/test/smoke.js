// Kurzer Funktionstest: Umzug vom heutigen Stand, Zusammenführen, Notizen bleiben erhalten
const { makeEnv, table } = require('./mock');
let fails = 0, checks = 0;
const eq = (l, g, w) => { checks++; if (JSON.stringify(g) !== JSON.stringify(w)) { fails++; console.log('FEHLER', l, JSON.stringify(g), '≠', JSON.stringify(w)); } };

const { ss, api } = makeEnv();
const put = (name, rows) => { const s = ss.insertSheet(name); rows.forEach((r, i) => r.forEach((v, j) => s.set(i + 1, j + 1, v))); return s; };
const js = d => JSON.stringify(d);
// heutiger Stand im echten Sheet (vorige Version)
put('Antworten', [
  ['Antwort-ID', 'Erstellt', 'Geändert', 'Status', 'Personen', 'Erwachsene', 'Kinder', 'Namen', 'Kuchen', 'Welcher Kuchen', 'E-Mail', 'Telefon', 'Telefon prüfen', 'Nachricht', 'Daten (JSON)'],
  ['a1', '10.12.2026', '', 'Zusage', 2, 1, 1, 'Lena Prüfung, Ole Prüfung', 'ja', 'Apfel', 'lena@test.de', '+49 1721234567', '', 'Nussallergie',
    js({ attending: 'yes', persons: [{ first: 'Lena', last: 'Prüfung', kind: 'adult', age: '' }, { first: 'Ole', last: 'Prüfung', kind: 'child', age: 4 }], cake: true, cakeKind: 'Apfel', absName: '', email: 'lena@test.de', phone: '+49 1721234567', message: 'Nussallergie' })],
  ['a2', '10.12.2026', '10.12.2026', 'Absage', 0, 0, 0, 'Anna Testfamilie', 'nein', '', '', '+49 1700000000', '', '',
    js({ attending: 'no', persons: [], cake: false, cakeKind: '', absName: 'Anna Testfamilie', email: '', phone: '+49 1700000000', message: '' })]
]);
put('Personen', [['Antwort-ID', 'Zeitpunkt', 'Status', 'Vorname', 'Nachname', 'Typ', 'Alter'], ['a1', 'x', 'Zusage', 'Lena', 'Prüfung', 'Erwachsen', '']]);
put('Manuell', [['Status', 'Vorname', 'Nachname', 'Typ', 'Alter', 'Kuchen', 'E-Mail', 'Telefon', 'Notiz'],
  ['Zusage', 'Oma', 'Heins', 'Erwachsen', '', 'Marmor', '', '+49 2336123456', 'angerufen'], ['Zusage', 'Opa', 'Heins', 'Erwachsen', '', '', '', '', '']]);
put('Gästeliste', [['Einladung (Haushalt)', 'Eingeladene Personen']]);
put('Erinnern', [['Erreichbar über']]);
put('Alle Gäste', [['Quelle', 'Status'], ['Formular', 'Zusage']]);
put('Kuchen', [['Kuchen']]); put('Übersicht', [['Kennzahl', 'Wert']]);

api.setup();
eq('Tabs', ss.getSheets().map(s => s.n), ['Übersicht', 'Alle Gäste', 'Kuchen', 'Manuell', 'Antworten']);
let AG = table(ss.getSheetByName('Alle Gäste'));
eq('Alle Gäste: Formular + von Hand', AG.map(r => [r.Quelle, r.Status, r.Vorname, r.Nachname]),
  [['Von Hand', 'Zusage', 'Oma', 'Heins'], ['Von Hand', 'Zusage', 'Opa', 'Heins'], ['Formular', 'Zusage', 'Lena', 'Prüfung'], ['Formular', 'Zusage', 'Ole', 'Prüfung'], ['Formular', 'Absage', 'Anna', 'Testfamilie']]);
eq('Opa erbt Telefon von Oma', AG[1].Telefon, '+49 2336123456');
eq('Nachricht beim ersten Gast', AG[2]['Nachricht / Notiz'], 'Nussallergie');
eq('Kuchen-Tab', table(ss.getSheetByName('Kuchen')).map(r => [r.Kuchen, r.Von]), [['Apfel', 'Lena Prüfung, Ole Prüfung'], ['Marmor', 'Oma Heins']]);
const U = () => Object.fromEntries(table(ss.getSheetByName('Übersicht')).map(r => [r.Kennzahl, r.Wert]));
eq('Übersicht', [U()['Zugesagte Personen'], U()['davon Kinder'], U()['Absagen (Antworten und Einträge)'], U()['Kuchen zugesagt']], [4, 1, 1, 2]);

// eigene Notiz eintragen (wie von Hand in „Alle Gäste“)
const all = ss.getSheetByName('Alle Gäste'), noteCol = api.HEAD['Alle Gäste'].indexOf('Unsere Notiz') + 1;
all.set(4, noteCol, 'sitzt neben Oma');   // Lena (Zeile 4)
all.set(2, noteCol, 'abholen am Bahnhof'); // Oma
// neue Antwort per Formular und Änderung → Notizen müssen bleiben, auch wenn sich die Reihenfolge ändert
const r = api.doPost({ postData: { contents: js({ attending: 'yes', persons: [{ first: 'Ali', last: 'Aaron', kind: 'adult' }], cake: false, email: 'ali@x.de', phone: '', message: '' }) } });
eq('neue Antwort ok', r.ok, true);
api.doPost({ postData: { contents: js({ id: 'a1', attending: 'yes', persons: [{ first: 'Lena', last: 'Prüfung', kind: 'adult' }], cake: true, cakeKind: 'Apfel', email: 'lena@test.de', phone: '0172 1234567', message: 'Nussallergie' }) } });
AG = table(ss.getSheetByName('Alle Gäste'));
eq('Notiz Lena bleibt', AG.find(x => x.Vorname === 'Lena')['Unsere Notiz'], 'sitzt neben Oma');
eq('Notiz Oma bleibt', AG.find(x => x.Vorname === 'Oma')['Unsere Notiz'], 'abholen am Bahnhof');
eq('Ole nach Änderung weg', AG.some(x => x.Vorname === 'Ole'), false);
api.setup();   // erneutes setup darf Notizen nicht löschen
AG = table(ss.getSheetByName('Alle Gäste'));
eq('Notiz übersteht setup', AG.find(x => x.Vorname === 'Lena')['Unsere Notiz'], 'sitzt neben Oma');
eq('Notizspalte frei beschreibbar', ss.getSheetByName('Alle Gäste').prot.find(p => p.type === 'SHEET').unprot.length, 1);
eq('Laden über Link', api.doGet({ parameter: { id: 'a1' } }).data.persons.length, 1);
// mehrere Kuchen → je eine Zeile im Kuchen-Tab
api.doPost({ postData: { contents: js({ attending: 'yes', persons: [{ first: 'Kim', last: 'Kuchen', kind: 'adult' }], cake: true, cakeKind: 'Apfelkuchen · Muffins · Käsekuchen', email: 'kim@x.de', phone: '', message: '' }) } });
const K = table(ss.getSheetByName('Kuchen'));
eq('drei Kuchen von Kim', K.filter(x => /Kim/.test(x.Von)).map(x => x.Kuchen).sort(), ['Apfelkuchen', 'Käsekuchen', 'Muffins']);
console.log(fails ? `${fails} von ${checks} FEHLGESCHLAGEN` : `Alle ${checks} Prüfungen bestanden`);
