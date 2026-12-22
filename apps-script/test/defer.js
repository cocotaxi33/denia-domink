// Schnelles Speichern: erst sichern, Listen und Mails danach; keine doppelten Antworten
// Aufruf: node defer.js [Pfad zu alter Code.gs, um neue Website + altes Skript zu prüfen]
const { makeEnv, table } = require('./mock');
let fails = 0, checks = 0;
const eq = (l, g, w) => { checks++; if (JSON.stringify(g) !== JSON.stringify(w)) { fails++; console.log('FEHLER', l, JSON.stringify(g), '≠', JSON.stringify(w)); } };
const base = { attending: 'yes', persons: [{ first: 'Ali', last: 'Aaron', kind: 'adult', age: '' }, { first: 'Mia', last: 'Aaron', kind: 'child', age: 0 }], cake: true, cakeKind: 'Apfel', absName: '', email: 'ali@x.de', phone: '0172 1234567', message: 'Hallo', website: '' };
const start = f => { const e = makeEnv(f); e.api.setup(); e.post = d => e.api.doPost({ postData: { contents: JSON.stringify(d) } });
  e.n = () => table(e.ss.getSheetByName('Antworten')).length; e.guests = () => table(e.ss.getSheetByName('Alle Gäste')).length; return e; };
const err = console.error; console.error = () => {};

let e = start(), r = e.post({ ...base, rid: 'r1', defer: true });
eq('gespeichert und offen', [r.ok, r.pending, e.n(), e.mails.length, e.guests()], [true, true, 1, 0, 0]);
eq('erneut gesendet: gleiche Antwort', [e.post({ ...base, rid: 'r1', defer: true }).id, e.n()], [r.id, 1]);
eq('Anstoß', e.post({ action: 'nachholen' }), { ok: true });
eq('Listen und beide Mails', [e.guests(), e.mails.length, e.mails.map(m => m.to).sort()], [2, 2, ['ali@x.de', 'denia.und.dominik@gmail.com']]);
eq('Textfassung mit Link, ohne HTML', e.mails.map(m => /<|&amp;/.test(m.body) || !/https:/.test(m.body)), [false, false]);
if (process.env.SHOW) console.log(e.mails.find(m => m.to === 'ali@x.de').body);
eq('keine Änderung im Betreff', e.mails.some(m => /eändert/.test(m.subject)), false);
e.api.nachholen(); e.api.nachholen();
eq('mehrfach anstoßen: keine weiteren Mails', [e.mails.length, Object.keys(e.props).length], [2, 0]);
eq('Kennung wird nicht ausgegeben', 'rid' in e.api.doGet({ parameter: { id: r.id } }).data, false);
e.post({ ...base, id: r.id, message: 'neu', rid: 'r2', defer: true }); e.api.nachholen();
eq('Änderung über Link', [e.n(), e.mails.length, /^Geändert/.test(e.mails[2].subject)], [1, 4, true]);
eq('nach Änderung gilt alte Kennung weiter', [e.post({ ...base, message: 'neu', rid: 'r1', defer: true }).id, e.n()], [r.id, 1]);

e = start(); r = e.post({ ...base, rid: 'a', defer: true }); e.post({ ...base, rid: 'a', message: 'korrigiert', defer: true }); e.api.nachholen();
eq('Korrektur vor dem Mailversand: eine neue Zusage', [e.n(), e.mails.length, e.mails.some(m => /eändert/.test(m.subject))], [1, 2, false]);

e = start(); e.fail.mail = true; r = e.post({ ...base, rid: 'b', defer: true }); e.api.nachholen();
eq('Mail schlägt fehl: Auftrag bleibt', [e.guests(), Object.keys(e.props).length], [2, 1]);
e.fail.mail = false; e.api.nachholen(); eq('noch in Wartezeit', e.mails.length, 0);
const k = Object.keys(e.props)[0], j = JSON.parse(e.props[k]); j.claimed -= 11 * 60000; e.props[k] = JSON.stringify(j); e.api.nachholen();
eq('Timer holt nach', [e.mails.length, Object.keys(e.props).length], [2, 0]);

e = start(); r = e.post(base);
eq('alte Website + neues Skript: wie bisher', [r.ok, r.pending, e.guests(), e.mails.length], [true, undefined, 2, 2]);
e = start(); r = e.post({ ...base, attending: 'no', persons: [], cake: false, cakeKind: '', absName: 'Eva Meier', rid: 'n', defer: true }); e.api.nachholen();
eq('Absage', [table(e.ss.getSheetByName('Alle Gäste'))[0].Status, e.mails.length], ['Absage', 2]);
if (process.argv[2]) { e = start(process.argv[2]); r = e.post({ ...base, rid: 'x', defer: true });
  eq('neue Website + altes Skript: wie bisher', [r.ok, r.pending, e.n(), e.guests(), e.mails.length], [true, undefined, 1, 2, 2]); }
console.error = err;
console.log(fails ? `${fails} von ${checks} FEHLGESCHLAGEN` : `Alle ${checks} Prüfungen bestanden`);
process.exitCode = fails ? 1 : 0;
