// Prüft die Regeln des Investitionsantrags (investition.js) ohne Browser.
// Aufruf: node tests/test-investition.mjs
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const HIER = path.dirname(fileURLToPath(import.meta.url));
const lies = n => fs.readFileSync(path.join(HIER, '..', n), 'utf8');
let fehler = 0;
const pruefe = (ok, text) => { console.log(`  ${ok ? 'ok  ' : 'FEHL'}  ${text}`); if (!ok) fehler++; };

const k = vm.createContext({ module: { exports: {} } });
vm.runInContext(lies('investition.js'), k, { filename: 'investition.js' });
const I = k.module.exports;
const namen = arr => arr.map(s => s.label).join(', ');

console.log('Genehmigungsweg nach Betrag');
pruefe(namen(I.invStufenFuer(5000)) === 'Fachbereichsleitung, Werkleitung, Kaufmännische Leitung, Controlling', 'unter 10.000 €: vier Stufen');
pruefe(namen(I.invStufenFuer(10000)) === 'Fachbereichsleitung, Werkleitung, Kaufmännische Leitung, Geschäftsführung, Controlling', 'ab 10.000 €: mit Geschäftsführung');
pruefe(I.invStufenFuer(25000).length === 6 && I.invStufenFuer(24999.99).length === 5, 'ab 25.000 €: zusätzlich Holding');
pruefe(I.invStartStatus() === 'In Genehmigung (Fachbereichsleitung)', 'ein neuer Antrag beginnt bei der Fachbereichsleitung');

console.log('Weiter nach einer Genehmigung');
pruefe(I.invNachGenehmigung('In Genehmigung (Kaufmännische Leitung)', 8000) === 'In Genehmigung (Controlling)', 'unter 10.000 € von der kaufmännischen Leitung direkt zum Controlling');
pruefe(I.invNachGenehmigung('In Genehmigung (Kaufmännische Leitung)', 12000) === 'In Genehmigung (Geschäftsführung)', 'ab 10.000 € zur Geschäftsführung');
pruefe(I.invNachGenehmigung('In Genehmigung (Geschäftsführung)', 12000) === 'In Genehmigung (Controlling)', 'unter 25.000 € ohne Holding');
pruefe(I.invNachGenehmigung('In Genehmigung (Geschäftsführung)', 30000) === 'In Genehmigung (Holding)', 'ab 25.000 € zur Holding');
pruefe(I.invNachGenehmigung('In Genehmigung (Controlling)', 30000) === 'Genehmigt', 'nach dem Controlling genehmigt');
pruefe(I.invNachGenehmigung('Nicht genehmigt (Werkleitung)', 30000) === null && I.invNachGenehmigung('Genehmigt', 1) === null, 'abgeschlossene Anträge gehen nicht weiter');

console.log('Weg mit Zuständen');
const w = I.invWeg('In Genehmigung (Werkleitung)', 30000).map(s => s.zustand).join();
pruefe(w === 'erledigt,aktuell,kommend,kommend,kommend,kommend', 'laufender Antrag: erledigt, aktuell, kommend');
const wAb = I.invWeg('Nicht genehmigt (Kaufmännische Leitung)', 5000).map(s => s.zustand).join();
pruefe(wAb === 'erledigt,erledigt,abgelehnt,entfaellt', 'abgelehnt: die folgenden Stufen entfallen');
pruefe(I.invWeg('Bestellt', 12000).every(s => s.zustand === 'erledigt'), 'bestellt: alle Stufen erledigt');
pruefe(I.invGruppe('In Genehmigung (Holding)') === 'offen' && I.invGruppe('Abgenommen') === 'umgesetzt' && I.invGruppe('Nicht genehmigt (Holding)') === 'abgelehnt', 'Statusgruppen');

console.log('Eingaben prüfen');
const gut = { Abteilung: 'Instandhaltung', EigenstaendigNutzbar: 'ja', WesentlicheVerbesserung: 'nein', ImInvestitionsplan: 'Ja',
  ArtDerInvestition: 'Ersatz', Title: 'Ersatz Sandmischer', Beschreibung: 'Alt, defekt', GeplanterBeginn: '2027-01-10',
  GeplanteFertigstellung: '2027-03-31', Ausgaben: '18.500,50', Zahlung1bis3: '50', Zahlung4bis6: '50', Zahlung7bis12: '' };
const amort = { amort: [{ name: 'Amortisation.xlsx' }], angebot: [{ name: 'Angebot A.pdf' }] };
pruefe(I.invPruefen(gut, amort).length === 0, 'vollständiger Antrag ohne Fehler');
pruefe(I.invPruefen(gut, { amort: [] }).some(f => f.includes('Amortisationsrechnung')), 'ohne Amortisationsrechnung: Fehler');
pruefe(I.invPruefen(gut, { amort: [{ name: 'Rechnung.pdf' }] }).some(f => f.includes('Excel')), 'Amortisationsrechnung muss Excel sein');
pruefe(I.invPruefen({ ...gut, Zahlung7bis12: '10' }, amort).some(f => f.includes('110 %')), 'Zahlungsanteile über 100 % werden gemeldet');
pruefe(I.invPruefen({ ...gut, GeplanteFertigstellung: '2026-12-01' }, amort).some(f => f.includes('vor dem Beginn')), 'Fertigstellung vor Beginn');
pruefe(I.invPruefen({ ...gut, Title: ' ', EigenstaendigNutzbar: '' }, amort).length === 2, 'fehlende Pflichtfelder werden einzeln genannt');

console.log('Zahlen und Felder');
pruefe(I.invZahl('18.500,50') === 18500.5 && I.invZahl('18500.50') === 18500.5 && I.invZahl('18.500') === 18500 && I.invZahl('25000 €') === 25000 && I.invZahl('') === null,
  'Beträge in deutscher und englischer Schreibweise');
const f = I.invFelder(gut);
pruefe(f.Status === 'In Genehmigung (Fachbereichsleitung)' && f.Ausgaben === 18500.5 && f.Zahlung1bis3 === 50 && !('Zahlung7bis12' in f) && f.Title === 'Ersatz Sandmischer',
  'Felder für SharePoint mit Startstatus, Zahlen als Zahl, leere Felder weggelassen');

console.log('Verlauf');
const z = I.invVerlaufZeile('Werkleitung', 'nicht genehmigt', 'Test; Person', 'zu teuer; bitte zweites Angebot\nholen', '2026-12-08T10:00:00Z');
const v = I.invVerlaufLesen(['2026-12-01T08:00:00Z;Antrag;eingereicht;A;', z].join('\n'));
pruefe(v.length === 2 && v[1].stufe === 'Werkleitung' && v[1].person === 'Test, Person' && v[1].kommentar === 'zu teuer; bitte zweites Angebot holen',
  'Zeilen lesen, Semikolon im Kommentar bleibt, Zeilenumbruch wird Leerzeichen');

console.log('Einbindung');
const app = lies('app.js'), html = lies('index.html'), wf = lies('.github/workflows/pruefung.yml'), ps = lies('scripts/investition-liste-zai.ps1');
pruefe(html.includes('data-view="investition" style="display:none"') && html.includes('id="view-investition"') && html.includes('src="investition.js?v=lokal"'), 'Reiter, Ansicht und Skript in index.html');
pruefe(app.includes("setVis('investition', isAdmin() && !!WERK.investition)") && app.includes("if (view === 'investition' && !(isAdmin() && WERK.investition)) view = 'mine';"), 'Reiter nur für den Admin im Werk mit Investitionen');
pruefe(/zai: \{[^}]*investition: false/.test(app) && !/shb: \{[^}]*investition: true/.test(app), 'Investitionen vorerst nirgends sichtbar, Schalter in ZAI');
pruefe(wf.includes('steuerung.js investition.js style.css') && wf.includes('test-investition.mjs'), 'investition.js wird geprüft und veröffentlicht');
const stufenPs = (ps.match(/\$STUFEN = @\(([^)]*)\)/) || [])[1] || '';
pruefe(stufenPs.split(',').map(x => x.trim().replace(/'/g, '')).join(', ') === I.INV_STUFEN.map(s => s.label).join(', '), 'Listen-Skript und App kennen dieselben Stufen');
pruefe(['Ersatz', 'Rationalisierung', 'Kapazitätserweiterung', 'Umwelt oder Arbeitssicherheit', 'Qualität'].every(a => ps.includes(`'${a}'`)), 'Listen-Skript hat alle Arten der Investition');

console.log(fehler ? `\n${fehler} Prüfung(en) fehlgeschlagen.` : '\nAlle Prüfungen bestanden.');
process.exit(fehler ? 1 : 0);
