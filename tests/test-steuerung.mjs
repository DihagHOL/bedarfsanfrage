// Prüft die Auswertung im Reiter Steuerung (steuerung.js) ohne Browser.
// Aufruf: node tests/test-steuerung.mjs
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const HIER = path.dirname(fileURLToPath(import.meta.url));
const lies = n => fs.readFileSync(path.join(HIER, '..', n), 'utf8');
let fehler = 0;
const pruefe = (ok, text) => { console.log(`  ${ok ? 'ok  ' : 'FEHL'}  ${text}`); if (!ok) fehler++; };

const k = vm.createContext({ module: { exports: {} } });
vm.runInContext(lies('steuerung.js'), k, { filename: 'steuerung.js' });
const { stKennzahlen, stGruppe } = k.module.exports;

const jetzt = Date.parse('2026-12-07T12:00:00Z');
const tag = 864e5;
const a = (status, preis, vorTagen, extra = {}) => ({ status, preis, erstellt: jetzt - vorTagen * tag, ...extra });
const items = [
  a('Bestellt', 1000, 10, { ist: 1100, Warengruppe: '4320 – Ersatzteile', Lieferant: 'A' }),
  a('Bestellt', 3000, 9, { ist: 2700, Warengruppe: '4001 – Schrott', Lieferant: 'B' }),
  a('Freigegeben', 500, 3, { Warengruppe: '4320 – Ersatzteile', Lieferant: 'A' }),
  a('In Prüfung (Controlling)', 200, 20, { Warengruppe: '2000 – Büro' }),
  a('In Prüfung (Einkauf)', 50, 1),
  a('', 80, 0.5),
  a('Abgelehnt', 9000, 5),
  a('Zurückgezogen', 10, 4),
  a('Bestellt', 99999, 40, { archiv: true }),
];
const h = {
  status: i => i.status, preis: i => i.preis, istPreis: i => i.ist || 0, feld: (i, f) => i[f],
  archiv: i => !!i.archiv, ueberfaellig: i => i.status.includes('Einkauf') || i.status === '', erstellt: i => i.erstellt,
  stufen: i => ['Einkauf', ...(i.preis >= 1500 ? ['Werkleitung'] : [])],
};

console.log('Statusgruppen');
pruefe(stGruppe('') === 'einkauf' && stGruppe('In Prüfung (Einkauf)') === 'einkauf' && stGruppe('Genehmigt (Einkauf)') === 'einkauf', 'Eingereicht und Einkauf-Stufen sind „beim Einkauf“');
pruefe(stGruppe('In Prüfung (strategische Einkauf)') === 'strategisch', 'strategischer Einkauf gehört nicht zum Einkauf');
pruefe(stGruppe('Automatisch erstellter Entwurf') === 'entwurf' && stGruppe('Erledigt (ohne Bestellung)') === 'ohne', 'Entwurf und Erledigt ohne Bestellung');

console.log('Kennzahlen');
const r = stKennzahlen(items, h, jetzt, 0);
pruefe(r.anzahl === 8, 'Archiv-Anfragen zählen nicht mit');
pruefe(r.bestellt.n === 2 && r.bestellt.vol === 4000 && r.freigegeben.n === 1, 'bestellt und freigegeben mit Volumen');
pruefe(r.inFreigabe === 1 && r.beimEinkauf.n === 2 && r.ueberfaellig === 2, 'in der Freigabe, beim Einkauf, überfällig');
pruefe(Math.abs(r.bestellquote - 0.5) < 1e-9 && Math.abs(r.ablehnquote - 0.25) < 1e-9, 'Bestell- und Ablehnungsquote der abgeschlossenen Anfragen');
pruefe(Math.abs(r.preisAbweichung - (3800 / 4000 - 1)) < 1e-9 && r.preisBasis === 2, 'Preisabweichung tatsächlich gegen geschätzt');
pruefe(r.warengruppen[0].label === '4001 – Schrott' && !r.warengruppen.some(w => w.vol === 9000), 'Warengruppen nach Volumen, ohne abgelehnte');
pruefe(r.lieferanten.map(l => l.label).join() === 'B,A' && r.lieferanten[1].vol === 1500, 'Lieferanten aus Freigaben und Bestellungen');
pruefe(r.alter.map(x => x.n).join() === '2,1,0,1', 'offene Anfragen nach Alter');
pruefe(r.eingang.reduce((s, w) => s + w.n, 0) === 8 && r.eingang.every((w, i) => !i || w.woche > r.eingang[i - 1].woche), 'Eingang je Woche ohne Lücken, alle gezählt');
pruefe(r.stufen.find(s => s.label === 'Werkleitung').n === 1 && r.stufenBasis === 6, 'benötigte Freigabestufen');
const r7 = stKennzahlen(items, h, jetzt, 7);
pruefe(r7.anzahl === 5, 'Zeitraum letzte 7 Tage');

console.log('Einbindung');
const app = lies('app.js'), html = lies('index.html'), wf = lies('.github/workflows/pruefung.yml');
pruefe(html.includes('data-view="steuerung" style="display:none"') && html.includes('id="view-steuerung"') && html.includes('src="steuerung.js?v=lokal"'), 'Reiter, Ansicht und Skript in index.html');
pruefe(app.includes("setVis('steuerung', isAdmin())") && app.includes("if (view === 'steuerung' && !isAdmin()) view = 'mine';"), 'Reiter nur für den Admin');
pruefe(wf.includes('sammelimport.js steuerung.js style.css'), 'steuerung.js wird veröffentlicht');

console.log(fehler ? `\n${fehler} Prüfung(en) fehlgeschlagen.` : '\nAlle Prüfungen bestanden.');
process.exit(fehler ? 1 : 0);
