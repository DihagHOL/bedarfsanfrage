'use strict';
/**
 * BPMN-Generator: Bedarfsanfrage (DIHAG SHB)
 * ==========================================
 * Erzeugt die fünf Modelle der Bedarfsanfrage im **Hausschema des RMS**
 * (rms.dihag.de): den Hauptprozess, drei eingebundene Unterprozesse
 * (Anfrage erfassen, Anfrage prüfen und entscheiden, Freigabelauf) und den
 * Auto-Entwurf, der mit einer Uhrzeit beginnt und deshalb ein eigener
 * Prozess ist (R1: genau ein Auslöser).
 *
 * Die Regeln stehen im RMS (`js/prozessschema.js`, R1 bis R10) und gelten für
 * jedes Modell im Haus. `tests/test-prozess.mjs` prüft die erzeugten Dateien.
 *
 * **Führend sind die Modelle im RMS** (sites/ISMS, ISMS Dokumente,
 * Prozesse/SHB). Dieser Generator ist der Weg für den Erstimport und für
 * größere Umbauten. Die Prozess-Seite der App liest die Modelle live aus dem
 * RMS, sobald das Konto Zugriff hat, sonst die Kopie aus docs/bpmn.
 *
 * Der Motor (Raster, Kantenführung, BPMN-DI) ist wörtlich der aus
 * `e-rechnung/scripts/bpmn/generate-bpmn.js` (über `crm`). Zwei Layout-Engines
 * im Haus wären zwei Bildsprachen für dieselbe Sache.
 *
 * Aufruf:  node scripts/bpmn/generate-bpmn.js
 * Ausgabe: docs/bpmn/*.bpmn und docs/bpmn/modelle.json
 * Eingabe: docs/bpmn/rms-ids.json (Datei-Kennungen im RMS)
 *
 * Raster: c = Spalte (von links), r = Zeile innerhalb der Bahn.
 */

const fs = require('fs');
const path = require('path');

/* ── Raster & Maße ─────────────────────────────────────────────────────── */
const COL_W = 170, ROW_H = 120;
const TASK_W = 132, TASK_H = 84, EV = 36, GW = 50;
const POOL_X = 100, POOL_HEAD = 30, LANE_HEAD = 30, POOL_GAP = 70, TOP = 60, BLACKBOX_H = 70;
const CONTENT_X = POOL_X + POOL_HEAD + LANE_HEAD + 20;

/* ── Farben (identisch zur Legende auf der Prozess-Seite der App) ──────── */
const ACTOR = {
  extern: { lane: '#F6F7F9', fill: '#E9ECF0', stroke: '#5B6472' },  // Lieferant
  auto:   { lane: '#F3F8FE', fill: '#D8E8F8', stroke: '#17509E' },  // Power Automate, GitHub Actions
  api:    { lane: '#F8F5FD', fill: '#E6DDF7', stroke: '#5B3FA8' },  // (hier ungenutzt)
  archiv: { lane: '#F1FAF8', fill: '#D2EEE8', stroke: '#0F766E' },  // (hier ungenutzt)
  mensch: { lane: '#FFF8F1', fill: '#FFE3C8', stroke: '#C2410C' },  // Antragsteller, Einkauf, Genehmiger
  app:    { lane: '#F3F6FB', fill: '#DCE5F2', stroke: '#1A2644' },  // Bedarfsanfrage-App
  erp:    { lane: '#F7F7F6', fill: '#E6E6E4', stroke: '#424241' },  // (hier ungenutzt)
};
const TONE = {
  ok:   { fill: '#DDF3E4', stroke: '#1E7B3A' },
  warn: { fill: '#FFF1CC', stroke: '#A65F00' },
  err:  { fill: '#FDE2E1', stroke: '#B42318' },
  gate: { fill: '#FFF8DB', stroke: '#8A6100' },
  plan: { fill: '#F1F1F3', stroke: '#8A8F98' },
};

/* ── Elementarten (Hausschema: Aufgaben sind 👤 user, ⚙ service oder ✋ manual) ── */
const KIND = {
  start:       { tag: 'startEvent',  size: 'ev' },
  msgStart:    { tag: 'startEvent',  size: 'ev', def: 'message' },
  timerStart:  { tag: 'startEvent',  size: 'ev', def: 'timer' },
  end:         { tag: 'endEvent',    size: 'ev' },
  errEnd:      { tag: 'endEvent',    size: 'ev', def: 'error' },
  boundaryErr: { tag: 'boundaryEvent', size: 'ev', def: 'error' },
  service:     { tag: 'serviceTask', size: 'task' },
  user:        { tag: 'userTask',    size: 'task' },
  manual:      { tag: 'manualTask',  size: 'task' },
  call:        { tag: 'callActivity', size: 'task' },
  gw:          { tag: 'exclusiveGateway', size: 'gw' },
  gwInc:       { tag: 'inclusiveGateway', size: 'gw' },
  gwPar:       { tag: 'parallelGateway',  size: 'gw' },
};

const R = b => b.x + b.w, B = b => b.y + b.h, CX = b => b.x + b.w / 2, CY = b => b.y + b.h / 2;
const rnd = v => Math.round(v);
const isGw = n => KIND[n.k].size === 'gw';
const sizeOf = k => (KIND[k].size === 'ev' ? [EV, EV] : KIND[k].size === 'gw' ? [GW, GW] : [TASK_W, TASK_H]);
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function colorOf(n, actor) {
  if (n.tone) return TONE[n.tone];
  if (n.k === 'start' || n.k === 'msgStart' || n.k === 'timerStart' || n.k === 'end') return TONE.ok;
  if (n.k === 'errEnd' || n.k === 'boundaryErr') return TONE.err;
  if (isGw(n)) return TONE.gate;
  const a = ACTOR[actor] || ACTOR.app;
  return { fill: a.fill, stroke: a.stroke };
}
const colorAttrs = c => (c
  ? ` bioc:stroke="${c.stroke}" bioc:fill="${c.fill}" color:background-color="${c.fill}" color:border-color="${c.stroke}"`
  : '');

/* Kurzschreibweise für Sequenzflüsse: F(von, nach, Beschriftung, Optionen) */
const F = (from, to, name, o) => ({ from, to, name: name || '', o: o || {} });

/* Die Prozess-Seite der App. `modell` wählt den Reiter bzw. das Modell. */
const ANSICHT = 'https://bedarfsanfrage.dihag-extern.com/?ansicht=prozess';

/* Ablage im RMS: Bibliothek „ISMS Dokumente" auf sites/ISMS, Ordner SHB. */
const RMS_ABLAGE = 'Prozesse/SHB';

/* Verknüpfte Regelwerke im RMS. Die Kennungen sind die Listen-IDs in
   `Richtlinien` auf sites/IT, dieselben, die `rms.dihag.de/?richtlinie=<id>`
   öffnet. R9 verlangt mindestens eine je Modell. Eine Einkaufs- oder
   Beschaffungsrichtlinie gibt es im RMS noch nicht; die Wertgrenzen stehen
   bisher nur in der App und im Flow. */
const POLICIES = {
  120: 'Konzernfachregelung Prozessmanagement',
  119: 'ISMS-Richtlinie Aufbewahrungsfristen und -pflichten',
  111: 'ISMS-Richtlinie Sichere Softwareentwicklung',
};

/* ═════════════════════════════════════════════════════════════════════════
 *  DIE MODELLE
 * ═════════════════════════════════════════════════════════════════════════ */

const HAUPT = {
  key: 'haupt', file: '01-bedarfsanfrage.bpmn', rmsDatei: 'Bedarfsanfrage.bpmn', tab: 'haupt', haupt: true,
  name: 'Bedarfsanfrage',
  kennung: 'Process_Bedarfsanfrage',
  policies: ['120', '119', '111'],
  neben: ['autoentwurf'],
  doku: 'Ablauf einer Bedarfsanfrage bei SHB von der Erfassung bis zur Bestellung. Der Antragsteller '
      + 'erfasst die Anfrage in der App, gespeichert wird sie in der SharePoint-Liste Bedarfsanfrage auf '
      + 'gruppe_shb. Solange der Einkauf nicht entschieden hat, kann er sie zurückziehen. Öffnet der '
      + 'zuständige Einkauf die Anfrage, setzt die App den Status auf In Prüfung (Einkauf). Der Einkauf '
      + 'genehmigt, lehnt ab oder schließt die Anfrage ohne Bestellung ab, etwa bei einer kostenlosen '
      + 'Leistung. Nach der Genehmigung läuft der Freigabe-Flow in Power Automate. Ist die Anfrage '
      + 'freigegeben, bestellt der Einkauf im ERP und trägt Bestellnummer, Liefertermin und Preis ein. '
      + 'Dann steht sie auf Bestellt. Braucht es keine Bestellung, schließt der Einkauf sie mit Grund ab '
      + '(Erledigt, ohne Bestellung). Anfragen vor dem Produktivstart am 16.11.2026 sind Archiv: grau '
      + 'markiert, weiter bearbeitbar, nie überfällig.',
  pools: [
    {
      id: 'P_Banf', name: 'DIHAG SHB · Bedarfsanfrage', main: true,
      lanes: [
        { id: 'LA', name: 'Antragsteller (Fachbereich)', actor: 'mensch' },
        { id: 'LB', name: 'Bedarfsanfrage-App', actor: 'app' },
        { id: 'LC', name: 'Einkauf', actor: 'mensch' },
        { id: 'LD', name: 'Power Automate', actor: 'auto' },
      ],
      nodes: [
        { id: 'A_start', k: 'start', n: 'Bedarf entsteht', lane: 'LA', c: 0, r: 0 },
        { id: 'A_erf', k: 'call', ref: 'erfassen', n: 'Anfrage erfassen und einreichen', lane: 'LA', c: 1, r: 0 },
        { id: 'A_gw', k: 'gw', n: 'Anfrage zurückziehen?', lane: 'LA', c: 2, r: 0 },
        { id: 'A_zur', k: 'user', n: 'Anfrage in „Meine Anfragen" zurückziehen', lane: 'LA', c: 3, r: 0 },
        { id: 'A_endZur', k: 'end', n: 'Anfrage zurückgezogen', lane: 'LA', c: 4, r: 0, tone: 'plan' },
        { id: 'C_open', k: 'user', n: 'Anfrage im Dashboard oder unter Gemeinsame Anfragen öffnen', lane: 'LC', c: 3, r: 0 },
        { id: 'B_adv', k: 'service', n: 'Status auf In Prüfung (Einkauf) setzen', lane: 'LB', c: 4, r: 0 },
        { id: 'C_pruef', k: 'call', ref: 'pruefen', n: 'Anfrage prüfen und entscheiden', lane: 'LC', c: 5, r: 0 },
        { id: 'C_gw', k: 'gw', n: 'Wie entscheidet der Einkauf?', lane: 'LC', c: 6, r: 0 },
        { id: 'C_endAb', k: 'end', n: 'Vom Einkauf abgelehnt', lane: 'LC', c: 7, r: 1, tone: 'err' },
        { id: 'C_endOhne', k: 'end', n: 'Ohne Bestellung erledigt', lane: 'LC', c: 5, r: 1 },
        { id: 'D_frei', k: 'call', ref: 'freigabe', n: 'Freigabelauf durchlaufen', lane: 'LD', c: 7, r: 0 },
        { id: 'D_gw', k: 'gw', n: 'Freigegeben?', lane: 'LD', c: 8, r: 0 },
        { id: 'D_endAb', k: 'end', n: 'In der Freigabe abgelehnt', lane: 'LD', c: 8, r: 1, tone: 'err' },
        { id: 'C_gw3', k: 'gw', n: 'Bestellung nötig?', lane: 'LC', c: 9, r: 0 },
        { id: 'C_ohne', k: 'user', n: 'Ohne Bestellung abschließen und Grund eintragen', lane: 'LC', c: 10, r: 1 },
        { id: 'C_endOhne2', k: 'end', n: 'Nach der Freigabe ohne Bestellung erledigt', lane: 'LC', c: 11, r: 1 },
        { id: 'C_best', k: 'user', n: 'Bestellung im ERP auslösen', lane: 'LC', c: 10, r: 0 },
        { id: 'C_daten', k: 'user', n: 'Bestellnummer, Liefertermin und Preis eintragen', lane: 'LC', c: 11, r: 0 },
        { id: 'B_best', k: 'service', n: 'Bestellnummer prüfen und Status Bestellt setzen', lane: 'LB', c: 12, r: 0 },
        { id: 'B_end', k: 'end', n: 'Bedarf bestellt', lane: 'LB', c: 13, r: 0 },
      ],
      flows: [
        F('A_start', 'A_erf'),
        F('A_erf', 'A_gw'),
        F('A_gw', 'A_zur', 'ja'),
        F('A_gw', 'C_open', 'nein'),
        F('A_zur', 'A_endZur'),
        F('C_open', 'B_adv'),
        F('B_adv', 'C_pruef'),
        F('C_pruef', 'C_gw'),
        F('C_gw', 'D_frei', 'genehmigt'),
        F('C_gw', 'C_endAb', 'abgelehnt'),
        F('C_gw', 'C_endOhne', 'ohne Bestellung'),
        F('D_frei', 'D_gw'),
        F('D_gw', 'C_gw3', 'ja'),
        F('D_gw', 'D_endAb', 'nein'),
        F('C_gw3', 'C_best', 'ja'),
        F('C_gw3', 'C_ohne', 'nein'),
        F('C_ohne', 'C_endOhne2'),
        F('C_best', 'C_daten'),
        F('C_daten', 'B_best'),
        F('B_best', 'B_end'),
      ],
      annotations: [
        { id: 'An_zur', of: 'A_zur', lane: 'LA', c: 3, r: 1, w: 220, h: 62,
          text: 'Geht nur, solange der Einkauf nicht entschieden hat (Eingereicht oder In Prüfung Einkauf). Die App setzt den Status Zurückgezogen.' },
        { id: 'An_open', of: 'C_open', lane: 'LC', c: 3, r: 1, w: 200, h: 62,
          text: 'Keine Mail bei neuen Anfragen. Ab 48 Std offen markiert die App rot, Anfragen vor dem 16.11.2026 nicht.' },
        { id: 'An_adv', of: 'B_adv', lane: 'LB', c: 4, r: 1, w: 150, h: 62,
          text: 'Nur beim zuständigen Einkauf. Ein Auto-Entwurf wandert genauso in die Prüfung.' },
      ],
    },
    { id: 'P_Lief', name: 'Lieferant', actor: 'extern', blackbox: true },
  ],
  messages: [
    { from: 'C_best', to: 'P_Lief', name: 'Bestellung' },
  ],
};

const ERFASSEN = {
  key: 'erfassen', file: '01a-anfrage-erfassen.bpmn', rmsDatei: 'Bedarfsanfrage-Erfassen.bpmn', tab: 'haupt', von: 'haupt',
  name: 'Anfrage erfassen und einreichen',
  kennung: 'Process_Bedarfsanfrage_Erfassen',
  policies: ['120', '119'],
  doku: 'Der Antragsteller erfasst den Bedarf im Assistenten der App, als Einzelanfrage oder als '
      + 'Sammelanfrage mit mehreren Positionen. Favoriten und Wiedervorlagen füllen den Assistenten vor. '
      + 'Aus Menge und Einzelpreis rechnet die App das Bestellvolumen und zeigt den Genehmigungsweg nach '
      + 'Regelwerk. Ab 500 € verlangt das Regelwerk Angebote, beim Lead-Buyer-Abschluss entfällt die '
      + 'Pflicht. Als Liefertermin gibt er an, bis wann die Ware im Werk sein muss. Einen wiederkehrenden '
      + 'Bedarf kreuzt er im letzten Schritt an und nennt das Datum der neuen Anfrage. Mit dem Einreichen '
      + 'speichert die App die Anfrage mit dem Status Eingereicht.',
  pools: [
    {
      id: 'P_Erf', name: 'DIHAG SHB · Anfrage erfassen', main: true,
      lanes: [
        { id: 'LA', name: 'Antragsteller (Fachbereich)', actor: 'mensch' },
        { id: 'LB', name: 'Bedarfsanfrage-App', actor: 'app' },
      ],
      nodes: [
        { id: 'A_start', k: 'start', n: 'Bedarf soll angefragt werden', lane: 'LA', c: 0, r: 0, lp: 'above' },
        { id: 'A_gw1', k: 'gw', n: 'Mehrere Positionen?', lane: 'LA', c: 1, r: 0 },
        { id: 'A_einzel', k: 'user', n: 'Einzelanfrage erfassen', lane: 'LA', c: 2, r: 0 },
        { id: 'A_sammel', k: 'user', n: 'Sammelanfrage mit Positionen erfassen', lane: 'LA', c: 2, r: 1 },
        { id: 'A_besch', k: 'user', n: 'Beschaffung, Lieferant und Abteilung angeben', lane: 'LA', c: 3, r: 0 },
        { id: 'B_vol', k: 'service', n: 'Bestellvolumen und Genehmigungsweg anzeigen', lane: 'LB', c: 4, r: 0 },
        { id: 'A_gw2', k: 'gw', n: 'Angebote nötig?', lane: 'LA', c: 5, r: 0 },
        { id: 'A_ang', k: 'user', n: 'Vorhandene Angebote anhängen', lane: 'LA', c: 6, r: 1 },
        { id: 'A_send', k: 'user', n: 'Zusammenfassung prüfen und einreichen', lane: 'LA', c: 7, r: 0 },
        { id: 'B_save', k: 'service', n: 'Anfrage mit Status Eingereicht speichern', lane: 'LB', c: 8, r: 0 },
        { id: 'B_end', k: 'end', n: 'Anfrage eingereicht', lane: 'LB', c: 9, r: 0 },
      ],
      flows: [
        F('A_start', 'A_gw1'),
        F('A_gw1', 'A_einzel', 'nein'),
        F('A_gw1', 'A_sammel', 'ja'),
        F('A_einzel', 'A_besch'),
        F('A_sammel', 'A_besch'),
        F('A_besch', 'B_vol'),
        F('B_vol', 'A_gw2'),
        F('A_gw2', 'A_ang', 'ja'),
        F('A_gw2', 'A_send', 'nein'),
        F('A_ang', 'A_send'),
        F('A_send', 'B_save'),
        F('B_save', 'B_end'),
      ],
      annotations: [
        { id: 'An_fav', of: 'A_start', lane: 'LA', c: 0, r: 1, w: 150, h: 62,
          text: 'Favoriten und Wiedervorlagen füllen den Assistenten vor.' },
        { id: 'An_ang', of: 'B_vol', lane: 'LB', c: 4, r: 1, w: 200, h: 62,
          text: 'Der Genehmigungsweg nennt die Angebote nach Regelwerk: ab 500 € 2 bis 5, beim Lead-Buyer-Abschluss keine.' },
        { id: 'An_save', of: 'B_save', lane: 'LB', c: 8, r: 1, w: 200, h: 62,
          text: 'Mit Haken „wiederkehrender Bedarf" und Datum merkt die App die Anfrage für den Auto-Entwurf vor. Nicht der Liefertermin.' },
      ],
    },
  ],
  messages: [],
};

const PRUEFEN = {
  key: 'pruefen', file: '01b-anfrage-pruefen.bpmn', rmsDatei: 'Bedarfsanfrage-Einkaufsprüfung.bpmn', tab: 'haupt', von: 'haupt',
  name: 'Anfrage prüfen und entscheiden',
  kennung: 'Process_Bedarfsanfrage_Einkauf',
  policies: ['120', '119'],
  doku: 'Der Einkauf prüft die Anfrage in der App. Zuständig ist, wem die Warengruppe in der '
      + 'Zugriffssteuerung zugeordnet ist, ohne Zuordnung sind es alle Einkäufer. Ein Einkäufer kann die '
      + 'Anfrage für sich reservieren oder einem Kollegen zuteilen, beides gilt bis zum Abschluss. Wer nur '
      + 'Zugeteiltes bearbeitet, etwa ein Auszubildender, prüft nur die ihm zugeteilten Anfragen. Fehlen '
      + 'Angebote nach Regelwerk, holt der Einkauf sie beim Lieferanten ein und hängt sie an. Bei einem '
      + 'Lead-Buyer-Abschluss setzt er das Kennzeichen. Danach genehmigt er, lehnt mit Grund ab oder schließt '
      + 'die Anfrage mit Grund ohne Bestellung ab, etwa bei einer kostenlosen Leistung. Die App speichert '
      + 'Status und Entscheider. Eine Mail geht dabei nicht raus, der Antragsteller sieht das Ergebnis in '
      + 'Meine Anfragen.',
  pools: [
    {
      id: 'P_Pruef', name: 'DIHAG SHB · Anfrage prüfen und entscheiden', main: true,
      lanes: [
        { id: 'LA', name: 'Einkauf', actor: 'mensch' },
        { id: 'LB', name: 'Bedarfsanfrage-App', actor: 'app' },
      ],
      nodes: [
        { id: 'A_start', k: 'start', n: 'Anfrage steht auf In Prüfung (Einkauf)', lane: 'LA', c: 0, r: 0 },
        { id: 'A_res', k: 'user', n: 'Anfrage reservieren oder zuteilen und Angaben prüfen', lane: 'LA', c: 1, r: 0 },
        { id: 'A_gw1', k: 'gw', n: 'Angebote vollständig?', lane: 'LA', c: 2, r: 0 },
        { id: 'A_ang', k: 'user', n: 'Angebote beim Lieferanten einholen und anhängen', lane: 'LA', c: 3, r: 1 },
        { id: 'A_bew', k: 'user', n: 'Bedarf, Preis und Lieferant bewerten, Lead-Buyer kennzeichnen', lane: 'LA', c: 4, r: 0 },
        { id: 'A_gw2', k: 'gw', n: 'Wie entscheidet der Einkauf?', lane: 'LA', c: 5, r: 0 },
        { id: 'A_ohne', k: 'user', n: 'Ohne Bestellung abschließen und Grund eintragen', lane: 'LA', c: 6, r: 1 },
        { id: 'A_endOhne', k: 'end', n: 'Erledigt (ohne Bestellung)', lane: 'LA', c: 7, r: 1 },
        { id: 'A_grund', k: 'user', n: 'Ablehnungsgrund eintragen', lane: 'LA', c: 6, r: 0 },
        { id: 'B_ok', k: 'service', n: 'Status Genehmigt (Einkauf) speichern', lane: 'LB', c: 6, r: 0 },
        { id: 'B_endOk', k: 'end', n: 'Vom Einkauf genehmigt', lane: 'LB', c: 7, r: 0 },
        { id: 'B_ab', k: 'service', n: 'Status Abgelehnt mit Grund speichern', lane: 'LB', c: 7, r: 1 },
        { id: 'B_endAb', k: 'end', n: 'Vom Einkauf abgelehnt', lane: 'LB', c: 8, r: 1, tone: 'err' },

      ],
      flows: [
        F('A_start', 'A_res'),
        F('A_res', 'A_gw1'),
        F('A_gw1', 'A_bew', 'ja'),
        F('A_gw1', 'A_ang', 'nein'),
        F('A_ang', 'A_bew'),
        F('A_bew', 'A_gw2'),
        F('A_gw2', 'B_ok', 'genehmigen'),
        F('A_gw2', 'A_grund', 'ablehnen'),
        F('A_gw2', 'A_ohne', 'ohne Bestellung'),
        F('B_ok', 'B_endOk'),
        F('A_grund', 'B_ab'),
        F('B_ab', 'B_endAb'),
        F('A_ohne', 'A_endOhne'),
      ],
      annotations: [
        { id: 'An_zust', of: 'A_res', lane: 'LA', c: 1, r: 1, w: 150, h: 62,
          text: 'Zuständig ist, wem die Warengruppe zugeordnet ist. Reservierung und Zuteilung gelten bis zum Abschluss.' },
        { id: 'An_mail', of: 'A_grund', lane: 'LA', c: 7, r: 0, w: 150, h: 62,
          text: 'Keine Mail. Der Antragsteller sieht Status und Grund in Meine Anfragen.' },
      ],
    },
    { id: 'P_Lief', name: 'Lieferant', actor: 'extern', blackbox: true },
  ],
  messages: [
    { from: 'A_ang', to: 'P_Lief', name: 'Angebotsanfrage' },
  ],
};

const FREIGABE = {
  key: 'freigabe', file: '02-freigabelauf.bpmn', rmsDatei: 'Bedarfsanfrage-Freigabelauf.bpmn', tab: 'haupt', von: 'haupt',
  name: 'Freigabelauf (Power Automate)',
  kennung: 'Process_Bedarfsanfrage_Freigabelauf',
  policies: ['120', '119'],
  doku: 'Power-Automate-Flow „Bedarfsanfragen SHB". Er startet nur, wenn eine Anfrage auf Genehmigt '
      + '(Einkauf) steht, andere Änderungen lösen ihn nicht aus. Fehlt der geschätzte Preis, gibt er die '
      + 'Anfrage zurück an den Einkauf (Status In Prüfung (Einkauf)) und schreibt dem, der genehmigt hat, '
      + 'eine Mail. Eine Freigabe startet dann nicht. Das Controlling prüft indirektes Material und die Warengruppen 2000, 4333 bis '
      + '4338 und 4340, die Werkleitung ab 1.500 € '
      + 'Bestellvolumen, der strategische Einkauf ab 10.000 € und nur ohne Lead-Buyer-Abschluss. Jede '
      + 'Stufe bekommt eine Genehmigung in Teams und per Mail, die erste Antwort zählt. Die Genehmigung '
      + 'enthält die Positionen und die Angebote als Anhang (Dateien über etwa 4 MB nur über den Link in '
      + 'die App). Vor Werkleitung und strategischem Einkauf holt der Flow die Angebote neu, damit auch '
      + 'nachgereichte dabei sind. Bei Ablehnung '
      + 'setzt der Flow den Status Abgelehnt, sonst Freigegeben, und schreibt dem Antragsteller in beiden '
      + 'Fällen eine Mail.',
  pools: [
    {
      id: 'P_Frei', name: 'DIHAG SHB · Freigabelauf', main: true,
      lanes: [
        { id: 'LA', name: 'Power Automate (Flow Bedarfsanfragen SHB)', actor: 'auto' },
        { id: 'LB', name: 'Controlling', actor: 'mensch' },
        { id: 'LC', name: 'Werkleitung', actor: 'mensch' },
        { id: 'LD', name: 'Strategischer Einkauf', actor: 'mensch' },
      ],
      nodes: [
        { id: 'A_start', k: 'start', n: 'Status steht auf Genehmigt (Einkauf)', lane: 'LA', c: 0, r: 0 },
        { id: 'A_gw0', k: 'gw', n: 'Geschätzter Preis eingetragen?', lane: 'LA', c: 1, r: 0 },
        { id: 'A_zur', k: 'service', n: 'An den Einkauf zurückgeben, Mail schicken', lane: 'LA', c: 1, r: 1 },
        { id: 'A_endZur', k: 'end', n: 'Zurück an Einkauf, Preis fehlt', lane: 'LA', c: 1, r: 2, tone: 'err' },
        { id: 'A_hol', k: 'service', n: 'Angebote und Positionen holen', lane: 'LA', c: 2, r: 0 },
        { id: 'A_gw1', k: 'gw', n: 'Prüft das Controlling?', lane: 'LA', c: 3, r: 0 },
        { id: 'A_ctrl', k: 'service', n: 'Controlling um Freigabe bitten', lane: 'LA', c: 4, r: 0 },
        { id: 'B_pruef', k: 'user', n: 'Anfrage prüfen', lane: 'LB', c: 5, r: 0 },
        { id: 'B_gw', k: 'gw', n: 'Vom Controlling freigegeben?', lane: 'LB', c: 6, r: 0 },
        { id: 'A_gw2', k: 'gw', n: 'Ab 1.500 € Bestellvolumen?', lane: 'LA', c: 7, r: 0 },
        { id: 'A_ang1', k: 'service', n: 'Angebote neu holen', lane: 'LA', c: 8, r: 0 },
        { id: 'A_wl', k: 'service', n: 'Werkleitung um Freigabe bitten', lane: 'LA', c: 9, r: 0 },
        { id: 'C_pruef', k: 'user', n: 'Bestellvolumen prüfen', lane: 'LC', c: 10, r: 0 },
        { id: 'C_gw', k: 'gw', n: 'Von der Werkleitung freigegeben?', lane: 'LC', c: 11, r: 0 },
        { id: 'A_gw3', k: 'gw', n: 'Ab 10.000 € und ohne Lead-Buyer-Abschluss?', lane: 'LA', c: 12, r: 0 },
        { id: 'A_ang2', k: 'service', n: 'Angebote neu holen', lane: 'LA', c: 13, r: 0 },
        { id: 'A_se', k: 'service', n: 'Strategischen Einkauf um Freigabe bitten', lane: 'LA', c: 14, r: 0 },
        { id: 'D_pruef', k: 'user', n: 'Konzernrahmen prüfen', lane: 'LD', c: 15, r: 0 },
        { id: 'D_gw', k: 'gw', n: 'Vom strategischen Einkauf freigegeben?', lane: 'LD', c: 16, r: 0 },
        { id: 'A_frei', k: 'service', n: 'Freigeben und Antragsteller benachrichtigen', lane: 'LA', c: 17, r: 0 },
        { id: 'A_endOk', k: 'end', n: 'Freigegeben', lane: 'LA', c: 18, r: 0 },
        { id: 'A_ab', k: 'service', n: 'Ablehnen und Antragsteller benachrichtigen', lane: 'LA', c: 17, r: 1 },
        { id: 'A_endAb', k: 'end', n: 'Abgelehnt', lane: 'LA', c: 18, r: 1, tone: 'err' },
      ],
      flows: [
        F('A_start', 'A_gw0'),
        F('A_gw0', 'A_hol', 'ja'),
        F('A_hol', 'A_gw1'),
        F('A_gw0', 'A_zur', 'nein'),
        F('A_zur', 'A_endZur'),
        F('A_gw1', 'A_ctrl', 'ja'),
        F('A_gw1', 'A_gw2', 'nein', { via: 'above' }),
        F('A_ctrl', 'B_pruef'),
        F('B_pruef', 'B_gw'),
        F('B_gw', 'A_gw2', 'ja'),
        F('B_gw', 'A_ab', 'nein'),
        F('A_gw2', 'A_ang1', 'ja'),
        F('A_ang1', 'A_wl'),
        F('A_gw2', 'A_frei', 'nein', { via: 'below' }),
        F('A_wl', 'C_pruef'),
        F('C_pruef', 'C_gw'),
        F('C_gw', 'A_gw3', 'ja'),
        F('C_gw', 'A_ab', 'nein'),
        F('A_gw3', 'A_ang2', 'ja'),
        F('A_ang2', 'A_se'),
        F('A_gw3', 'A_frei', 'nein', { via: 'below' }),
        F('A_se', 'D_pruef'),
        F('D_pruef', 'D_gw'),
        F('D_gw', 'A_frei', 'ja'),
        F('D_gw', 'A_ab', 'nein'),
        F('A_frei', 'A_endOk'),
        F('A_ab', 'A_endAb'),
      ],
      annotations: [
        { id: 'An_ctrl', of: 'A_gw1', lane: 'LA', c: 3, r: 1, w: 130, h: 76,
          text: 'Ja bei indirektem Material und den Warengruppen 2000, 4333 bis 4338 und 4340.' },
        { id: 'An_appr', of: 'A_ctrl', lane: 'LA', c: 4, r: 1, w: 150, h: 100,
          text: 'Setzt den Status In Prüfung und schickt die Genehmigung mit Positionen und Angeboten in Teams und per Mail. Die erste Antwort zählt.' },
        { id: 'An_hol', of: 'A_hol', lane: 'LA', c: 2, r: 1, w: 150, h: 90,
          text: 'Angebote bis etwa 4 MB je Datei kommen als Anhang in die Genehmigung, größere nur über den Link in die App.' },
        { id: 'An_ang', of: 'A_ang1', lane: 'LA', c: 8, r: 2, w: 150, h: 76,
          text: 'Auch nachgereichte Angebote. Erst wenn alle geladen sind, ersetzt die neue Liste die alte.' },
      ],
    },
  ],
  messages: [],
};

const AUTOENTWURF = {
  key: 'autoentwurf', file: '03-auto-entwurf.bpmn', rmsDatei: 'Bedarfsanfrage-AutoEntwurf.bpmn', tab: 'autoentwurf', haupt: true,
  name: 'Auto-Entwurf (Wiedervorlage)',
  kennung: 'Process_Bedarfsanfrage_AutoEntwurf',
  policies: ['120', '111'],
  doku: 'Für wiederkehrende Bedarfe. Kreuzt der Antragsteller im letzten Schritt „wiederkehrender Bedarf" '
      + 'an und setzt ein Datum, legt ein täglicher Lauf in GitHub Actions an diesem Tag eine Kopie als '
      + 'Entwurf an (Status Automatisch erstellter Entwurf) und leert das Datum an der Vorlage, damit kein '
      + 'zweiter Entwurf entsteht. Abgelehnte und zurückgezogene Anfragen kopiert der Lauf nicht. Öffnet '
      + 'der Einkauf den Entwurf, wandert er wie eine eingereichte Anfrage in die Prüfung.',
  pools: [
    {
      id: 'P_Auto', name: 'DIHAG SHB · Auto-Entwurf', main: true,
      lanes: [
        { id: 'LA', name: 'Automatik (GitHub Actions)', actor: 'auto' },
      ],
      nodes: [
        { id: 'A_start', k: 'timerStart', n: 'Täglich um 6 Uhr', lane: 'LA', c: 0, r: 0, lp: 'above' },
        { id: 'A_suche', k: 'service', n: 'Fällige, nicht abgelehnte Wiedervorlagen suchen', lane: 'LA', c: 1, r: 0 },
        { id: 'A_gw', k: 'gw', n: 'Fällige Anfrage gefunden?', lane: 'LA', c: 2, r: 0 },
        { id: 'A_nichts', k: 'end', n: 'Nichts fällig', lane: 'LA', c: 3, r: 1, tone: 'plan' },
        { id: 'A_kopie', k: 'service', n: 'Kopie als Entwurf anlegen', lane: 'LA', c: 3, r: 0 },
        { id: 'A_leeren', k: 'service', n: 'Datum an der Vorlage leeren', lane: 'LA', c: 4, r: 0 },
        { id: 'A_end', k: 'end', n: 'Entwurf liegt bereit', lane: 'LA', c: 5, r: 0, lp: 'above' },
      ],
      flows: [
        F('A_start', 'A_suche'),
        F('A_suche', 'A_gw'),
        F('A_gw', 'A_kopie', 'ja'),
        F('A_gw', 'A_nichts', 'nein'),
        F('A_kopie', 'A_leeren'),
        F('A_leeren', 'A_end'),
      ],
      annotations: [
        { id: 'An_takt', of: 'A_start', lane: 'LA', c: 0, r: 1, w: 150, h: 62,
          text: '5 Uhr UTC, im Sommer also 7 Uhr. GitHub startet oft einige Minuten später.' },
        { id: 'An_weiter', of: 'A_end', lane: 'LA', c: 5, r: 1, w: 220, h: 62,
          text: 'Status Automatisch erstellter Entwurf. Öffnet der Einkauf ihn, wandert er in die Prüfung (Hauptprozess).' },
      ],
      groups: [
        { id: 'G_je', members: ['A_kopie', 'A_leeren'], label: 'je fällige Anfrage' },
      ],
    },
  ],
  messages: [],
};

/* Investitionsantrag ZAI. Vorlage ist der Ablauf in Eisenberg (Formular „Investitionsantrag“,
   Liste auf gruppe_eisenberg, Flow „Investitionsantrag“): Fachbereichsleitung je Abteilung,
   Werkleitung, kaufmännische Leitung, ab 10.000 € Geschäftsführung, ab 25.000 € Holding,
   zuletzt Controlling. Wer in ZAI welche Stufe genehmigt, ist noch offen (Denis, 08.12.2026). */
const INVESTITION = {
  key: 'investition', file: '04-investitionsantrag-zai.bpmn', rmsDatei: 'Investitionsantrag-ZAI.bpmn', tab: 'investition', haupt: true,
  werke: ['zai'], nurAdmin: true, neben: ['capex', 'invfreigabe'],
  name: 'Investitionsantrag (ZAI)',
  kennung: 'Process_Investitionsantrag_ZAI',
  policies: ['120', '119'],
  doku: 'Investitionsantrag im Werk ZAI, erfasst in der Bedarfsanfrage-App (Reiter Investitionen) statt '
      + 'im Forms-Formular. Der Antragsteller ordnet die Investition ein (eigenständig nutzbare Anlage, '
      + 'wesentliche Verbesserung einer bestehenden Anlage, im Investitionsplan, Art der Investition), '
      + 'beschreibt sie, nennt Termine, vorgesehene Ausgaben und den Zahlungsplan und hängt die '
      + 'Amortisationsrechnung (Excel) und vorhandene Angebote an. Danach genehmigen nacheinander die '
      + 'Fachbereichsleitung der Abteilung, die Werkleitung und die kaufmännische Leitung, ab 10.000 € die '
      + 'Geschäftsführung, ab 25.000 € zusätzlich die Holding, zuletzt das Controlling. Das Controlling '
      + 'vergibt Investitions- und Anlagenummer. Jede Stufe bekommt die Genehmigung in Teams und per Mail. '
      + 'Lehnt eine Stufe ab, setzt der Ablauf Nicht genehmigt (Stufe) und schreibt dem Antragsteller. Nach '
      + 'der Genehmigung bestellt der Einkauf, der Antragsteller nimmt die Anlage ab. Vorlage ist der '
      + 'Ablauf in Eisenberg. Vorgelagert ist die jährliche CAPEX-Planung: Sie priorisiert und budgetiert, '
      + 'gibt aber nicht frei. Ob eine Maßnahme dort enthalten ist, sagt die Frage im Investitionsplan '
      + 'enthalten. Wer in ZAI die Stufen genehmigt, ist offen. Bis der Flow für ZAI steht, '
      + 'trägt der Admin die Entscheidungen in der App ein.',
  pools: [
    {
      id: 'P_Inv', name: 'DIHAG ZAI · Investitionsantrag', main: true,
      lanes: [
        { id: 'LS', name: 'Antragsteller', actor: 'mensch' },
        { id: 'LP', name: 'Bedarfsanfrage-App', actor: 'app' },
        { id: 'LA', name: 'Power Automate (Flow Investitionsantrag ZAI)', actor: 'auto' },
        { id: 'LF', name: 'Fachbereichsleitung', actor: 'mensch' },
        { id: 'LW', name: 'Werkleitung', actor: 'mensch' },
        { id: 'LK', name: 'Kaufmännische Leitung', actor: 'mensch' },
        { id: 'LG', name: 'Geschäftsführung', actor: 'mensch' },
        { id: 'LH', name: 'Holding', actor: 'mensch' },
        { id: 'LC', name: 'Controlling', actor: 'mensch' },
        { id: 'LE', name: 'Einkauf', actor: 'mensch' },
      ],
      nodes: [
        { id: 'S_start', k: 'start', n: 'Investition ist geplant', lane: 'LS', c: 0, r: 0 },
        { id: 'S_erf', k: 'user', n: 'Investitionsantrag in der App erfassen', lane: 'LS', c: 1, r: 0 },
        { id: 'P_save', k: 'service', n: 'Antrag mit Anlagen speichern', lane: 'LP', c: 2, r: 0 },
        { id: 'A_fb', k: 'service', n: 'Fachbereichsleitung bestimmen, um Freigabe bitten', lane: 'LA', c: 3, r: 0 },
        { id: 'F_pruef', k: 'user', n: 'Antrag fachlich prüfen', lane: 'LF', c: 4, r: 0 },
        { id: 'F_gw', k: 'gw', n: 'Von der Fachbereichsleitung genehmigt?', lane: 'LF', c: 5, r: 0 },
        { id: 'W_pruef', k: 'user', n: 'Antrag für das Werk prüfen', lane: 'LW', c: 6, r: 0 },
        { id: 'W_gw', k: 'gw', n: 'Von der Werkleitung genehmigt?', lane: 'LW', c: 7, r: 0 },
        { id: 'K_pruef', k: 'user', n: 'Wirtschaftlichkeit prüfen', lane: 'LK', c: 8, r: 0 },
        { id: 'K_gw', k: 'gw', n: 'Von der kaufmännischen Leitung genehmigt?', lane: 'LK', c: 9, r: 0 },
        { id: 'A_gw10', k: 'gw', n: 'Ab 10.000 €?', lane: 'LA', c: 10, r: 0 },
        { id: 'G_pruef', k: 'user', n: 'Antrag prüfen', lane: 'LG', c: 11, r: 0 },
        { id: 'G_gw', k: 'gw', n: 'Von der Geschäftsführung genehmigt?', lane: 'LG', c: 12, r: 0 },
        { id: 'A_gw25', k: 'gw', n: 'Ab 25.000 €?', lane: 'LA', c: 13, r: 0 },
        { id: 'H_pruef', k: 'user', n: 'Antrag prüfen', lane: 'LH', c: 14, r: 0 },
        { id: 'H_gw', k: 'gw', n: 'Von der Holding genehmigt?', lane: 'LH', c: 15, r: 0 },
        { id: 'C_pruef', k: 'user', n: 'Prüfen, Investitions- und Anlagenummer vergeben', lane: 'LC', c: 16, r: 0 },
        { id: 'C_gw', k: 'gw', n: 'Vom Controlling genehmigt?', lane: 'LC', c: 17, r: 0 },
        { id: 'A_ok', k: 'service', n: 'Genehmigt setzen, Antragsteller und Einkauf benachrichtigen', lane: 'LA', c: 18, r: 0 },
        { id: 'E_best', k: 'user', n: 'Bestellen und Bestellnummer eintragen', lane: 'LE', c: 19, r: 0 },
        { id: 'S_abn', k: 'user', n: 'Anlage abnehmen und Datum eintragen', lane: 'LS', c: 20, r: 0 },
        { id: 'S_end', k: 'end', n: 'Investition abgeschlossen', lane: 'LS', c: 21, r: 0 },
        { id: 'A_ab', k: 'service', n: 'Nicht genehmigt setzen, Antragsteller benachrichtigen', lane: 'LA', c: 18, r: 1 },
        { id: 'A_endAb', k: 'end', n: 'Nicht genehmigt', lane: 'LA', c: 19, r: 1, tone: 'err' },
      ],
      flows: [
        F('S_start', 'S_erf'),
        F('S_erf', 'P_save'),
        F('P_save', 'A_fb'),
        F('A_fb', 'F_pruef'),
        F('F_pruef', 'F_gw'),
        F('F_gw', 'W_pruef', 'ja'),
        F('F_gw', 'A_ab', 'nein'),
        F('W_pruef', 'W_gw'),
        F('W_gw', 'K_pruef', 'ja'),
        F('W_gw', 'A_ab', 'nein'),
        F('K_pruef', 'K_gw'),
        F('K_gw', 'A_gw10', 'ja'),
        F('K_gw', 'A_ab', 'nein'),
        F('A_gw10', 'G_pruef', 'ja'),
        F('A_gw10', 'C_pruef', 'nein', { via: 'below' }),
        F('G_pruef', 'G_gw'),
        F('G_gw', 'A_gw25', 'ja'),
        F('G_gw', 'A_ab', 'nein'),
        F('A_gw25', 'H_pruef', 'ja'),
        F('A_gw25', 'C_pruef', 'nein', { via: 'below' }),
        F('H_pruef', 'H_gw'),
        F('H_gw', 'C_pruef', 'ja'),
        F('H_gw', 'A_ab', 'nein'),
        F('C_pruef', 'C_gw'),
        F('C_gw', 'A_ok', 'ja'),
        F('C_gw', 'A_ab', 'nein'),
        F('A_ok', 'E_best'),
        F('E_best', 'S_abn'),
        F('S_abn', 'S_end'),
        F('A_ab', 'A_endAb'),
      ],
      annotations: [
        { id: 'An_erf', of: 'S_erf', lane: 'LS', c: 1, r: 1, w: 190, h: 112,
          text: 'Pflicht: Abteilung, Einordnung, Art der Investition, Bezeichnung, Beschreibung, Termine, Ausgaben, Amortisationsrechnung (Excel). Im Investitionsplan heißt: in der CAPEX-Planung enthalten.' },
        { id: 'An_fb', of: 'A_fb', lane: 'LA', c: 3, r: 1, w: 170, h: 100,
          text: 'Setzt je Stufe den Status In Genehmigung und schickt die Genehmigung in Teams und per Mail. Wer in ZAI genehmigt, ist noch offen.' },
      ],
    },
  ],
  messages: [],
};

/* Jährliche CAPEX-Planung. Quelle: Folie „Investitionsprozess, Jährliche CAPEX-Planung“ der
   DIHAG (Bahnen Werk, CFO/Finance, Investitionsausschuss). Ergänzt (Denis, 08.12.2026): Start
   jährlich mit Meldung bis Ende Q3, eigene Bahn Technische Leitung (auf der Folie nur im Text als Technischer Direktor)
   und der Übergang zum Investitionsantrag, denn die Aufnahme in die Planung ist keine Freigabe. */
const CAPEX = {
  key: 'capex', file: '05-capex-planung.bpmn', rmsDatei: 'CAPEX-Planung.bpmn', tab: 'capex', haupt: true,
  werke: ['zai'], nurAdmin: true, neben: ['investition', 'invfreigabe', 'adhoc'],
  name: 'CAPEX-Planung (jährlich)',
  kennung: 'Process_CAPEX_Planung',
  policies: ['120'],
  doku: 'Jährliche CAPEX-Planung. Ziel: Investitionsbedarfe frühzeitig priorisieren und finanziell '
      + 'abstimmen. Werkleitung und Werkscontrolling melden die Bedarfe für fünf Jahre bis Ende Q3 '
      + '(rollierende Planung, CAPEX-Liste, Beschreibung nach Mindestanforderungen). Der Technische '
      + 'Direktor bewertet und priorisiert sie. Finance ermittelt Innen- und Außenfinanzierung und die '
      + 'Finanzierungslücke und berichtet dem Investitionsausschuss. Der Ausschuss priorisiert und legt '
      + 'das CAPEX-Budget und die Pufferbudgets fest: MUST-Instandhaltung, Regulatorik und '
      + 'betriebsnotwendige Grundlageninvestitionen, Puffer- und Eventualbudgets, Erweiterungen nach ROI. '
      + 'Das Werk übernimmt das Ergebnis in Budget und Liquiditätsplanung. Die Aufnahme in die Planung '
      + 'ist keine Investitionsfreigabe: Jede Maßnahme braucht danach einen Investitionsantrag. Quelle ist '
      + 'die Folie Investitionsprozess der DIHAG, ergänzt um den Zeitpunkt, den Technischen Direktor als '
      + 'eigene Bahn und den Übergang zum Investitionsantrag.',
  pools: [
    {
      id: 'P_Capex', name: 'DIHAG · Jährliche CAPEX-Planung', main: true,
      lanes: [
        { id: 'LW', name: 'Werk (Werkleitung, Werkscontrolling)', actor: 'mensch' },
        { id: 'LT', name: 'Technische Leitung', actor: 'mensch' },
        { id: 'LF', name: 'CFO / Finance', actor: 'mensch' },
        { id: 'LA', name: 'Investitionsausschuss', actor: 'mensch' },
      ],
      nodes: [
        { id: 'W_start', k: 'timerStart', n: 'Jährlich, Meldung bis Ende Q3', lane: 'LW', c: 0, r: 0 },
        { id: 'W_erh', k: 'user', n: 'Investitionsbedarf für fünf Jahre erheben', lane: 'LW', c: 1, r: 0 },
        { id: 'T_bew', k: 'user', n: 'Bedarfe technisch bewerten und priorisieren', lane: 'LT', c: 2, r: 0 },
        { id: 'F_innen', k: 'user', n: 'Innenfinanzierung ermitteln', lane: 'LF', c: 3, r: 0 },
        { id: 'F_aussen', k: 'user', n: 'Außenfinanzierung ermitteln', lane: 'LF', c: 4, r: 0 },
        { id: 'F_luecke', k: 'user', n: 'Finanzierungslücke ermitteln', lane: 'LF', c: 5, r: 0 },
        { id: 'F_bericht', k: 'user', n: 'Bericht an den Investitionsausschuss geben', lane: 'LF', c: 6, r: 0 },
        { id: 'A_prio', k: 'user', n: 'Investitionsbedarfe priorisieren', lane: 'LA', c: 7, r: 0 },
        { id: 'A_budget', k: 'user', n: 'CAPEX-Budget und Pufferbudgets festlegen', lane: 'LA', c: 8, r: 0 },
        { id: 'W_ueber', k: 'user', n: 'In Budget und Liquiditätsplanung übernehmen', lane: 'LW', c: 9, r: 0 },
        { id: 'W_end', k: 'end', n: 'CAPEX-Planung abgeschlossen', lane: 'LW', c: 10, r: 0 },
      ],
      flows: [
        F('W_start', 'W_erh'),
        F('W_erh', 'T_bew'),
        F('T_bew', 'F_innen'),
        F('F_innen', 'F_aussen'),
        F('F_aussen', 'F_luecke'),
        F('F_luecke', 'F_bericht'),
        F('F_bericht', 'A_prio'),
        F('A_prio', 'A_budget'),
        F('A_budget', 'W_ueber'),
        F('W_ueber', 'W_end'),
      ],
      annotations: [
        { id: 'An_erh', of: 'W_erh', lane: 'LW', c: 1, r: 1, w: 190, h: 76,
          text: 'Rollierende Fünf-Jahres-Planung, Übernahme in die CAPEX-Liste, Beschreibung nach Mindestanforderungen.' },
        { id: 'An_aussen', of: 'F_aussen', lane: 'LF', c: 4, r: 1, w: 130, h: 44, text: 'Budget oder Abschätzung.' },
        { id: 'An_prio', of: 'A_prio', lane: 'LA', c: 7, r: 1, w: 150, h: 62,
          text: 'Grundlage ist die Priorisierung des Technischen Direktors.' },
        { id: 'An_budget', of: 'A_budget', lane: 'LA', c: 8, r: 1, w: 230, h: 112,
          text: 'Festgelegt werden MUST-Instandhaltung, Regulatorik und betriebsnotwendige Grundlageninvestitionen, Budgets für Puffer und Eventualinvestitionen, Erweiterungen nach ROI.' },
        { id: 'An_end', of: 'W_end', lane: 'LW', c: 10, r: 1, w: 200, h: 90,
          text: 'Keine Investitionsfreigabe. Jede Maßnahme braucht danach einen Investitionsantrag (im Investitionsplan enthalten: Ja).' },
      ],
    },
  ],
  messages: [],
};

/* Reguläre Investitionsfreigabe. Quelle: Folie „Investitionsprozess, Reguläre Investitionsfreigabe“
   der DIHAG (Bahnen Werk, Investitionsausschuss, Group Finance). Gezeichnet am 08.12.2026 auf Denis'
   Auftrag. Offen: ob daneben die Stufen nach Betrag aus Eisenberg (Modell Investitionsantrag) gelten. */
const INVFREIGABE = {
  key: 'invfreigabe', file: '06-investitionsfreigabe.bpmn', rmsDatei: 'Investitionsfreigabe.bpmn', tab: 'invfreigabe', haupt: true,
  werke: ['zai'], nurAdmin: true, neben: ['capex', 'investition', 'adhoc'],
  name: 'Reguläre Investitionsfreigabe',
  kennung: 'Process_Investitionsfreigabe',
  policies: ['120'],
  doku: 'Reguläre Investitionsfreigabe. Ziel: konkrete Investitionen auf Basis aktueller Daten freigeben. '
      + 'Ist der geplante Zeitpunkt der Bestellung erreicht, reicht das Werk den Investitionsantrag bis zum 15. '
      + 'des Monats beim Investitionsausschuss (PMO) ein. Das PMO prüft auf Vollständigkeit, fehlende Angaben '
      + 'kann die Gesellschaft nachreichen. Der Group Controller gleicht mit dem Budget der Gesellschaft und der '
      + 'Gruppe ab (EBITDA und Free Cashflow nach Investitionen). In der letzten Kalenderwoche entscheidet der '
      + 'monatliche Investitionsausschuss: Zustimmung, Zurückstellung mit Wiedervorlage oder Ablehnung. Nach der '
      + 'Freigabe löst das Werk die Investition aus (Beauftragung nach Kompetenzordnung), setzt sie um und begleitet '
      + 'sie im Investitionscontrolling, bis die Wirksamkeit betrachtet und die Investition abgeschlossen ist. '
      + 'Vorgelagert ist die jährliche CAPEX-Planung. Offen ist, ob daneben die Stufen nach Betrag gelten, wie im '
      + 'Modell Investitionsantrag nach dem Ablauf in Eisenberg.',
  pools: [
    {
      id: 'P_InvFreigabe', name: 'DIHAG · Reguläre Investitionsfreigabe', main: true,
      lanes: [
        { id: 'LW', name: 'Werk', actor: 'mensch' },
        { id: 'LA', name: 'Investitionsausschuss (PMO)', actor: 'mensch' },
        { id: 'LG', name: 'Group Finance (Controlling)', actor: 'mensch' },
      ],
      nodes: [
        { id: 'W_start', k: 'start', n: 'Zeitpunkt der Bestellung erreicht', lane: 'LW', c: 0, r: 0 },
        { id: 'W_antrag', k: 'user', n: 'Investitionsantrag bis zum 15. einreichen', lane: 'LW', c: 1, r: 0 },
        { id: 'A_voll', k: 'user', n: 'Antrag auf Vollständigkeit prüfen', lane: 'LA', c: 2, r: 0 },
        { id: 'G_abgl', k: 'user', n: 'Mit Gruppen- und Gesellschaftsbudget abgleichen', lane: 'LG', c: 3, r: 0 },
        { id: 'A_gw', k: 'gw', n: 'Gruppe und Gesellschaft im Budgetrahmen?', lane: 'LA', c: 4, r: 0 },
        { id: 'A_frei', k: 'user', n: 'Investition freigeben', lane: 'LA', c: 5, r: 0 },
        { id: 'A_nein', k: 'user', n: 'Ablehnen oder mit Wiedervorlage zurückstellen', lane: 'LA', c: 5, r: 1 },
        { id: 'A_endNein', k: 'end', n: 'Abgelehnt oder zurückgestellt', lane: 'LA', c: 6, r: 1, tone: 'err' },
        { id: 'W_ausl', k: 'user', n: 'Investition auslösen', lane: 'LW', c: 6, r: 0 },
        { id: 'W_ums', k: 'user', n: 'Investition umsetzen', lane: 'LW', c: 7, r: 0 },
        { id: 'W_ctrl', k: 'user', n: 'Investitionscontrolling durchführen', lane: 'LW', c: 8, r: 0 },
        { id: 'W_end', k: 'end', n: 'Wirksamkeit betrachtet, Investition abgeschlossen', lane: 'LW', c: 9, r: 0 },
      ],
      flows: [
        F('W_start', 'W_antrag'),
        F('W_antrag', 'A_voll'),
        F('A_voll', 'G_abgl'),
        F('G_abgl', 'A_gw'),
        F('A_gw', 'A_frei', 'ja'),
        F('A_gw', 'A_nein', 'nein'),
        F('A_nein', 'A_endNein'),
        F('A_frei', 'W_ausl'),
        F('W_ausl', 'W_ums'),
        F('W_ums', 'W_ctrl'),
        F('W_ctrl', 'W_end'),
      ],
      annotations: [
        { id: 'An_antrag', of: 'W_antrag', lane: 'LW', c: 1, r: 1, w: 200, h: 76,
          text: 'Einreichung bis zum 15., Entscheidung in der letzten Kalenderwoche des Monats.' },
        { id: 'An_voll', of: 'A_voll', lane: 'LA', c: 2, r: 1, w: 180, h: 76,
          text: 'Durch das PMO. Fehlende Informationen kann die Gesellschaft nachreichen.' },
        { id: 'An_abgl', of: 'G_abgl', lane: 'LG', c: 3, r: 1, w: 300, h: 100,
          text: 'Durch den Group Controller: Gesellschaft auf Budget, Gruppe auf Budget (EBITDA und Free Cashflow nach Investitionen). Sind keine wesentlichen Abweichungen zu erwarten, gibt der Ausschuss frei.' },
        { id: 'An_ausl', of: 'W_ausl', lane: 'LW', c: 6, r: 1, w: 150, h: 62,
          text: 'Beauftragung nach Kompetenzordnung.' },
        { id: 'An_ctrl', of: 'W_ctrl', lane: 'LW', c: 8, r: 1, w: 260, h: 124,
          text: 'Monatlich GuV, Bilanz und Cashflow im Monatsbericht (liegen die Investitionen auf Plan?). Wöchentlich Ist-Auszahlungen in der Liquiditätsplanung. Monatlich Feinplanung mit der Werkleitung. Jährlich Budget gegen Ist.' },
      ],
    },
  ],
  messages: [],
};

/* Ad-hoc-Investitionen. Quelle: Folie „Investitionsprozess, Ad-hoc-Investitionen“ der DIHAG. Das
   Diagramm auf der Folie ist das der regulären Freigabe, der Ablauf hier ist aus den Stichpunkten gezeichnet
   (08.12.2026). Wer die Pufferbudgets prüft und wer im Ad-hoc-Verfahren entscheidet, sagt die Folie nicht:
   angenommen Group Finance und der Investitionsausschuss. */
const ADHOC = {
  key: 'adhoc', file: '07-adhoc-investition.bpmn', rmsDatei: 'Ad-hoc-Investition.bpmn', tab: 'adhoc', haupt: true,
  werke: ['zai'], nurAdmin: true, neben: ['capex', 'invfreigabe'],
  name: 'Ad-hoc-Investition',
  kennung: 'Process_Adhoc_Investition',
  policies: ['120'],
  doku: 'Ad-hoc-Investitionen. Ziel: dringende, ungeplante Bedarfe schnell und kontrolliert entscheiden. '
      + 'Im Notfall setzt das Werk Sofortmaßnahmen im Rahmen seiner Kompetenzen um und informiert Finance und '
      + 'Holding am selben Tag. Sonst stellt das Werk einen Antrag mit Priorität: A sofort, B innerhalb von zwei '
      + 'Wochen, C innerhalb von vier Wochen. Zuerst wird geprüft, ob vorhandene Pufferbudgets reichen '
      + '(Reservebudget), dann technische Notwendigkeit und Finanzierung. A und B entscheidet das Ad-hoc-Verfahren, '
      + 'C geht in den regulären Investitionsausschuss. Annahme: Die Pufferbudgets prüft Group Finance, das '
      + 'Ad-hoc-Verfahren führt der Investitionsausschuss. Beides sagt die Folie nicht.',
  pools: [
    {
      id: 'P_Adhoc', name: 'DIHAG · Ad-hoc-Investition', main: true,
      lanes: [
        { id: 'LW', name: 'Werk', actor: 'mensch' },
        { id: 'LA', name: 'Investitionsausschuss (PMO)', actor: 'mensch' },
        { id: 'LG', name: 'Group Finance (Controlling)', actor: 'mensch' },
      ],
      nodes: [
        { id: 'W_start', k: 'start', n: 'Dringender, ungeplanter Bedarf', lane: 'LW', c: 0, r: 0 },
        { id: 'W_gwNot', k: 'gw', n: 'Notfall?', lane: 'LW', c: 1, r: 0 },
        { id: 'W_sofort', k: 'user', n: 'Sofortmaßnahme im Rahmen der Kompetenzen umsetzen', lane: 'LW', c: 2, r: 1 },
        { id: 'W_info', k: 'user', n: 'Finance und Holding am selben Tag informieren', lane: 'LW', c: 3, r: 1 },
        { id: 'W_endNot', k: 'end', n: 'Sofortmaßnahme umgesetzt und gemeldet', lane: 'LW', c: 4, r: 1 },
        { id: 'W_antrag', k: 'user', n: 'Antrag mit Priorität A, B oder C stellen', lane: 'LW', c: 2, r: 0 },
        { id: 'G_puffer', k: 'user', n: 'Vorhandene Pufferbudgets prüfen', lane: 'LG', c: 3, r: 0 },
        { id: 'A_bew', k: 'user', n: 'Technische Notwendigkeit und Finanzierung bewerten', lane: 'LA', c: 4, r: 0 },
        { id: 'A_gwPrio', k: 'gw', n: 'Welche Priorität?', lane: 'LA', c: 5, r: 0 },
        { id: 'A_adhoc', k: 'user', n: 'Im Ad-hoc-Verfahren entscheiden', lane: 'LA', c: 6, r: 0 },
        { id: 'A_regulaer', k: 'user', n: 'An den regulären Ausschuss geben', lane: 'LA', c: 6, r: 1 },
        { id: 'A_endReg', k: 'end', n: 'Weiter in der regulären Freigabe', lane: 'LA', c: 7, r: 1 },
        { id: 'A_gwFrei', k: 'gw', n: 'Freigegeben?', lane: 'LA', c: 7, r: 0 },
        { id: 'A_endNein', k: 'end', n: 'Abgelehnt', lane: 'LA', c: 8, r: 0, tone: 'err' },
        { id: 'W_ausl', k: 'user', n: 'Investition auslösen', lane: 'LW', c: 8, r: 0 },
        { id: 'W_ctrl', k: 'user', n: 'Investitionscontrolling durchführen', lane: 'LW', c: 9, r: 0 },
        { id: 'W_end', k: 'end', n: 'Investition abgeschlossen', lane: 'LW', c: 10, r: 0 },
      ],
      flows: [
        F('W_start', 'W_gwNot'),
        F('W_gwNot', 'W_sofort', 'ja'),
        F('W_gwNot', 'W_antrag', 'nein'),
        F('W_sofort', 'W_info'),
        F('W_info', 'W_endNot'),
        F('W_antrag', 'G_puffer'),
        F('G_puffer', 'A_bew'),
        F('A_bew', 'A_gwPrio'),
        F('A_gwPrio', 'A_adhoc', 'A oder B'),
        F('A_gwPrio', 'A_regulaer', 'C'),
        F('A_regulaer', 'A_endReg'),
        F('A_adhoc', 'A_gwFrei'),
        F('A_gwFrei', 'W_ausl', 'ja'),
        F('A_gwFrei', 'A_endNein', 'nein'),
        F('W_ausl', 'W_ctrl'),
        F('W_ctrl', 'W_end'),
      ],
      annotations: [
        { id: 'An_prio', of: 'A_gwPrio', lane: 'LA', c: 4, r: 1, w: 180, h: 62,
          text: 'A sofort, B innerhalb von zwei Wochen, C innerhalb von vier Wochen.' },
        { id: 'An_puffer', of: 'G_puffer', lane: 'LG', c: 3, r: 1, w: 200, h: 62,
          text: 'Zuerst Reservebudget: Reichen die Pufferbudgets aus der CAPEX-Planung?' },
        { id: 'An_regulaer', of: 'A_endReg', lane: 'LA', c: 8, r: 2, w: 170, h: 62,
          text: 'C wird im monatlichen Ausschuss entschieden.' },
      ],
    },
  ],
  messages: [],
};

const MODELLE = [HAUPT, ERFASSEN, PRUEFEN, FREIGABE, AUTOENTWURF, INVESTITION, CAPEX, INVFREIGABE, ADHOC];
const BY_KEY = Object.fromEntries(MODELLE.map(m => [m.key, m]));

/* ═════════════════════════════════════════════════════════════════════════
 *  LAYOUT
 * ═════════════════════════════════════════════════════════════════════════ */

function placeNode(n, cx, cy) {
  const [w, h] = sizeOf(n.k);
  n.b = { x: rnd(cx - w / 2), y: rnd(cy - h / 2), w, h };
}

/** Pools und Bahnen anordnen, Knoten platzieren. Geschlossene Pools (externe
 *  Partner) sind nur ein Band ohne Inhalt. */
function layoutMain(spec) {
  const N = {};
  let maxCol = 0;
  for (const p of spec.pools) {
    for (const n of p.nodes || []) if (n.c != null) maxCol = Math.max(maxCol, n.c);
    for (const a of p.annotations || []) maxCol = Math.max(maxCol, a.c + Math.ceil((a.w || 160) / COL_W) - 1);
  }
  const width = (CONTENT_X - POOL_X) + (maxCol + 1) * COL_W + 30;
  let y = TOP;
  for (const p of spec.pools) {
    p.x = POOL_X; p.y = y; p.w = width; p.laneGeo = [];
    if (p.blackbox) {
      p.h = BLACKBOX_H;
      y += p.h + POOL_GAP;
      continue;
    }
    for (const ld of p.lanes) {
      let rows = ld.rows || 1;
      for (const n of p.nodes) if (n.lane === ld.id && n.r != null) rows = Math.max(rows, n.r + 1);
      for (const a of p.annotations || []) if (a.lane === ld.id) rows = Math.max(rows, a.r + 1);
      const h = rows * ROW_H + 20;
      p.laneGeo.push({ ...ld, x: POOL_X + POOL_HEAD, y, w: width - POOL_HEAD, h });
      y += h;
    }
    p.h = y - p.y;
    y += POOL_GAP;
    const laneOf = o => p.laneGeo.find(l => l.id === o.lane);
    p.colLeft = c => CONTENT_X + c * COL_W;
    p.rowTop = (o, r) => laneOf(o).y + 10 + r * ROW_H;
    for (const n of p.nodes) {
      if (n.k === 'boundaryErr') continue;
      const lane = laneOf(n);
      if (!lane) throw new Error(`${spec.key}: Bahn "${n.lane}" für ${n.id} fehlt`);
      n.pool = p; n.actor = lane.actor;
      placeNode(n, CONTENT_X + n.c * COL_W + COL_W / 2, lane.y + 10 + n.r * ROW_H + ROW_H / 2);
      N[n.id] = n;
    }
    for (const n of p.nodes.filter(x => x.k === 'boundaryErr')) {
      const h = N[n.attachedTo];
      n.pool = p; n.actor = h.actor;
      placeNode(n, R(h.b) - 28, B(h.b));
      N[n.id] = n;
    }
  }
  return N;
}

function checkOverlaps(nodes, where) {
  const seen = new Map();
  for (const n of nodes) {
    if (n.k === 'boundaryErr') continue;
    const key = `${n.lane || ''}|${n.c}|${n.r}`;
    if (seen.has(key)) throw new Error(`${where}: ${n.id} liegt auf demselben Rasterplatz wie ${seen.get(key)}`);
    seen.set(key, n.id);
  }
}

/* ── Kanten führen (orthogonal) ───────────────────────────────────────── */

function route(f, N, inCnt, outCnt) {
  const s = N[f.from], t = N[f.to];
  if (!s || !t) throw new Error(`Fluss ${f.from} -> ${f.to}: Knoten fehlt`);
  const sb = s.b, tb = t.b, o = f.o;
  const sx = CX(sb), sy = CY(sb), tx = CX(tb), ty = CY(tb);
  // Übergang in ein tieferes Band: unten raus, durch die freie Zeile, oben rein
  // (rechts raus, damit Ein- und Ausgänge nicht dieselbe Kante teilen)
  if (o.viaRow != null) {
    const yv = t.pool.rowTop(t, o.viaRow) + ROW_H / 2, xr = R(sb) + 28;
    return [[R(sb), sy], [xr, sy], [xr, yv], [tx, yv], [tx, tb.y]];
  }
  // Senkrecht aus der Aufgabe in die Zeile des Ziels, dann waagerecht hinein
  if (o.out === 'vertical' && tx > sx) return [[sx, ty < sy ? sb.y : B(sb)], [sx, ty], [tb.x, ty]];
  if (o.via === 'above' || o.via === 'below') {
    const up = o.via === 'above';
    const g = o.gap || 28;
    const yv = up ? Math.min(sb.y, tb.y) - g : Math.max(B(sb), B(tb)) + g;
    return [[sx, up ? sb.y : B(sb)], [sx, yv], [tx, yv], [tx, up ? tb.y : B(tb)]];
  }
  if (o.via === 'left') return [[sb.x, sy], [tx, sy], [tx, ty < sy ? B(tb) : tb.y]];
  if (s.k === 'boundaryErr') return [[sx, B(sb)], [sx, ty], [tx < sx ? R(tb) : tb.x, ty]];
  // Von einer Entscheidung schräg nach unten rechts, oben in das Ziel
  if (o.in === 'top' && tx > sx && ty > sy) {
    const yv = tb.y - 30;
    return [[sx, B(sb)], [sx, yv], [tx, yv], [tx, tb.y]];
  }

  const sameRow = Math.abs(sy - ty) < 1, sameCol = Math.abs(sx - tx) < 1;
  if (sameRow) {
    if (tx > sx) return [[R(sb), sy], [tb.x, ty]];
    const yv = Math.max(B(sb), B(tb)) + 28;
    return [[sx, B(sb)], [sx, yv], [tx, yv], [tx, B(tb)]];
  }
  if (sameCol) return ty > sy ? [[sx, B(sb)], [tx, tb.y]] : [[sx, sb.y], [tx, B(tb)]];

  const split = isGw(s) && outCnt[s.id] > 1;
  const join = isGw(t) && inCnt[t.id] > 1;
  if (tx > sx) {
    if (split) return [[sx, ty < sy ? sb.y : B(sb)], [sx, ty], [tb.x, ty]];
    if (o.in || join) {
      const fromBelow = o.in ? o.in === 'bottom' : ty < sy;
      return [[R(sb), sy], [tx, sy], [tx, fromBelow ? B(tb) : tb.y]];
    }
    const mx = rnd((R(sb) + tb.x) / 2);
    return [[R(sb), sy], [mx, sy], [mx, ty], [tb.x, ty]];
  }
  // Rücksprung nach links in eine andere Zeile: außen herum
  const yv = ty > sy ? Math.max(B(sb), B(tb)) + 28 : Math.min(sb.y, tb.y) - 28;
  return ty > sy
    ? [[sx, B(sb)], [sx, yv], [tx, yv], [tx, B(tb)]]
    : [[sx, sb.y], [sx, yv], [tx, yv], [tx, tb.y]];
}

function labelLines(text, perLine) {
  return Math.max(1, Math.ceil(String(text).length / perLine));
}

function flowLabel(wp, name) {
  const lines = name.length > 16 ? 2 : 1;
  const w = Math.min(112, Math.max(24, rnd(name.length * 6.4 / lines) + 12));
  const h = lines === 2 ? 27 : 14;
  const [a, b] = wp;
  if (wp.length >= 3 && Math.abs(a[0] - b[0]) < 1 && Math.abs(wp[1][1] - wp[2][1]) < 1) {
    const c = wp[2];
    return { x: c[0] > b[0] ? b[0] + 8 : b[0] - w - 8, y: b[1] - h - 3, w, h };
  }
  if (Math.abs(a[1] - b[1]) < 1) return { x: b[0] > a[0] ? a[0] + 6 : a[0] - w - 6, y: a[1] - h - 3, w, h };
  return { x: a[0] + 6, y: rnd((a[1] + b[1]) / 2 - h / 2), w, h };
}

function nodeLabel(n, flows, N) {
  const b = n.b;
  if (!n.n || KIND[n.k].size === 'task') return null;
  if (isGw(n)) {
    const lines = labelLines(n.n, 16);
    const h = lines * 13 + 2, w = 96;
    let below = n.lp === 'below';
    if (!n.lp) below = flows.some(f => f.to === n.id && CY(N[f.from].b) < CY(b) - 1);
    return { x: rnd(CX(b) - 100), y: below ? B(b) + 4 : b.y - h - 4, w, h };
  }
  if (n.k === 'boundaryErr') return { x: b.x - 112, y: B(b) - 2, w: 108, h: 27 };
  const lines = labelLines(n.n, 20);
  const h = lines * 13 + 2;
  if (n.lp === 'above') return { x: rnd(CX(b) - 60), y: b.y - h - 5, w: 120, h };
  return { x: rnd(CX(b) - 60), y: B(b) + 5, w: 120, h };
}

/* ── Anmerkungen, Gruppen ─────────────────────────────────────────────── */

function placeAnnotation(a, host) {
  const w = a.w || 160, h = a.h || 56;
  a.b = { x: host.colLeft(a.c) + 10, y: rnd(host.rowTop(a, a.r) + (ROW_H - h) / 2), w, h };
}

function assocPath(nb, ab) {
  const cl = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
  const ncx = CX(nb), ncy = CY(nb);
  if (ab.y >= B(nb)) return [[ncx, B(nb)], [cl(ncx, ab.x + 12, R(ab) - 12), ab.y]];
  if (B(ab) <= nb.y) return [[ncx, nb.y], [cl(ncx, ab.x + 12, R(ab) - 12), B(ab)]];
  if (ab.x >= R(nb)) return [[R(nb), ncy], [ab.x, cl(ncy, ab.y + 8, B(ab) - 8)]];
  return [[nb.x, ncy], [R(ab), cl(ncy, ab.y + 8, B(ab) - 8)]];
}

function groupBounds(g, byId) {
  const bs = g.members.map(id => {
    const o = byId[id];
    if (!o || !o.b) throw new Error(`Gruppe ${g.id}: Mitglied ${id} fehlt`);
    return o.b;
  });
  const x = Math.min(...bs.map(b => b.x)) - 18, y = Math.min(...bs.map(b => b.y)) - 24;
  const r = Math.max(...bs.map(R)) + 18, bo = Math.max(...bs.map(B)) + 16;
  return { x, y, w: r - x, h: bo - y };
}

/* ═════════════════════════════════════════════════════════════════════════
 *  XML
 * ═════════════════════════════════════════════════════════════════════════ */

const fmtB = b => `<dc:Bounds x="${rnd(b.x)}" y="${rnd(b.y)}" width="${rnd(b.w)}" height="${rnd(b.h)}" />`;
const fmtWp = wp => wp.map(([x, y]) => `<di:waypoint x="${rnd(x)}" y="${rnd(y)}" />`).join('');
const labelXml = lb => (lb ? `<bpmndi:BPMNLabel>${fmtB(lb)}</bpmndi:BPMNLabel>` : '');

function counts(flows) {
  const inCnt = {}, outCnt = {};
  for (const f of flows) {
    outCnt[f.from] = (outCnt[f.from] || 0) + 1;
    inCnt[f.to] = (inCnt[f.to] || 0) + 1;
  }
  return { inCnt, outCnt };
}

function flowId(f) { return `Flow_${f.from}_${f.to}`; }

/** Titel eines Modells, wie das RMS ihn zeigt: der Dateiname ohne Endung. */
function rmsTitel(m) { return m.rmsDatei.replace(/\.bpmn$/i, ''); }

/** Text der Dokumentation einer Aufrufaktivität, wie das RMS ihn schreibt:
 *  Klartextzeile plus Marker mit der Datei-Kennung im RMS. */
function callDoku(n, rms) {
  const ziel = BY_KEY[n.ref];
  if (!ziel) throw new Error(`Aufruf ${n.id}: Modell "${n.ref}" unbekannt`);
  const zeilen = ['Unterprozess: ' + rmsTitel(ziel)];
  const itemId = rms.modelle && rms.modelle[n.ref];
  if (itemId) zeilen.push(`[[rms:modell=${itemId}]]`);
  return zeilen.join('\n');
}

/** Semantik eines Knotens. */
function nodeSem(n, flows, rms) {
  const K = KIND[n.k];
  const attrs = [`id="${n.id}"`];
  if (n.n) attrs.push(`name="${esc(n.n)}"`);
  if (n.k === 'boundaryErr') attrs.push(`attachedToRef="${n.attachedTo}"`, 'cancelActivity="true"');
  if (n.k === 'call') attrs.push(`calledElement="${BY_KEY[n.ref].kennung}"`);
  let body = '';
  if (n.k === 'call') body += `<bpmn:documentation>${esc(callDoku(n, rms))}</bpmn:documentation>`;
  for (const f of flows) if (f.to === n.id) body += `<bpmn:incoming>${flowId(f)}</bpmn:incoming>`;
  for (const f of flows) if (f.from === n.id) body += `<bpmn:outgoing>${flowId(f)}</bpmn:outgoing>`;
  if (K.def === 'message') body += `<bpmn:messageEventDefinition id="${n.id}_def" />`;
  if (K.def === 'timer') body += `<bpmn:timerEventDefinition id="${n.id}_def" />`;
  if (K.def === 'error') body += `<bpmn:errorEventDefinition id="${n.id}_def" errorRef="Error_Pruefung" />`;
  return `      <bpmn:${K.tag} ${attrs.join(' ')}>${body}</bpmn:${K.tag}>\n`;
}

function flowsSem(flows) {
  return flows.map(f => `      <bpmn:sequenceFlow id="${flowId(f)}" sourceRef="${f.from}" targetRef="${f.to}"${f.name ? ` name="${esc(f.name)}"` : ''} />\n`).join('');
}

function artifactsSem(annotations, groups) {
  let x = '';
  for (const a of annotations || []) {
    x += `      <bpmn:textAnnotation id="${a.id}"><bpmn:text>${esc(a.text)}</bpmn:text></bpmn:textAnnotation>\n`;
    x += `      <bpmn:association id="Assoc_${a.id}" associationDirection="None" sourceRef="${a.of}" targetRef="${a.id}" />\n`;
  }
  for (const g of groups || []) x += `      <bpmn:group id="${g.id}" categoryValueRef="CV_${g.id}" />\n`;
  return x;
}

/* Dokumentation des Prozesses. Bis zur Zeile „Anwender-Ansicht" schreibt sie
   dieser Generator. Was danach steht, kann das RMS selbst pflegen
   (Nebenprozesse, Regelwerke, Prozessmanagement, Kennzahlen); beim
   Zurückspielen ins RMS gilt dort die Fassung aus dem RMS. Die Marker
   schreibt dieser Generator so, wie das RMS es selbst tut, sonst gingen die
   Verknüpfungen beim nächsten Speichern im RMS verloren. */
function processDoku(spec, rms) {
  const zeilen = [spec.doku];
  if (spec.von) zeilen.push(`Eingebunden in: ${rmsTitel(BY_KEY[spec.von])}.`);
  zeilen.push(`Anwender-Ansicht: ${ANSICHT}&modell=${spec.key}`);
  const neben = (spec.neben || []).filter(k => rms.modelle && rms.modelle[k]);
  if (neben.length) {
    zeilen.push('Nebenprozesse: ' + neben.map(k => rmsTitel(BY_KEY[k])).join('; '));
    zeilen.push(`[[rms:neben=${neben.map(k => rms.modelle[k]).join(',')}]]`);
  }
  const ids = spec.policies || [];
  if (ids.length) {
    zeilen.push('Im Einklang mit den Richtlinien: ' + ids.map(i => POLICIES[i] || i).join('; '));
    zeilen.push(`[[rms:policies=${ids.join(',')}]]`);
  }
  return zeilen.join('\n');
}

/** DI-Formen und -Kanten für eine Menge Knoten/Flüsse/Anmerkungen. */
function planeDi(nodes, flows, N, annotations, groups, byId) {
  const { inCnt, outCnt } = counts(flows);
  let x = '';
  for (const n of nodes) {
    const c = colorOf(n, n.actor);
    const extra = isGw(n) ? ' isMarkerVisible="true"' : '';
    x += `      <bpmndi:BPMNShape id="${n.id}_di" bpmnElement="${n.id}"${extra}${colorAttrs(c)}>${fmtB(n.b)}${labelXml(nodeLabel(n, flows, N))}</bpmndi:BPMNShape>\n`;
  }
  for (const f of flows) {
    const wp = route(f, N, inCnt, outCnt);
    const lb = f.name ? flowLabel(wp, f.name) : null;
    x += `      <bpmndi:BPMNEdge id="${flowId(f)}_di" bpmnElement="${flowId(f)}">${fmtWp(wp)}${labelXml(lb)}</bpmndi:BPMNEdge>\n`;
  }
  for (const a of annotations || []) {
    const c = a.tone ? TONE[a.tone] : { fill: '#FFFFFF', stroke: '#6B7280' };
    x += `      <bpmndi:BPMNShape id="${a.id}_di" bpmnElement="${a.id}"${colorAttrs(c)}>${fmtB(a.b)}</bpmndi:BPMNShape>\n`;
    x += `      <bpmndi:BPMNEdge id="Assoc_${a.id}_di" bpmnElement="Assoc_${a.id}">${fmtWp(assocPath(N[a.of].b, a.b))}</bpmndi:BPMNEdge>\n`;
  }
  for (const g of groups || []) {
    const gb = groupBounds(g, byId);
    x += `      <bpmndi:BPMNShape id="${g.id}_di" bpmnElement="${g.id}" bioc:stroke="#17509E" color:border-color="#17509E">${fmtB(gb)}`
       + `${labelXml({ x: gb.x + 10, y: gb.y + 6, w: 260, h: 14 })}</bpmndi:BPMNShape>\n`;
  }
  return x;
}

function build(spec, rms) {
  const N = layoutMain(spec);
  const categories = [];
  let usesError = false;
  const inner = spec.pools.filter(p => !p.blackbox);
  if (inner.length !== 1) throw new Error(`${spec.key}: genau ein eigener Pool erwartet`);

  for (const p of inner) {
    checkOverlaps(p.nodes, `${spec.key}/${p.id}`);
    for (const a of p.annotations || []) placeAnnotation(a, p);
  }

  // Semantik
  let collab = `  <bpmn:collaboration id="Collab_${spec.key}">\n`;
  for (const p of spec.pools) {
    collab += p.blackbox
      ? `    <bpmn:participant id="${p.id}" name="${esc(p.name)}" />\n`
      : `    <bpmn:participant id="${p.id}" name="${esc(p.name)}" processRef="${spec.kennung}" />\n`;
  }
  for (const m of spec.messages) collab += `    <bpmn:messageFlow id="Msg_${m.from}_${m.to}" name="${esc(m.name)}" sourceRef="${m.from}" targetRef="${m.to}" />\n`;
  collab += '  </bpmn:collaboration>\n';

  let procs = '';
  for (const p of inner) {
    let x = `  <bpmn:process id="${spec.kennung}" name="${esc(spec.name)}" isExecutable="false">\n`;
    x += `    <bpmn:documentation>${esc(processDoku(spec, rms))}</bpmn:documentation>\n`;
    x += `    <bpmn:laneSet id="LaneSet_${p.id}">\n`;
    for (const l of p.lanes) {
      x += `      <bpmn:lane id="${l.id}" name="${esc(l.name)}">`;
      for (const n of p.nodes.filter(n => n.lane === l.id)) x += `<bpmn:flowNodeRef>${n.id}</bpmn:flowNodeRef>`;
      x += '</bpmn:lane>\n';
    }
    x += '    </bpmn:laneSet>\n';
    for (const n of p.nodes) {
      if (KIND[n.k].def === 'error') usesError = true;
      x += nodeSem(n, p.flows, rms);
    }
    x += flowsSem(p.flows);
    x += artifactsSem(p.annotations, p.groups);
    for (const g of p.groups || []) categories.push(g);
    x += '  </bpmn:process>\n';
    procs += x;
  }

  // DI
  let di = `  <bpmndi:BPMNDiagram id="Diagram_${spec.key}">\n    <bpmndi:BPMNPlane id="Plane_${spec.key}" bpmnElement="Collab_${spec.key}">\n`;
  const byId = { ...N };
  for (const p of inner) for (const a of p.annotations || []) byId[a.id] = a;
  for (const p of spec.pools) {
    const a = ACTOR[p.actor] || null;
    const pc = p.blackbox ? { fill: a.lane, stroke: a.stroke } : { fill: '#FFFFFF', stroke: '#1A2644' };
    di += `      <bpmndi:BPMNShape id="${p.id}_di" bpmnElement="${p.id}" isHorizontal="true"${colorAttrs(pc)}>${fmtB(p)}</bpmndi:BPMNShape>\n`;
    for (const l of p.laneGeo) {
      const ac = ACTOR[l.actor];
      di += `      <bpmndi:BPMNShape id="${l.id}_di" bpmnElement="${l.id}" isHorizontal="true"${colorAttrs({ fill: ac.lane, stroke: ac.stroke })}>${fmtB(l)}</bpmndi:BPMNShape>\n`;
    }
  }
  for (const p of inner) di += planeDi(p.nodes, p.flows, N, p.annotations, p.groups, byId);
  // Nachrichtenflüsse: Knoten oder geschlossener Pool auf beiden Seiten
  const poolById = Object.fromEntries(spec.pools.map(p => [p.id, p]));
  for (const m of spec.messages) {
    const sPool = poolById[m.from], tPool = poolById[m.to];
    const sNode = N[m.from], tNode = N[m.to];
    let wp, lx, ly;
    if (sPool) {   // aus einem geschlossenen Pool auf einen Knoten
      const tb = tNode.b, tx = CX(tb);
      const down = tNode.pool.y > sPool.y;
      wp = [[tx, down ? sPool.y + sPool.h : sPool.y], [tx, down ? tb.y : B(tb)]];
      lx = tx + 8; ly = rnd((wp[0][1] + wp[1][1]) / 2 - 14);
    } else {
      const sb = sNode.b, sx = CX(sb) + (m.dx || 0), sp = sNode.pool;
      const tp = tPool || tNode.pool;
      const down = tp.y > sp.y;
      const gapMid = down ? (sp.y + sp.h + tp.y) / 2 : (tp.y + tp.h + sp.y) / 2;
      if (tPool) wp = [[sx, down ? B(sb) : sb.y], [sx, down ? tPool.y : tPool.y + tPool.h]];
      else {
        const tb = tNode.b, tx = CX(tb);
        const y1 = down ? B(sb) : sb.y, y2 = down ? tb.y : B(tb);
        wp = Math.abs(sx - tx) < 1 ? [[sx, y1], [tx, y2]] : [[sx, y1], [sx, gapMid], [tx, gapMid], [tx, y2]];
      }
      lx = sx + 8; ly = rnd(gapMid - 14);
    }
    di += `      <bpmndi:BPMNEdge id="Msg_${m.from}_${m.to}_di" bpmnElement="Msg_${m.from}_${m.to}">${fmtWp(wp)}${labelXml({ x: lx, y: ly, w: 170, h: 27 })}</bpmndi:BPMNEdge>\n`;
  }
  di += '    </bpmndi:BPMNPlane>\n  </bpmndi:BPMNDiagram>\n';

  let defs = '';
  if (usesError || inner.some(p => p.nodes.some(n => n.k === 'boundaryErr')))
    defs += '  <bpmn:error id="Error_Pruefung" name="Prüfung nicht bestanden" errorCode="PRUEFUNG" />\n';
  for (const g of categories) defs += `  <bpmn:category id="Cat_${g.id}"><bpmn:categoryValue id="CV_${g.id}" value="${esc(g.label)}" /></bpmn:category>\n`;

  return '<?xml version="1.0" encoding="UTF-8"?>\n'
    + '<bpmn:definitions xmlns:bpmn="http://www.omg.org/spec/BPMN/20100524/MODEL" '
    + 'xmlns:bpmndi="http://www.omg.org/spec/BPMN/20100524/DI" xmlns:dc="http://www.omg.org/spec/DD/20100524/DC" '
    + 'xmlns:di="http://www.omg.org/spec/DD/20100524/DI" xmlns:bioc="http://bpmn.io/schema/bpmn/biocolor/1.0" '
    + 'xmlns:color="http://www.omg.org/spec/BPMN/non-normative/color/1.0" '
    + `id="Definitions_${spec.key}" targetNamespace="https://bedarfsanfrage.dihag-extern.com/bpmn" `
    + 'exporter="DIHAG BPMN-Generator (scripts/bpmn/generate-bpmn.js)" exporterVersion="2.0">\n'
    + defs + collab + procs + di
    + '</bpmn:definitions>\n';
}


/* ── Ausgabe ──────────────────────────────────────────────────────────── */
if (require.main === module) {
  const outDir = path.join(__dirname, '..', '..', 'docs', 'bpmn');
  fs.mkdirSync(outDir, { recursive: true });
  let rms = {};
  try { rms = JSON.parse(fs.readFileSync(path.join(outDir, 'rms-ids.json'), 'utf8')); } catch (e) { /* noch kein Import */ }
  for (const spec of MODELLE) {
    const xml = build(spec, rms);
    fs.writeFileSync(path.join(outDir, spec.file), xml, 'utf8');
    console.log(`geschrieben: docs/bpmn/${spec.file} (${(xml.length / 1024).toFixed(1)} KB)`);
  }
  // Modell-Liste für die Prozess-Seite: welche Datei, welche Kennung, wo im RMS
  const liste = {
    hinweis: 'Erzeugt von scripts/bpmn/generate-bpmn.js. Führend sind die Modelle im RMS.',
    rms: { url: 'https://rms.dihag.de', ablage: rms.ablage || RMS_ABLAGE, driveId: rms.driveId || '' },
    richtlinien: POLICIES,
    modelle: MODELLE.map(m => ({
      key: m.key, name: m.name, kennung: m.kennung, datei: 'docs/bpmn/' + m.file, rmsDatei: m.rmsDatei,
      tab: m.tab, haupt: !!m.haupt, von: m.von || '',
      unter: (m.pools.find(p => !p.blackbox).nodes || []).filter(n => n.k === 'call').map(n => n.ref),
      neben: m.neben || [],
      policies: m.policies || [],
      werke: m.werke || [],
      nurAdmin: !!m.nurAdmin,
      itemId: (rms.modelle && rms.modelle[m.key]) || '',
    })),
  };
  fs.writeFileSync(path.join(outDir, 'modelle.json'), JSON.stringify(liste, null, 2) + '\n', 'utf8');
  console.log('geschrieben: docs/bpmn/modelle.json');
}

module.exports = { MODELLE, build, processDoku };
