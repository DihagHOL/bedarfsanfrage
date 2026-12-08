'use strict';
/* ── STEUERUNG (Reiter „Steuerung“, nur Admin) ────────────────────────────────
   Kennzahlen und Diagramme im Stil eines Controlling-Berichts: Eingang, Stand der
   Freigaben, Volumen nach Warengruppe, Abteilung und Lieferant, offene Anfragen nach
   Alter. Gezählt werden nur Anfragen ab dem Produktivstart (keine Archiv-Anfragen).
   Volumen ist der geschätzte Nettopreis aus der Anfrage.
   Nutzt aus app.js: $id, esc, fmtEuro, allItems, istArchiv, getStatusVal, getField,
   resolvedFields, isOverdue, freigabeStufen, WERK, isAdmin. */

let stZeitraum = 'alle';   // alle | 30 | 7

// Reihenfolge der Statusgruppen im Bericht (Pipeline von links nach rechts)
const ST_GRUPPEN = [
  { key: 'entwurf',     label: 'Auto-Entwurf',                 test: v => /entwurf|automatisch erstellt/.test(v) },
  { key: 'einkauf',     label: 'Beim Einkauf',                 test: v => /eingereicht|einkauf/.test(v) && !/strategisch/.test(v) },
  { key: 'controlling', label: 'Freigabe Controlling',         test: v => /controlling/.test(v) },
  { key: 'werkleitung', label: 'Freigabe Werkleitung',         test: v => /werkleitung/.test(v) },
  { key: 'strategisch', label: 'Freigabe strat. Einkauf',      test: v => /strategisch/.test(v) },
  { key: 'freigegeben', label: 'Freigegeben, nicht bestellt',  test: v => /^freigegeben$/.test(v) },
  { key: 'bestellt',    label: 'Bestellt',                     test: v => /^bestellt$|in bestellung/.test(v) },
  { key: 'abgelehnt',   label: 'Abgelehnt',                    test: v => /abgelehnt/.test(v) },
  { key: 'ohne',        label: 'Erledigt ohne Bestellung',     test: v => /erledigt|abgeschlossen/.test(v) },
  { key: 'zurueck',     label: 'Zurückgezogen',                test: v => /zur[üu]ck|abgebrochen|storniert/.test(v) },
];
function stGruppe(status) {
  const v = String(status || 'Eingereicht').toLowerCase().trim();
  return (ST_GRUPPEN.find(g => g.test(v)) || ST_GRUPPEN[1]).key;
}

/* Reine Auswertung, ohne DOM (tests/test-steuerung.mjs).
   h liefert je Anfrage: status, preis, istPreis (tatsächlich), feld(k), archiv, ueberfaellig, stufen, erstellt (ms). */
function stKennzahlen(items, h, jetzt, tage) {
  const ab = tage ? jetzt - tage * 864e5 : -Infinity;
  const liste = items.filter(i => !h.archiv(i) && h.erstellt(i) >= ab);
  const summe = arr => arr.reduce((s, i) => s + h.preis(i), 0);
  const nach = key => liste.filter(i => stGruppe(h.status(i)) === key);

  const pipeline = ST_GRUPPEN.map(g => { const a = nach(g.key); return { key: g.key, label: g.label, n: a.length, vol: summe(a) }; });
  const pg = Object.fromEntries(pipeline.map(p => [p.key, p]));
  const abgeschlossen = pg.bestellt.n + pg.abgelehnt.n + pg.ohne.n + pg.zurueck.n;
  const inFreigabe = pg.controlling.n + pg.werkleitung.n + pg.strategisch.n;

  // Tatsächlicher gegen geschätzten Preis, nur bestellte Anfragen mit beiden Werten
  const mitIst = nach('bestellt').filter(i => h.istPreis(i) > 0 && h.preis(i) > 0);
  const geschSum = summe(mitIst), istSum = mitIst.reduce((s, i) => s + h.istPreis(i), 0);

  // Eingang je Kalenderwoche (Montag als Wochenbeginn)
  const montag = t => { const d = new Date(t); d.setHours(0, 0, 0, 0); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return d.getTime(); };
  const wochen = {};
  for (const i of liste) { const w = montag(h.erstellt(i)); (wochen[w] = wochen[w] || { n: 0, vol: 0 }); wochen[w].n++; wochen[w].vol += h.preis(i); }
  const wStart = liste.length ? Math.min(...Object.keys(wochen).map(Number)) : montag(jetzt);
  const eingang = [];
  for (let w = wStart; w <= montag(jetzt); w = montag(w + 8 * 864e5)) eingang.push({ woche: w, n: (wochen[w] || {}).n || 0, vol: (wochen[w] || {}).vol || 0 });

  // Rangliste nach Volumen
  const rang = (arr, feld, max = 8) => {
    const m = {};
    for (const i of arr) {
      const k = String(h.feld(i, feld) || '').trim() || 'ohne Angabe';
      (m[k] = m[k] || { label: k, n: 0, vol: 0 }); m[k].n++; m[k].vol += h.preis(i);
    }
    return Object.values(m).sort((a, b) => b.vol - a.vol || b.n - a.n).slice(0, max);
  };
  const ohneAbbruch = liste.filter(i => !['abgelehnt', 'zurueck', 'entwurf'].includes(stGruppe(h.status(i))));
  const vergeben = [...nach('bestellt'), ...nach('freigegeben')];

  // Offene Anfragen nach Alter (Einkauf und Freigabestufen, ohne Entwürfe)
  const offen = liste.filter(i => ['einkauf', 'controlling', 'werkleitung', 'strategisch', 'freigegeben'].includes(stGruppe(h.status(i))));
  const alter = [
    { label: 'bis 2 Tage', max: 2 }, { label: '3 bis 7 Tage', max: 7 }, { label: '8 bis 14 Tage', max: 14 }, { label: 'über 14 Tage', max: Infinity },
  ].map((b, idx, alle) => {
    const min = idx ? alle[idx - 1].max : -Infinity;
    const a = offen.filter(i => { const d = (jetzt - h.erstellt(i)) / 864e5; return d > min && d <= b.max; });
    return { label: b.label, n: a.length, vol: summe(a) };
  });

  // Welche Freigabestufen die Anfragen brauchen (nach den Regeln des Flows)
  const stufen = { Controlling: 0, Werkleitung: 0, 'strategischer Einkauf': 0 };
  for (const i of ohneAbbruch) for (const s of h.stufen(i)) if (s in stufen) stufen[s]++;

  return {
    anzahl: liste.length, volumen: summe(liste),
    bestellt: pg.bestellt, freigegeben: pg.freigegeben,
    inFreigabe, inFreigabeVol: pg.controlling.vol + pg.werkleitung.vol + pg.strategisch.vol,
    beimEinkauf: pg.einkauf,
    ueberfaellig: nach('einkauf').filter(h.ueberfaellig).length,   // über 48 Std offen, nur die beim Einkauf
    bestellquote: abgeschlossen ? pg.bestellt.n / abgeschlossen : null,
    ablehnquote: abgeschlossen ? pg.abgelehnt.n / abgeschlossen : null,
    preisAbweichung: geschSum ? istSum / geschSum - 1 : null, preisBasis: mitIst.length,
    pipeline, eingang, alter,
    stufen: Object.entries(stufen).map(([label, n]) => ({ label, n })), stufenBasis: ohneAbbruch.length,
    warengruppen: rang(ohneAbbruch, 'Warengruppe'),
    abteilungen: rang(ohneAbbruch, 'Abteilung'),
    lieferanten: rang(vergeben, 'Lieferant'),
  };
}

/* ── Darstellung ── */
function stHelfer() {
  const zahl = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
  const feld = (i, k) => getField(i, resolvedFields[k] || k);
  return {
    status: i => getStatusVal(i),
    preis: i => zahl(feld(i, 'GeschaetzterPreis')),
    istPreis: i => zahl(feld(i, 'TatsaechlicherPreis')),
    feld,
    archiv: i => istArchiv(i),
    ueberfaellig: i => isOverdue(i),
    erstellt: i => Date.parse(i.createdDateTime || '') || 0,
    stufen: i => {
      const lb = feld(i, 'LeadBuyerAbschluss');
      return freigabeStufen(zahl(feld(i, 'GeschaetzterPreis')), lb === true || /^(true|ja|yes|1)$/i.test(String(lb || '')),
        feld(i, 'Beschaffungslogik'), feld(i, 'Warengruppe'));
    },
  };
}

const stTEuro = v => Math.abs(v) >= 10000 ? (v / 1000).toLocaleString('de-DE', { maximumFractionDigits: 0 }) + ' T€' : fmtEuro(v);
const stProzent = v => v == null ? 'k. A.' : (v * 100).toLocaleString('de-DE', { maximumFractionDigits: 0 }) + ' %';

function stKpi(wert, label, unter, ton) {
  return `<div class="st-kpi${ton ? ' st-' + ton : ''}"><div class="st-kpi-wert">${wert}</div>`
    + `<div class="st-kpi-label">${esc(label)}</div>${unter ? `<div class="st-kpi-unter">${unter}</div>` : ''}</div>`;
}

// Liegende Balken: Beschriftung, Balken, Wert rechts. mass = 'vol' oder 'n'.
function stBalken(zeilen, mass, leer) {
  if (!zeilen.length || zeilen.every(z => !z[mass])) return `<p class="st-leer">${esc(leer || 'Keine Daten im Zeitraum.')}</p>`;
  const max = Math.max(...zeilen.map(z => z[mass])) || 1;
  return `<div class="st-hbars">${zeilen.map(z => `
    <div class="st-hbar" title="${esc(z.label)}: ${z.n} Anfragen, ${esc(fmtEuro(z.vol || 0))}">
      <span class="st-hbar-label">${esc(z.label)}</span>
      <span class="st-hbar-spur"><span class="st-hbar-fill${z.ton ? ' st-' + z.ton : ''}" style="width:${Math.max(z[mass] ? 2 : 0, z[mass] / max * 100).toFixed(1)}%"></span></span>
      <span class="st-hbar-wert">${mass === 'vol' ? esc(stTEuro(z.vol)) + `<small>${z.n}</small>` : z.n + (z.vol != null ? `<small>${esc(stTEuro(z.vol))}</small>` : '')}</span>
    </div>`).join('')}</div>`;
}

// Stehende Balken je Kalenderwoche
function stWochen(eingang) {
  if (!eingang.length) return '<p class="st-leer">Keine Daten im Zeitraum.</p>';
  const max = Math.max(...eingang.map(w => w.n)) || 1;
  const kw = t => { const d = new Date(t); d.setDate(d.getDate() + 3); const j = new Date(d.getFullYear(), 0, 4);
    return 1 + Math.round(((d - j) / 864e5 - 3 + ((j.getDay() + 6) % 7)) / 7); };
  return `<div class="st-vbars">${eingang.map(w => `
    <div class="st-vbar" title="KW ${kw(w.woche)}: ${w.n} Anfragen, ${esc(fmtEuro(w.vol))}">
      <span class="st-vbar-wert">${w.n}</span>
      <span class="st-vbar-spur"><span class="st-vbar-fill" style="height:${(w.n / max * 100).toFixed(1)}%"></span></span>
      <span class="st-vbar-label">KW ${kw(w.woche)}</span>
      <span class="st-vbar-vol">${esc(stTEuro(w.vol))}</span>
    </div>`).join('')}</div>`;
}

function stKarte(titel, inhalt, hinweis, breit) {
  return `<div class="st-karte${breit ? ' st-breit' : ''}"><h3>${esc(titel)}</h3>${inhalt}${hinweis ? `<p class="st-hinweis">${hinweis}</p>` : ''}</div>`;
}

function initSteuerung() {
  const root = $id('view-steuerung');
  if (!root) return;
  if (!isAdmin()) { root.innerHTML = '<p class="st-leer">Nur für den Admin.</p>'; return; }
  const k = stKennzahlen(allItems, stHelfer(), Date.now(), stZeitraum === 'alle' ? 0 : Number(stZeitraum));
  const abText = WERK.produktivAbText ? `ab dem Produktivstart am ${WERK.produktivAbText}` : 'alle Anfragen';
  const zr = { alle: WERK.produktivAbText ? `Seit ${WERK.produktivAbText}` : 'Gesamter Zeitraum', 30: 'Letzte 30 Tage', 7: 'Letzte 7 Tage' };
  const ton = { controlling: 'warn', werkleitung: 'warn', strategisch: 'warn', freigegeben: 'akzent', bestellt: 'ok', abgelehnt: 'grau', zurueck: 'grau', ohne: 'grau', entwurf: 'grau' };
  const abw = k.preisAbweichung;

  root.innerHTML = `
    <div class="st-wrap">
      <div class="st-kopf">
        <div>
          <div class="st-eyebrow">Steuerung · Werk ${esc(werkLabel())} · nur Admin</div>
          <h1>Bedarfsanfragen im Überblick</h1>
          <p class="st-lead">Gezählt werden ${esc(abText)}, Archiv-Anfragen nicht. Volumen ist der geschätzte Nettopreis aus der Anfrage.</p>
        </div>
        <label class="st-zeitraum">Zeitraum
          <select id="st-zeitraum" onchange="stZeitraum=this.value;initSteuerung()">
            ${Object.entries(zr).map(([v, t]) => `<option value="${v}"${String(stZeitraum) === v ? ' selected' : ''}>${esc(t)}</option>`).join('')}
          </select>
        </label>
      </div>

      <div class="st-kpis">
        ${stKpi(String(k.anzahl), 'Anfragen', esc(stTEuro(k.volumen)) + ' angefragt')}
        ${stKpi(String(k.bestellt.n), 'bestellt', esc(stTEuro(k.bestellt.vol)) + ' · Quote ' + stProzent(k.bestellquote), 'ok')}
        ${stKpi(String(k.freigegeben.n), 'freigegeben, nicht bestellt', esc(stTEuro(k.freigegeben.vol)) + ' warten auf Bestellung', k.freigegeben.n ? 'akzent' : '')}
        ${stKpi(String(k.inFreigabe), 'in der Freigabe', esc(stTEuro(k.inFreigabeVol)) + ' bei Controlling, Werkleitung, strat. Einkauf', k.inFreigabe ? 'warn' : '')}
        ${stKpi(String(k.beimEinkauf.n), 'beim Einkauf', k.ueberfaellig + ' davon über 48 Std offen', k.ueberfaellig ? 'rot' : '')}
        ${stKpi(stProzent(k.ablehnquote), 'Ablehnungsquote', 'der abgeschlossenen Anfragen')}
        ${stKpi(abw == null ? 'k. A.' : (abw > 0 ? '+' : '') + stProzent(abw), 'Preis tatsächlich gegen geschätzt',
          k.preisBasis ? `über ${k.preisBasis} bestellte Anfragen mit beiden Preisen` : 'noch keine Bestellung mit tatsächlichem Preis', abw != null && abw > 0.05 ? 'rot' : '')}
      </div>

      <div class="st-raster">
        ${stKarte('Eingang je Kalenderwoche', stWochen(k.eingang), 'Anzahl neuer Anfragen, darunter ihr Volumen.', true)}
        ${stKarte('Stand der Anfragen', stBalken(k.pipeline.filter(p => p.n).map(p => ({ ...p, ton: ton[p.key] })), 'n'), 'Anzahl je Stand, rechts klein das Volumen.')}
        ${stKarte('Offene Anfragen nach Alter', stBalken(k.alter.map((a, i) => ({ ...a, ton: i >= 2 ? 'rot' : i === 1 ? 'warn' : '' })), 'n', 'Keine offenen Anfragen.'),
          'Beim Einkauf, in der Freigabe oder freigegeben und noch nicht bestellt, gezählt ab Anlage.')}
        ${stKarte('Volumen nach Warengruppe', stBalken(k.warengruppen, 'vol'), 'Top 8, ohne abgelehnte, zurückgezogene und Entwürfe. Rechts klein die Anzahl.')}
        ${stKarte('Volumen nach Abteilung', stBalken(k.abteilungen, 'vol'), 'Top 8, wie links.')}
        ${stKarte('Lieferanten mit Freigabe oder Bestellung', stBalken(k.lieferanten, 'vol', 'Noch keine Freigabe oder Bestellung.'), 'Top 8 nach Volumen, Lieferant 1 der Anfrage.')}
        ${stKarte('Benötigte Freigabestufen', stBalken(k.stufen.map(s => ({ ...s, vol: null })), 'n'),
          `Von ${k.stufenBasis} Anfragen (ohne abgelehnte, zurückgezogene und Entwürfe), nach den Regeln des Flows. Der Einkauf gibt immer frei.`)}
      </div>
    </div>`;
}

if (typeof module !== 'undefined') module.exports = { stKennzahlen, stGruppe, ST_GRUPPEN };
