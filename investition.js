'use strict';
/* ── INVESTITIONEN (Reiter „Investitionen“, Werk ZAI, vorerst nur Admin) ──────────
   Investitionsantrag in der App statt im Forms-Formular. Vorlage ist der Ablauf in
   Eisenberg (Formular, Liste und Flow „Investitionsantrag“). Daten in der Liste
   „Investitionsantrag“ auf der Site des Werks (scripts/investition-liste-zai.ps1).
   Genehmigung: Fachbereichsleitung, Werkleitung, kaufmännische Leitung, ab 10.000 €
   Geschäftsführung, ab 25.000 € Holding, zuletzt Controlling. Bis der Flow für ZAI
   steht, trägt der Admin die Entscheidungen hier ein. Prozessmodell: docs/bpmn/04-….
   Nutzt aus app.js: $id, esc, fmtEuro, fmtDate, toast, gGet, gGetAll, gPost, gPatch,
   siteId, account, isAdmin, WERK, abteilungen, anhaengeHochladen, anhaengeLaden,
   attachmentLink. */

const INV_LISTE = 'Investitionsantrag';
const INV_STUFEN = [
  { key: 'fachbereich', label: 'Fachbereichsleitung',   ab: 0 },
  { key: 'werkleitung', label: 'Werkleitung',           ab: 0 },
  { key: 'kaufmaennisch', label: 'Kaufmännische Leitung', ab: 0 },
  { key: 'gf',          label: 'Geschäftsführung',      ab: 10000 },
  { key: 'holding',     label: 'Holding',               ab: 25000 },
  { key: 'controlling', label: 'Controlling',           ab: 0 },
];
const INV_ARTEN = ['Ersatz', 'Rationalisierung', 'Kapazitätserweiterung', 'Umwelt oder Arbeitssicherheit', 'Qualität'];
const INV_AMORT_ENDUNGEN = ['.xlsx', '.xls', '.xlsm'];
const INV_ANGEBOT_ENDUNGEN = ['.pdf', '.msg', '.eml', '.xlsx', '.xls', '.docx'];

/* ── Regeln (ohne DOM, tests/test-investition.mjs) ── */

// Stufen, die ein Antrag mit diesem Betrag durchläuft
function invStufenFuer(betrag) {
  const b = Number(betrag) || 0;
  return INV_STUFEN.filter(s => b >= s.ab);
}
// Stufe aus dem Status „In Genehmigung (X)“ oder „Nicht genehmigt (X)“
function invStufeAusStatus(status) {
  const m = String(status || '').match(/^(In Genehmigung|Nicht genehmigt) \((.+)\)$/);
  return m ? INV_STUFEN.find(s => s.label === m[2]) || null : null;
}
// Status nach einer Genehmigung der aktuellen Stufe
function invNachGenehmigung(status, betrag) {
  const stufen = invStufenFuer(betrag);
  const akt = invStufeAusStatus(status);
  if (!akt || !/^In Genehmigung/.test(status)) return null;
  const i = stufen.findIndex(s => s.key === akt.key);
  if (i < 0) return null;
  return i + 1 < stufen.length ? `In Genehmigung (${stufen[i + 1].label})` : 'Genehmigt';
}
const invStartStatus = () => `In Genehmigung (${INV_STUFEN[0].label})`;
function invGruppe(status) {
  const s = String(status || '');
  if (/^In Genehmigung/.test(s)) return 'offen';
  if (/^Nicht genehmigt/.test(s)) return 'abgelehnt';
  if (s === 'Genehmigt') return 'genehmigt';
  if (s === 'Bestellt' || s === 'Abgenommen') return 'umgesetzt';
  if (s === 'Zurückgezogen') return 'zurueck';
  return 'offen';
}

// Deutsche Schreibweise (18.500,50) und Punkt als Dezimalzeichen (18500.50) beide erlaubt
const invZahl = v => {
  let t = String(v ?? '').replace(/[ €%]/g, '').trim();
  if (!t) return null;
  if (t.includes(',')) t = t.split('.').join('').replace(',', '.');
  else if (/^[0-9]{1,3}([.][0-9]{3})+$/.test(t)) t = t.split('.').join('');
  const n = Number(t);
  return isNaN(n) ? null : n;
};
const invEndung = name => { const n = String(name || '').toLowerCase(); const p = n.lastIndexOf('.'); return p >= 0 ? n.slice(p) : ''; };

// Eingaben prüfen. d: Formularwerte, dateien: { amort: [File], angebot: [File] }. Liefert Fehlertexte.
function invPruefen(d, dateien) {
  const f = [];
  const pflicht = [['Abteilung', 'Abteilung'], ['EigenstaendigNutzbar', 'Eigenständig nutzbare Anlage'],
    ['WesentlicheVerbesserung', 'Wesentliche Verbesserung'], ['ImInvestitionsplan', 'Im Investitionsplan'],
    ['ArtDerInvestition', 'Art der Investition'], ['Title', 'Bezeichnung'], ['Beschreibung', 'Beschreibung'],
    ['GeplanterBeginn', 'Geplanter Beginn'], ['GeplanteFertigstellung', 'Geplante Fertigstellung']];
  for (const [k, l] of pflicht) if (!String(d[k] || '').trim()) f.push(`${l} fehlt.`);
  if (d.ArtDerInvestition && !INV_ARTEN.includes(d.ArtDerInvestition)) f.push('Art der Investition ist unbekannt.');
  const betrag = invZahl(d.Ausgaben);
  if (betrag == null || betrag <= 0) f.push('Vorgesehene Ausgaben fehlen.');
  if (d.GeplanterBeginn && d.GeplanteFertigstellung && d.GeplanteFertigstellung < d.GeplanterBeginn)
    f.push('Die Fertigstellung liegt vor dem Beginn.');
  const anteile = ['Zahlung1bis3', 'Zahlung4bis6', 'Zahlung7bis12'].map(k => invZahl(d[k]));
  if (anteile.some(a => a != null && (a < 0 || a > 100))) f.push('Ein Zahlungsanteil liegt nicht zwischen 0 und 100 %.');
  const summe = anteile.reduce((s, a) => s + (a || 0), 0);
  if (summe > 100) f.push(`Die Zahlungsanteile ergeben ${summe} %, mehr als 100 %.`);
  const amort = (dateien && dateien.amort) || [];
  if (!amort.length) f.push('Die Amortisationsrechnung (Excel) fehlt.');
  if (amort.some(x => !INV_AMORT_ENDUNGEN.includes(invEndung(x.name)))) f.push('Die Amortisationsrechnung muss eine Excel-Datei sein.');
  const ang = (dateien && dateien.angebot) || [];
  if (ang.some(x => !INV_ANGEBOT_ENDUNGEN.includes(invEndung(x.name)))) f.push('Angebote nur als PDF, Mail, Excel oder Word.');
  return f;
}

// Felder für SharePoint aus den Formularwerten
function invFelder(d) {
  const o = { Status: invStartStatus() };
  for (const k of ['Title', 'Abteilung', 'EigenstaendigNutzbar', 'WesentlicheVerbesserung', 'ImInvestitionsplan', 'ArtDerInvestition',
    'Beschreibung', 'AusfuehrendeFirmen', 'Kostenstelle']) { const v = String(d[k] || '').trim(); if (v) o[k] = v; }
  for (const k of ['GeplanterBeginn', 'GeplanteFertigstellung']) if (d[k]) o[k] = d[k];
  for (const k of ['Ausgaben', 'Zahlung1bis3', 'Zahlung4bis6', 'Zahlung7bis12']) { const n = invZahl(d[k]); if (n != null) o[k] = n; }
  return o;
}

// Genehmigungsverlauf: eine Zeile je Schritt, „Zeitpunkt;Stufe;Ergebnis;Person;Kommentar“.
// Der Kommentar steht zuletzt und darf Semikolons enthalten.
function invVerlaufZeile(stufe, ergebnis, person, kommentar, zeit) {
  const sauber = v => String(v || '').replace(/[\r\n]+/g, ' ').trim();
  return [zeit || new Date().toISOString(), sauber(stufe).replace(/;/g, ','), sauber(ergebnis).replace(/;/g, ','),
    sauber(person).replace(/;/g, ','), sauber(kommentar)].join(';');
}
function invVerlaufLesen(text) {
  return String(text || '').split(/\r?\n/).filter(z => z.trim()).map(z => {
    const t = z.split(';');
    return { zeit: t[0] || '', stufe: t[1] || '', ergebnis: t[2] || '', person: t[3] || '', kommentar: t.slice(4).join(';') };
  });
}

// Genehmigungsweg eines Antrags: je Stufe erledigt, aktuell, abgelehnt oder kommend
function invWeg(status, betrag) {
  const stufen = invStufenFuer(betrag);
  const akt = invStufeAusStatus(status);
  const g = invGruppe(status);
  return stufen.map((s, i) => {
    let zustand = 'kommend';
    if (g === 'genehmigt' || g === 'umgesetzt') zustand = 'erledigt';
    else if (akt) {
      const ai = stufen.findIndex(x => x.key === akt.key);
      if (i < ai) zustand = 'erledigt';
      else if (i === ai) zustand = g === 'abgelehnt' ? 'abgelehnt' : 'aktuell';
      else zustand = g === 'abgelehnt' ? 'entfaellt' : 'kommend';
    } else if (g === 'zurueck') zustand = 'entfaellt';
    return { ...s, zustand };
  });
}

/* ── Daten ── */
const INV = { listId: null, fehlt: false, items: [], geladen: false, ansicht: 'liste', id: null, filter: '' };

async function invLaden(neu) {
  if (INV.geladen && !neu) return;
  if (!INV.listId) {
    const r = await gGet(`/sites/${siteId}/lists?$select=id,displayName&$top=500`);
    const l = (r.value || []).find(x => String(x.displayName || '').trim().toLowerCase() === INV_LISTE.toLowerCase());
    if (!l) { INV.fehlt = true; INV.geladen = true; INV.items = []; return; }
    INV.listId = l.id; INV.fehlt = false;
  }
  INV.items = await gGetAll(`/sites/${siteId}/lists/${INV.listId}/items?$expand=fields&$top=500`);
  INV.items.sort((a, b) => Number(b.id) - Number(a.id));
  INV.geladen = true;
}
const invF = (i, k) => (i && i.fields ? i.fields[k] : undefined);
const invEuro = v => (v == null || v === '' ? '–' : fmtEuro(Number(v)));
const invDatum = v => (v ? fmtDate(v) : '–');
function invChip(status) {
  const g = invGruppe(status);
  return `<span class="inv-chip inv-${g}">${esc(status || '–')}</span>`;
}

/* ── Oberfläche ── */
async function initInvestition() {
  const root = $id('view-investition');
  if (!root) return;
  if (!(isAdmin() && WERK.investition)) { root.innerHTML = '<p class="st-leer">Nur für den Admin im Werk ZAI.</p>'; return; }
  if (!INV.geladen) root.innerHTML = '<p class="st-leer">Investitionsanträge werden geladen …</p>';
  try { await invLaden(); }
  catch (e) { root.innerHTML = `<p class="st-leer">Die Liste ließ sich nicht laden: ${esc(e.message)}</p>`; return; }
  invZeichnen();
}
function invZeigen(ansicht, id) { INV.ansicht = ansicht; INV.id = id || null; invZeichnen(); window.scrollTo(0, 0); }

function invZeichnen() {
  const root = $id('view-investition');
  if (!root) return;
  const kopf = `<div class="st-kopf"><div>
      <div class="st-eyebrow">Investitionen · Werk ${esc(werkLabel())} · nur Admin</div>
      <h1>Investitionsanträge</h1>
      <p class="st-lead">Antrag erfassen, Genehmigungsweg verfolgen, Bestellung und Abnahme eintragen. Den Ablauf zeigt der Reiter Prozess.</p>
    </div>
    ${INV.ansicht === 'liste' && !INV.fehlt ? `<button class="btn btn-primary" onclick="invZeigen('neu')">＋ Neuer Investitionsantrag</button>`
      : INV.ansicht !== 'liste' ? `<button class="btn btn-ghost" onclick="invZeigen('liste')">← Zur Übersicht</button>` : ''}
  </div>`;
  if (INV.fehlt) {
    root.innerHTML = `<div class="st-wrap">${kopf}<div class="st-karte"><h3>Die Liste fehlt noch</h3>
      <p class="st-leer">Auf der Site des Werks gibt es die Liste „${esc(INV_LISTE)}“ noch nicht. Anlegen mit
      <code>scripts/investition-liste-zai.ps1 -Schreiben</code>, danach die Seite neu laden.</p></div></div>`;
    return;
  }
  const inhalt = INV.ansicht === 'neu' ? invFormularHtml() : INV.ansicht === 'detail' ? invDetailHtml(INV.id) : invListeHtml();
  root.innerHTML = `<div class="st-wrap">${kopf}${inhalt}</div>`;
  if (INV.ansicht === 'neu') invFormularBinden();
  if (INV.ansicht === 'detail') invDetailBinden(INV.id);
}

function invListeHtml() {
  const items = INV.items;
  const summe = arr => arr.reduce((s, i) => s + (Number(invF(i, 'Ausgaben')) || 0), 0);
  const nach = g => items.filter(i => invGruppe(invF(i, 'Status')) === g);
  const kpi = (wert, label, unter, ton) => `<div class="st-kpi${ton ? ' st-' + ton : ''}"><div class="st-kpi-wert">${wert}</div><div class="st-kpi-label">${esc(label)}</div><div class="st-kpi-unter">${unter}</div></div>`;
  const offen = nach('offen'), gen = [...nach('genehmigt'), ...nach('umgesetzt')], ab = nach('abgelehnt');
  const gefiltert = INV.filter ? items.filter(i => invGruppe(invF(i, 'Status')) === INV.filter) : items;
  const filterKnopf = (g, t, n) => `<button class="sc-chip${INV.filter === g ? ' active' : ''}" onclick="INV.filter='${g}';invZeichnen()"><span class="sc-label">${esc(t)}</span><span class="sc-count">${n}</span></button>`;
  const zeilen = gefiltert.map(i => `
    <tr class="dt-zeile" onclick="invZeigen('detail','${esc(i.id)}')">
      <td>#${esc(i.id)}</td>
      <td class="dt-titel">${esc(invF(i, 'Title') || '–')}</td>
      <td>${esc(invF(i, 'Abteilung') || '–')}</td>
      <td>${esc(invF(i, 'ArtDerInvestition') || '–')}</td>
      <td class="dt-r">${invEuro(invF(i, 'Ausgaben'))}</td>
      <td>${invChip(invF(i, 'Status'))}</td>
      <td>${invDatum(i.createdDateTime)}</td>
    </tr>`).join('');
  return `
    <div class="st-kpis">
      ${kpi(String(items.length), 'Anträge', esc(fmtEuro(summe(items))) + ' vorgesehen')}
      ${kpi(String(offen.length), 'in Genehmigung', esc(fmtEuro(summe(offen))), offen.length ? 'warn' : '')}
      ${kpi(String(gen.length), 'genehmigt', esc(fmtEuro(summe(gen))) + ', davon bestellt ' + nach('umgesetzt').length, 'ok')}
      ${kpi(String(ab.length), 'nicht genehmigt', esc(fmtEuro(summe(ab))))}
    </div>
    <div class="status-chips" style="margin-bottom:12px">
      ${filterKnopf('', 'Alle', items.length)}${filterKnopf('offen', 'In Genehmigung', offen.length)}
      ${filterKnopf('genehmigt', 'Genehmigt', nach('genehmigt').length)}${filterKnopf('umgesetzt', 'Bestellt oder abgenommen', nach('umgesetzt').length)}
      ${filterKnopf('abgelehnt', 'Nicht genehmigt', ab.length)}
    </div>
    <div class="st-karte">
      ${gefiltert.length ? `<div class="dt-wrap"><table class="dt-table inv-tabelle"><thead><tr>
        <th>Nr.</th><th>Bezeichnung</th><th>Abteilung</th><th>Art</th><th class="dt-r">Ausgaben</th><th>Status</th><th>Angelegt</th>
      </tr></thead><tbody>${zeilen}</tbody></table></div>`
      : `<p class="st-leer">${items.length ? 'Kein Antrag in diesem Filter.' : 'Noch kein Investitionsantrag. Oben rechts legst du den ersten an.'}</p>`}
    </div>`;
}

function invWegHtml(status, betrag) {
  const sym = { erledigt: '✓', aktuell: '●', abgelehnt: '✗', kommend: '○', entfaellt: '–' };
  const text = { erledigt: 'genehmigt', aktuell: 'prüft gerade', abgelehnt: 'nicht genehmigt', kommend: 'folgt', entfaellt: 'entfällt' };
  return `<ol class="inv-weg">${invWeg(status, betrag).map(s => `
    <li class="inv-weg-${s.zustand}"><span class="inv-weg-sym" aria-hidden="true">${sym[s.zustand]}</span>
      <span class="inv-weg-name">${esc(s.label)}${s.ab ? ` <small>ab ${esc(s.ab.toLocaleString('de-DE'))} €</small>` : ''}</span>
      <span class="inv-weg-zustand">${text[s.zustand]}</span></li>`).join('')}</ol>`;
}

function invFormularHtml() {
  const jn = (name, werte) => `<div class="inv-jn" role="radiogroup">${werte.map(w =>
    `<label><input type="radio" name="${name}" value="${esc(w)}"> ${esc(w)}</label>`).join('')}</div>`;
  const abtListe = (abteilungen || []).map(a => `<option value="${esc(a)}">`).join('');
  return `<form id="inv-form" class="inv-form" novalidate>
    <div class="st-karte"><h3>1. Einordnung</h3><div class="form-grid">
      <div class="form-group"><label>Abteilung <span class="req">*</span></label>
        <input name="Abteilung" list="inv-abt" autocomplete="off" placeholder="z. B. Instandhaltung"><datalist id="inv-abt">${abtListe}</datalist></div>
      <div class="form-group"><label>Art der Investition <span class="req">*</span></label>
        <select name="ArtDerInvestition"><option value="">bitte wählen</option>${INV_ARTEN.map(a => `<option>${esc(a)}</option>`).join('')}</select></div>
      <div class="form-group"><label>Eigenständig nutzbare Anlage? <span class="req">*</span></label>${jn('EigenstaendigNutzbar', ['ja', 'nein'])}</div>
      <div class="form-group"><label>Wesentliche Verbesserung einer bestehenden Anlage? <span class="req">*</span></label>${jn('WesentlicheVerbesserung', ['ja', 'nein'])}</div>
      <div class="form-group"><label>Im Investitionsplan enthalten? <span class="req">*</span></label>${jn('ImInvestitionsplan', ['Ja', 'Nein'])}
        <small id="inv-plan-hinweis" class="inv-hinweis">Gemeint ist die jährliche CAPEX-Planung.</small></div>
    </div></div>

    <div class="st-karte"><h3>2. Vorhaben</h3><div class="form-grid">
      <div class="form-group full"><label>Bezeichnung <span class="req">*</span></label><input name="Title" maxlength="255" placeholder="kurz, z. B. Ersatz Sandmischer Linie 2"></div>
      <div class="form-group full"><label>Beschreibung <span class="req">*</span></label><textarea name="Beschreibung" rows="5" placeholder="Was wird angeschafft, warum, was passiert ohne die Investition?"></textarea></div>
      <div class="form-group"><label>Ausführende Firmen</label><input name="AusfuehrendeFirmen"></div>
      <div class="form-group"><label>Kostenstelle</label><input name="Kostenstelle"></div>
    </div></div>

    <div class="st-karte"><h3>3. Termine und Geld</h3><div class="form-grid">
      <div class="form-group"><label>Geplanter Beginn <span class="req">*</span></label><input type="date" name="GeplanterBeginn"></div>
      <div class="form-group"><label>Geplante Fertigstellung <span class="req">*</span></label><input type="date" name="GeplanteFertigstellung"></div>
      <div class="form-group"><label>Vorgesehene Ausgaben in € (netto) <span class="req">*</span></label><input name="Ausgaben" inputmode="decimal" placeholder="z. B. 18500"></div>
      <div class="form-group full"><label>Zahlungsplan ab Beginn (Anteil in %)</label>
        <div class="inv-zahlung">
          <label>Monat 1 bis 3<input name="Zahlung1bis3" inputmode="decimal"></label>
          <label>Monat 4 bis 6<input name="Zahlung4bis6" inputmode="decimal"></label>
          <label>Monat 7 bis 12<input name="Zahlung7bis12" inputmode="decimal"></label>
        </div><small id="inv-zahlung-summe" class="inv-hinweis"></small></div>
      <div class="form-group full"><label>Genehmigungsweg für diesen Betrag</label><div id="inv-weg-vorschau"></div></div>
    </div></div>

    <div class="st-karte"><h3>4. Anlagen</h3><div class="form-grid">
      <div class="form-group"><label>Amortisationsrechnung (Excel) <span class="req">*</span></label><input type="file" name="amort" accept=".xlsx,.xls,.xlsm"></div>
      <div class="form-group"><label>Angebote, falls vorhanden</label><input type="file" name="angebot" multiple accept=".pdf,.msg,.eml,.xlsx,.xls,.docx"></div>
    </div></div>

    <div id="inv-fehler" class="inv-fehler" hidden></div>
    <div class="inv-aktionen"><button type="button" class="btn btn-ghost" onclick="invZeigen('liste')">Abbrechen</button>
      <button type="submit" class="btn btn-primary" id="inv-senden">Antrag einreichen</button></div>
  </form>`;
}

function invFormWerte(form) {
  const d = {};
  for (const el of form.elements) {
    if (!el.name || el.type === 'file') continue;
    if (el.type === 'radio') { if (el.checked) d[el.name] = el.value; continue; }
    d[el.name] = el.value;
  }
  return d;
}

function invFormularBinden() {
  const form = $id('inv-form');
  if (!form) return;
  const vorschau = () => {
    const d = invFormWerte(form);
    $id('inv-weg-vorschau').innerHTML = invZahl(d.Ausgaben) ? invWegHtml(invStartStatus(), invZahl(d.Ausgaben))
      : '<span class="inv-hinweis">Erscheint, sobald die Ausgaben eingetragen sind.</span>';
    const summe = ['Zahlung1bis3', 'Zahlung4bis6', 'Zahlung7bis12'].reduce((s, k) => s + (invZahl(d[k]) || 0), 0);
    $id('inv-plan-hinweis').textContent = d.ImInvestitionsplan === 'Nein'
      ? 'Nicht in der CAPEX-Planung: Bitte in der Beschreibung begründen, warum die Investition nicht bis zur nächsten Planung warten kann.'
      : 'Gemeint ist die jährliche CAPEX-Planung.';
    $id('inv-zahlung-summe').textContent = summe ? `Zusammen ${summe} % im ersten Jahr${summe > 100 ? ', das sind mehr als 100 %' : ''}.` : '';
  };
  form.addEventListener('input', vorschau);
  vorschau();
  form.addEventListener('submit', async e => {
    e.preventDefault();
    const d = invFormWerte(form);
    const dateien = { amort: [...(form.elements.amort.files || [])], angebot: [...(form.elements.angebot.files || [])] };
    const fehler = invPruefen(d, dateien);
    const box = $id('inv-fehler');
    if (fehler.length) { box.hidden = false; box.innerHTML = '<b>Bitte noch ergänzen:</b><ul>' + fehler.map(x => `<li>${esc(x)}</li>`).join('') + '</ul>'; box.scrollIntoView({ block: 'center' }); return; }
    box.hidden = true;
    const knopf = $id('inv-senden'); knopf.disabled = true; knopf.textContent = 'Wird gespeichert …';
    try {
      const felder = invFelder(d);
      felder.Verlauf = invVerlaufZeile('Antrag', 'eingereicht', account?.name || account?.username || '', '');
      const neu = await gPost(`/sites/${siteId}/lists/${INV.listId}/items`, { fields: felder });
      const alle = [...dateien.amort, ...dateien.angebot];
      if (alle.length) {
        const erg = await anhaengeHochladen(neu.id, alle, { neu: true, liste: INV_LISTE }).catch(() => ({ ok: 0, fehler: alle.map(f => ({ name: f.name })) }));
        if (erg.fehler.length) toast(`Antrag gespeichert, aber ${erg.fehler.length} Anlage(n) nicht: ${erg.fehler.map(f => f.name).join(', ')}`, 'error');
      }
      toast('Investitionsantrag eingereicht ✓', 'success');
      await invLaden(true);
      invZeigen('detail', String(neu.id));
    } catch (err) {
      knopf.disabled = false; knopf.textContent = 'Antrag einreichen';
      box.hidden = false; box.textContent = 'Speichern ging nicht: ' + err.message;
    }
  });
}

function invDetailHtml(id) {
  const i = INV.items.find(x => String(x.id) === String(id));
  if (!i) return '<div class="st-karte"><p class="st-leer">Antrag nicht gefunden.</p></div>';
  const f = k => invF(i, k);
  const status = f('Status') || '';
  const betrag = Number(f('Ausgaben')) || 0;
  const zeile = (l, v) => `<div class="inv-feld"><span>${esc(l)}</span><b>${v}</b></div>`;
  const anteile = ['Zahlung1bis3', 'Zahlung4bis6', 'Zahlung7bis12'].map(k => f(k) != null && f(k) !== '' ? `${f(k)} %` : '–');
  const verlauf = invVerlaufLesen(f('Verlauf'));
  const offen = invGruppe(status) === 'offen';
  const akt = invStufeAusStatus(status);
  const nachGen = invGruppe(status) === 'genehmigt' || invGruppe(status) === 'umgesetzt';
  return `
    <div class="inv-detail-kopf"><h2>#${esc(i.id)} · ${esc(f('Title') || '')}</h2>${invChip(status)}</div>
    <div class="st-raster">
      <div class="st-karte"><h3>Antrag</h3>
        ${zeile('Abteilung', esc(f('Abteilung') || '–'))}${zeile('Art der Investition', esc(f('ArtDerInvestition') || '–'))}
        ${zeile('Eigenständig nutzbare Anlage', esc(f('EigenstaendigNutzbar') || '–'))}${zeile('Wesentliche Verbesserung', esc(f('WesentlicheVerbesserung') || '–'))}
        ${zeile('Im Investitionsplan', esc(f('ImInvestitionsplan') || '–'))}${zeile('Ausführende Firmen', esc(f('AusfuehrendeFirmen') || '–'))}
        ${zeile('Kostenstelle', esc(f('Kostenstelle') || '–'))}
        ${zeile('Geplant', `${invDatum(f('GeplanterBeginn'))} bis ${invDatum(f('GeplanteFertigstellung'))}`)}
        ${zeile('Vorgesehene Ausgaben', invEuro(f('Ausgaben')))}
        ${zeile('Zahlungsplan (Monat 1 bis 3 · 4 bis 6 · 7 bis 12)', anteile.join(' · '))}
        ${zeile('Angelegt', `${invDatum(i.createdDateTime)} von ${esc(i.createdBy?.user?.displayName || '–')}`)}
        <div class="inv-beschreibung">${esc(f('Beschreibung') || '')}</div>
      </div>
      <div class="st-karte"><h3>Genehmigungsweg</h3>${invWegHtml(status, betrag)}
        ${verlauf.length ? `<h3 style="margin-top:16px">Verlauf</h3><ul class="inv-verlauf">${verlauf.map(v =>
          `<li><b>${esc(v.stufe)}</b>: ${esc(v.ergebnis)}${v.person ? ' · ' + esc(v.person) : ''} · ${esc(invDatum(v.zeit))}${v.kommentar ? `<div class="inv-kommentar">${esc(v.kommentar)}</div>` : ''}</li>`).join('')}</ul>` : ''}
        ${offen && akt ? `<div class="inv-entscheid">
          <p class="inv-hinweis">Bis der Flow für ZAI steht, trägst du hier die Entscheidung der Stufe <b>${esc(akt.label)}</b> ein.</p>
          <textarea id="inv-kommentar" rows="2" placeholder="Kommentar (bei Ablehnung Pflicht)"></textarea>
          ${akt.key === 'controlling' ? `<div class="form-grid" style="margin-top:8px">
            <div class="form-group"><label>Investitionsnummer (Innenauftrag)</label><input id="inv-invnr" value="${esc(f('Investitionsnummer') || '')}"></div>
            <div class="form-group"><label>Anlagenummer</label><input id="inv-anlnr" value="${esc(f('Anlagenummer') || '')}"></div></div>` : ''}
          <div class="inv-aktionen"><button class="btn btn-danger" id="inv-ablehnen">✗ Nicht genehmigen</button>
            <button class="btn btn-success" id="inv-genehmigen">✓ ${esc(akt.label)} genehmigt</button></div>
        </div>` : ''}
      </div>
      <div class="st-karte"><h3>Anlagen</h3><div id="inv-anlagen"><span class="inv-hinweis">Wird geladen …</span></div></div>
      ${nachGen ? `<div class="st-karte"><h3>Umsetzung</h3><div class="form-grid">
        <div class="form-group"><label>Investitionsnummer (Innenauftrag)</label><input id="inv-u-invnr" value="${esc(f('Investitionsnummer') || '')}"></div>
        <div class="form-group"><label>Anlagenummer</label><input id="inv-u-anlnr" value="${esc(f('Anlagenummer') || '')}"></div>
        <div class="form-group"><label>Bestellnummer</label><input id="inv-u-best" value="${esc(f('Bestellnummer') || '')}"></div>
        <div class="form-group"><label>Datum Abnahme Anlage</label><input type="date" id="inv-u-abn" value="${esc(f('DatumAbnahme') ? toLocalInputDate(f('DatumAbnahme')) : '')}"></div>
        <div class="form-group full"><label>Rechnung/Zahlung</label><input id="inv-u-rech" value="${esc(f('RechnungZahlung') || '')}"></div>
      </div><div class="inv-aktionen"><button class="btn btn-primary" id="inv-u-speichern">Speichern</button></div>
      <p class="inv-hinweis">Mit Bestellnummer steht der Antrag auf Bestellt, mit Abnahmedatum auf Abgenommen.</p></div>` : ''}
    </div>`;
}

// Gespeicherte Werte gleich in die Anzeige übernehmen: Ein Abruf direkt nach dem Schreiben
// kann bei Graph noch den alten Stand liefern (Test am 08.12.2026). Die ganze Liste lädt
// danach im Hintergrund nach, ohne die Ansicht mit älteren Werten zu überschreiben.
async function invSpeichern(id, felder, meldung) {
  await gPatch(`/sites/${siteId}/lists/${INV.listId}/items/${id}/fields`, felder);
  toast(meldung, 'success');
  const lokal = INV.items.find(x => String(x.id) === String(id));
  if (lokal) Object.assign(lokal.fields, felder);
  invZeigen('detail', String(id));
  setTimeout(async () => {
    const stand = { ...(lokal ? lokal.fields : {}) };
    try { await invLaden(true); } catch { return; }
    const neu = INV.items.find(x => String(x.id) === String(id));
    if (neu && Object.keys(felder).some(k => String(neu.fields[k] ?? '') !== String(stand[k] ?? ''))) Object.assign(neu.fields, felder);
    if (INV.ansicht === 'detail' && String(INV.id) === String(id) && !document.querySelector('#view-investition :focus')) invZeichnen();
  }, 3000);
}

function invDetailBinden(id) {
  const i = INV.items.find(x => String(x.id) === String(id));
  if (!i) return;
  const anl = $id('inv-anlagen');
  anhaengeLaden(i.id, INV_LISTE).then(files => {
    anl.innerHTML = files.length ? files.map(attachmentLink).join('') : '<span class="inv-hinweis">Keine Anlagen.</span>';
  }).catch(() => { anl.innerHTML = '<span class="inv-hinweis">Anlagen ließen sich nicht laden.</span>'; });

  const status = invF(i, 'Status') || '';
  const akt = invStufeAusStatus(status);
  const ich = account?.name || account?.username || '';
  const verlaufPlus = z => [String(invF(i, 'Verlauf') || '').trim(), z].filter(Boolean).join('\n');
  const kommentar = () => ($id('inv-kommentar')?.value || '').trim();
  $id('inv-genehmigen')?.addEventListener('click', async e => {
    e.target.disabled = true;
    const felder = { Status: invNachGenehmigung(status, invF(i, 'Ausgaben')), Verlauf: verlaufPlus(invVerlaufZeile(akt.label, 'genehmigt', ich, kommentar())) };
    if (akt.key === 'controlling') {
      const inr = ($id('inv-invnr')?.value || '').trim(), anr = ($id('inv-anlnr')?.value || '').trim();
      if (inr) felder.Investitionsnummer = inr;
      if (anr) felder.Anlagenummer = anr;
    }
    try { await invSpeichern(i.id, felder, `${akt.label}: genehmigt ✓`); } catch (err) { e.target.disabled = false; toast('Speichern ging nicht: ' + err.message, 'error'); }
  });
  $id('inv-ablehnen')?.addEventListener('click', async e => {
    if (!kommentar()) { toast('Bitte einen Grund für die Ablehnung eintragen.', 'error'); $id('inv-kommentar').focus(); return; }
    e.target.disabled = true;
    try {
      await invSpeichern(i.id, { Status: `Nicht genehmigt (${akt.label})`, Verlauf: verlaufPlus(invVerlaufZeile(akt.label, 'nicht genehmigt', ich, kommentar())) },
        `${akt.label}: nicht genehmigt`);
    } catch (err) { e.target.disabled = false; toast('Speichern ging nicht: ' + err.message, 'error'); }
  });
  $id('inv-u-speichern')?.addEventListener('click', async e => {
    const wert = k => ($id(k)?.value || '').trim();
    const felder = { Investitionsnummer: wert('inv-u-invnr'), Anlagenummer: wert('inv-u-anlnr'), Bestellnummer: wert('inv-u-best'), RechnungZahlung: wert('inv-u-rech') };
    if (wert('inv-u-best')) { felder.Bestellt = 'Ja'; if (status === 'Genehmigt') felder.Status = 'Bestellt'; }
    if (wert('inv-u-abn')) { felder.DatumAbnahme = wert('inv-u-abn'); felder.Status = 'Abgenommen'; }
    e.target.disabled = true;
    try { await invSpeichern(i.id, felder, 'Umsetzung gespeichert ✓'); } catch (err) { e.target.disabled = false; toast('Speichern ging nicht: ' + err.message, 'error'); }
  });
}

if (typeof module !== 'undefined') module.exports = { INV_STUFEN, INV_ARTEN, invStufenFuer, invStufeAusStatus, invNachGenehmigung, invStartStatus,
  invGruppe, invPruefen, invFelder, invVerlaufZeile, invVerlaufLesen, invWeg, invZahl };
