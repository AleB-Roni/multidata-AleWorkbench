// ==UserScript==
// @name         MultiData Werkbank (Beta)
// @namespace    https://github.com/lukasebner1998-ship-it/multidata-werkbank
// @version      1.8.0.40
// @description  Ticket-Werkbank für MultiData: Suche, Tickets & Kommentare bearbeiten, Zeiten buchen, Mails senden, Anhänge, Ticket anlegen, QuickClose
// @author       Lukas Ebner
// @match        https://csp.synaforce.com/mdweb/*
// @match        https://*.app.personio.com/my-desk*
// @homepageURL  https://github.com/AleB-Roni/multidata-AleWorkbench
// @updateURL    https://raw.githubusercontent.com/AleB-Roni/multidata-AleWorkbench/main/beta/multidata-werkbank.user.js
// @downloadURL  https://raw.githubusercontent.com/AleB-Roni/multidata-AleWorkbench/main/beta/multidata-werkbank.user.js
// @require      https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js#sha256-rMfkFFWoB2W1/Zx+4bgHim0WC7vKRVrq6FTeZclH1Z4=
// @require      https://cdn.jsdelivr.net/npm/docx-preview@0.4.1/dist/docx-preview.min.js#sha256-xKEzxloRJ5njWxQ8Vy3/+ekjo785tf07B6BqoPj1MMI=
// @require      https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js#sha256-zAFRMKqFIefwiPiImOupSczcv7ON8L0Sm0S3Jzw6b0E=
// @grant        none
// @run-at       document-start
// ==/UserScript==

/*
 * Aufbau
 *  1. Konfiguration       – feste Werte; kundenspezifisches steht NICHT im Code, sondern in der Team-Konfiguration (⚙)
 *  2. Hilfsfunktionen     – Zeit, HTML, Speicher (localStorage = Browser, sessionStorage = einzelner Tab), Protokoll
 *  3. Synchronisation     – Ereignisse zwischen mehreren Werkbank-Tabs (BroadcastChannel + storage-Events)
 *  4. API-Schicht         – interne /mdapi der MultiData-Weboberfläche mit der eigenen Sitzung
 *  5. Fachfunktionen      – Tickets, Kommentare, Anhänge, Inbox, Einstellungen, Team-Konfiguration
 *  6. Oberfläche          – Tabs: Inbox | Suche | Ticket | Zeiten | Neues Ticket | Entwürfe | Protokoll | ⚙
 *
 * Alle Schreibaktionen prüfen nach dem Speichern, ob MultiData die Werte übernommen hat, und melden
 * die Änderung an alle offenen Werkbank-Tabs. Destruktive Aktionen brauchen einen zweiten Klick.
 */
(function () {
  'use strict';
  // Bibliotheken für die Datei-Vorschau (per @require geladen, mit Prüfsumme): sofort übernehmen und aus dem
  // Seitenkontext entfernen, damit MultiData eigene Versionen (z. B. JSZip für den Excel-Export) ungestört nutzt.
  /* global XLSX, docx */
  const LIBS = {
    XLSX: typeof XLSX !== 'undefined' ? XLSX : window.XLSX,
    docx: typeof docx !== 'undefined' ? docx : window.docx,
  };
  for (const k of ['JSZip', 'docx', 'XLSX']) { try { delete window[k]; } catch { /* nicht löschbar */ } }
  if (window.__mdqtLoaded || location.protocol === 'about:') return;
  window.__mdqtLoaded = true;
  const WB_ORIGIN = 'https://csp.synaforce.com';
  // In Personio läuft nur der Helfer für „Aus Personio holen“ – und nur, wenn die Werkbank das Fenster dafür geöffnet hat.
  if (/\.personio\.(com|de)$/.test(location.hostname)) { personioHelper(); return; }
  // Läuft schon beim Seitenstart: Adresse sichern (#werkbank/… bzw. #mdopen/…), bevor MultiData sie umschreibt.
  const START_HASH = location.hash;
  // Personio-Rückgabe über die Adresse (falls das Personio-Fenster die Verbindung zur Werkbank verloren hat, z. B. nach SSO-Anmeldung)
  if (START_HASH.startsWith('#mdqt-personio=')) {
    try {
      const m = JSON.parse(decodeURIComponent(START_HASH.slice(15)));
      const pend = JSON.parse(localStorage.getItem('mdqt.personioPending') || 'null');
      if (pend && m && m.nonce === pend.nonce) localStorage.setItem('mdqt.personioResult', JSON.stringify({ ...m, at: Date.now() })); // offene Werkbank-Tabs übernehmen es (storage-Ereignis)
    } catch { /* ungültig */ }
    history.replaceState(null, '', location.pathname + location.search);
    window.close(); // vom Werkbank-Klick geöffnetes Fenster; bleibt es offen, lädt hier einfach MultiData
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', main, { once: true }); else main();

  // ---------------------------------------------------------------------------
  // Personio-Helfer (läuft im kleinen Personio-Fenster, das „⟳ Aus Personio holen“ öffnet)
  // Personio erlaubt der Werkbank keinen direkten Zugriff (kein CORS, kein Einbetten). Deshalb liest dieses Fenster mit der
  // eigenen Personio-Anmeldung den Stundenzettel (dieselbe Schnittstelle wie „Stundenzettel exportieren“), schickt die
  // Arbeitsminuten je Tag an die Werkbank zurück und schließt sich. Ohne ?mdqt-import=… in der Adresse passiert nichts.
  // ---------------------------------------------------------------------------
  function personioHelper() {
    let req;
    try { req = JSON.parse(new URLSearchParams(location.search).get('mdqt-import') || 'null'); } catch { req = null; }
    if (!req || !/^[\w-]{8,64}$/.test(req.nonce || '') || !/^\d{4}-\d{2}-\d{2}$/.test(req.from || '') || !/^\d{4}-\d{2}-\d{2}$/.test(req.to || '')) return;
    const pad2 = n => String(n).padStart(2, '0');
    const iso = d => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
    let box = null;
    const show = (text, kind) => {
      const put = () => {
        if (!box) { box = document.createElement('div'); box.style.cssText = 'position:fixed;left:16px;right:16px;top:16px;z-index:2147483647;padding:14px 16px;border-radius:8px;font:14px/1.4 Arial,sans-serif;box-shadow:0 4px 18px rgba(0,0,0,.25)'; document.body.appendChild(box); }
        box.style.background = kind === 'err' ? '#ffebee' : kind === 'ok' ? '#e8f5e9' : '#fff';
        box.style.border = '2px solid ' + (kind === 'err' ? '#c62828' : '#00897b');
        box.textContent = '⚡ Werkbank: ' + text;
      };
      if (document.body) put(); else document.addEventListener('DOMContentLoaded', put, { once: true });
    };
    const send = data => {
      const m = { type: 'mdqt-personio', nonce: req.nonce, ...data };
      let viaOpener = false;
      try { if (window.opener && !window.opener.closed) { window.opener.postMessage(m, WB_ORIGIN); viaOpener = true; } } catch { /* Verbindung getrennt */ }
      if (viaOpener) { setTimeout(() => window.close(), data.error ? 6000 : 900); return; }
      // Verbindung zur Werkbank verloren (z. B. nach Anmeldung über Microsoft): über die Adresse zurückgeben
      location.replace(WB_ORIGIN + '/mdweb/rwi/HOME/0#mdqt-personio=' + encodeURIComponent(JSON.stringify(m)));
    };
    const getJson = async url => {
      const r = await fetch(url, { credentials: 'include', headers: { accept: 'application/json' } });
      if (r.status === 401 || r.status === 403) throw Object.assign(new Error('Nicht bei Personio angemeldet.'), { login: true });
      if (!r.ok) throw new Error(`Personio antwortet mit HTTP ${r.status}.`);
      return r.json();
    };
    (async () => {
      show('Hole Arbeitszeiten aus Personio …');
      // eigene Mitarbeiter-ID steht im Dashboard; alternativ in der laufenden Stempeluhr
      const html = await (await fetch('/my-desk', { credentials: 'include' })).text();
      let id = (html.match(/"employeeId"\s*:\s*"?(\d+)/) || [])[1];
      if (!id) { try { id = String((await getJson('/svc/attendance-bff/time-tracking-widget'))?.data?.current_active_time_clock_session?.employee_id || ''); } catch { /* ignore */ } }
      if (!id) throw Object.assign(new Error('Mitarbeiter-ID nicht gefunden – bitte bei Personio anmelden.'), { login: true });
      const tz = Intl.DateTimeFormat().resolvedOptions().timeZone || 'Europe/Berlin';
      const today = iso(new Date()), to = req.to > today ? today : req.to;
      const days = [];
      // monatsweise abfragen (wie die Monatsansicht in Personio)
      for (let a = req.from; a <= to;) {
        const d = new Date(a + 'T12:00:00'), endOfMonth = iso(new Date(d.getFullYear(), d.getMonth() + 1, 0)), b = endOfMonth < to ? endOfMonth : to;
        const j = await getJson(`/svc/attendance-bff/v1/timesheet/${id}?start_date=${a}&end_date=${b}&timezone=${encodeURIComponent(tz)}`);
        for (const t of j.timecards || []) {
          if (!t.date || t.date < req.from || t.date > to) continue;
          const work = (t.periods || []).filter(p => p.type !== 'break');
          days.push({
            d: t.date,
            min: work.reduce((s, p) => s + (Number(p.duration_in_minutes) || 0), 0), // wie der CSV-Export: laufende Zeit zählt noch nicht
            run: work.some(p => !p.end),                                            // Stempeluhr läuft noch
            soll: t.target_hours?.effective_work_duration_minutes ?? null,
            abs: [...new Set((t.time_off?.items || []).map(i => i.name).filter(Boolean))].join(', '),
          });
        }
        a = iso(new Date(d.getFullYear(), d.getMonth() + 1, 1));
      }
      show(`✔ ${days.length} Tage übertragen – Fenster schließt sich.`, 'ok');
      send({ days, from: req.from, to, employeeId: id });
    })().catch(e => {
      show((e.login ? 'Bitte zuerst bei Personio anmelden und danach in der Werkbank erneut auf „Aus Personio holen“ klicken. ' : '') + '(' + e.message + ')', 'err');
      send({ error: e.message, login: !!e.login });
    });
  }

  function main() {

  // ===========================================================================
  // 1. Konfiguration
  // ===========================================================================
  const CFG = {
    tokenKey: 'csp.synaforce.com/mdweb#system/accessToken',
    // Alle Speicher-Schlüssel an einer Stelle (localStorage, gilt für alle Tabs dieses Browsers)
    store: {
      recent: 'mdqt.recentCustomers', filters: 'mdqt.filters', log: 'mdqt.log', drafts: 'mdqt.drafts', size: 'mdqt.size',
      settings: 'mdqt.settings', inbox: 'mdqt.inbox', sections: 'mdqt.sections', comments: 'mdqt.comments', personio: 'mdqt.personio',
      timesView: 'mdqt.timesView', templates: 'mdqt.searchTemplates', team: 'mdqt.team', facetSort: 'mdqt.facetSort',
      history: 'mdqt.ticketHistory', topics: 'mdqt.topics', personioInfo: 'mdqt.personioInfo', personioPending: 'mdqt.personioPending', personioResult: 'mdqt.personioResult',
    },
    legacyKeys: ['mdqt.myCustomers', 'mdqt.lastText', 'mdqt.graph', 'mdqt.authResult'], // Reste älterer Versionen, werden beim Start entfernt
    pollTicketSec: 45,           // offenes Ticket auf Änderungen von außen prüfen
    pollSearchSec: 120,          // offene Suchergebnisse auffrischen
    inboxIntervalMin: 5,        // Inbox automatisch alle n Minuten aktualisieren
    inboxDays: 14,              // Zeitraum für Kundenantworten / Kommentare in der Inbox
    appHash: '#werkbank',        // App-Modus: …/mdweb/rwi/HOME/0#werkbank[/ticket/<Nr> | /search | /times …]
    maxUploadMB: 25,
    fonts: ['Arial', 'Consolas', 'Calibri', 'Segoe UI', 'Verdana', 'Tahoma', 'Times New Roman', 'Courier New'],
    defaultFont: 'Arial',
    fontSizes: [8, 9, 10, 11, 12, 14, 16, 18, 24],
    defaultFontSize: 10,
    roundTo: 15,               // Buchung in 15-Minuten-Schritten, immer aufrunden
    maxHours: 12,              // Plausibilitätsgrenze pro Buchung
    defaultStartIfPast: 9 * 60, // Startzeit (Minuten) bei Buchung auf vergangene Tage
    defaultKontaktart: 'SUPPORT',
    searchLimit: 300,
    apiTimeoutSec: 30,           // Lesezugriffe: danach einmal wiederholen, dann Fehlermeldung statt endlosem „Lade …“
    writeTimeoutSec: 120,        // Schreibzugriffe (Speichern, Mail senden)
    commentBatch: 15,            // Kommentare in Portionen aufbauen, damit der Tab sofort reagiert
    bigHtmlMB: 3,                // größere Kommentare (z. B. viele eingebettete Bilder) erst auf Klick anzeigen
    intern: { pattern: 'Zeiten {K} {MON} {YY}', priority: 4, status: 'WI' }, // monatliches internes Zeiten-Ticket
    // Priorität (MultiData-Feld PRIORITY; 3 = normal)
    priorities: [[1, 'Kritisch', '#b71c1c'], [2, 'Hoch', '#ef6c00'], [3, 'Normal', '#fbc02d'], [4, 'Niedrig', '#4fc3f7'], [5, 'Sehr niedrig', '#90a4ae']],
    // Farbcodierung Arbeitstage im Zeiten-Tab
    dayColors: { low: 6 },       // 0 h = rot, < 6 h = gelb, ≥ 6 h = grün
    personioRoundMin: 7,         // Personio: ab 7 Restminuten auf die nächste Viertelstunde aufrunden
    personioUrl: 'https://synaforce-gmbh.app.personio.com', // Vorgabe; änderbar unter ⚙ → Personio
    statuses: [
      ['N', 'Neu', '#e53935'], ['NR', 'Wieder neu', '#e53935'], ['NK', 'Kontaktaufnahme', '#f9a825'],
      ['W', 'In Arbeit', '#1e3fff'], ['WE', 'Warten auf Antwort', '#455a64'], ['WF', 'Warten auf Freigabe', '#757575'],
      ['WG', 'Gelöst - Warten', '#558b2f'], ['WI', 'Warten intern', '#7b1fa2'], ['WS', 'Spätere Bearbeitung', '#6d4c41'],
      ['WU', 'Bearbeitung unterbrochen', '#9e9e9e'], ['Z', 'Abgeschlossen', '#2e7d32'],
    ],
  };
  const TICKET_COLS = ['ROW_ID', 'SID', 'TITEL', 'STATUS', 'PRIORITY', 'KND_ID', 'MATCHCODE', 'ANLAGE_DATUM', 'BEARBEITER_USER_ID',
    'SUM_STD', 'MEMO_SUM_ABRSTD', 'SUPPRESS_NOTIFY', 'DATE_MODIFIED'];
  const TICKET_DETAIL_COLS = [...TICKET_COLS, 'ANLAGE_USER_ID', 'EMAIL_TO', 'EMAIL_CC', 'ANLAGE_NOTIZ', 'MDERRDA_SID', 'ERRQ_ID', 'MDERRQ_FK__NAME_KB', 'TERMIN'];
  // MEMO_IA = '1' → eingehende Mail (Absender steht dann in EMAIL_TO)
  const COMMENT_COLS = ['ROW_ID', 'SID', 'MDERRDA_SID', 'STATUS', 'BEARBEITER_USER_ID', 'LST_TITEL', 'LST_ID', 'LST_DATUM',
    'LFZ_VON', 'LFZ_BIS', 'LFZ_STD', 'INABR_STD', 'LFZ_STD_MAN', 'NOTIZ', 'MEMO_MIN', 'EMAIL_TO', 'EMAIL_CC', 'EMAIL_BCC', 'EMAIL_DATUM', 'MEMO_IA'];
  // Vor-Ort-Kennzeichen für die Buchhaltung: Wegzeit und Wegstrecke = 1. Liefert MultiData die Felder nicht,
  // arbeitet die Werkbank ohne sie weiter (WEG_OK = false).
  const WEG_COLS = ['WEGZEIT', 'WEGSTRECKE'];
  let WEG_OK = true;
  const commentCols = () => WEG_OK ? [...COMMENT_COLS, ...WEG_COLS] : COMMENT_COLS;
  const isOnsite = c => Number(c.WEGZEIT) > 0 || Number(c.WEGSTRECKE) > 0;
  const DOC_COLS = ['ROW_ID', 'IND_ARCHIV_DATUM', 'CREATED_BY', 'SID', 'MDERRDA_SID', 'DATUM', 'DOCTY_ID', 'IS_IDX', 'TITEL', 'DOCUMENT', 'DOCUMENT_NAME', 'ATT_KZ', 'MEMO_DMS_URL'];

  const statusInfo = id => CFG.statuses.find(s => s[0] === id) || [id, id || '–', '#999'];
  const prioInfo = p => CFG.priorities.find(x => x[0] === Number(p)) || [p, p == null ? '–' : String(p), '#bbb'];
  const prioHtml = p => { const [, n, c] = prioInfo(p); return `<span class="flag" style="background:${c}"></span>${esc(n)}`; };

  // ===========================================================================
  // 2. Hilfsfunktionen
  // ===========================================================================
  const pad = n => String(n).padStart(2, '0');
  const todayStr = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
  const addDays = (s, n) => { const d = new Date(s + 'T12:00:00'); d.setDate(d.getDate() + n); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
  const fmtDate = s => s ? `${s.slice(8, 10)}.${s.slice(5, 7)}.${s.slice(0, 4)}` : '';
  const fmtDateTime = s => s ? `${fmtDate(s)} ${s.slice(11, 16)}` : '';
  const fmtH = h => (h == null || h === '') ? '–' : Number(h).toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const toMin = hhmm => { const [h, m] = String(hhmm).split(':').map(Number); return h * 60 + (m || 0); };
  const toHHMM = min => `${pad(Math.floor(min / 60))}:${pad(min % 60)}`;
  const dbDT = (date, min) => `${date}T${toHHMM(min)}:00`;          // Format der DB-Felder (lokal, ohne Zone)
  const apiDT = (date, min) => `${date}T${toHHMM(min)}:00.000Z`;    // Format, das die Oberfläche beim Anlegen sendet

  // Dauer → Minuten. Standard-Einheit ist STUNDEN: "0,25" = 15 min, "1,5" / "1,5h" = 90 min,
  // "1:10" = 70 min, Minuten nur mit Einheit: "20m" / "20 min".
  function parseMinutes(s) {
    s = String(s || '').trim().toLowerCase().replace(',', '.');
    let m;
    if (!s) return NaN;
    if ((m = s.match(/^(\d+):(\d{1,2})$/))) return +m[1] * 60 + +m[2];
    if ((m = s.match(/^(\d+(?:\.\d+)?)\s*(m|min|minuten)$/))) return Math.round(parseFloat(m[1]));
    if ((m = s.match(/^(\d*\.?\d+)\s*(h|std|stunden)?$/))) return Math.round(parseFloat(m[1]) * 60);
    return NaN;
  }
  const roundUp = min => min <= 0 ? 0 : Math.ceil(min / CFG.roundTo) * CFG.roundTo;
  function parseHours(s, allowEmpty = true) {
    s = String(s ?? '').trim().replace(',', '.');
    if (!s) { if (allowEmpty) return null; throw new Error('Stunden fehlen.'); }
    const v = Number(s);
    if (!isFinite(v) || v < 0 || v > CFG.maxHours) throw new Error(`Ungültige Stunden: ${s}`);
    return Math.round(v * 100) / 100;
  }

  const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  function textToHtml(t) {
    let html = '', inList = false;
    for (const raw of String(t || '').split(/\r?\n/)) {
      const line = raw.trimEnd(), li = line.match(/^\s*[-*•]\s+(.*)$/);
      if (li) { if (!inList) { html += '<ul>'; inList = true; } html += `<li>${esc(li[1])}</li>`; continue; }
      if (inList) { html += '</ul>'; inList = false; }
      if (line.trim()) html += `<p>${esc(line)}</p>`;
    }
    return html + (inList ? '</ul>' : '') || '<p></p>';
  }
  // HTML aus MultiData zum Anzeigen/Bearbeiten entschärfen (keine Skripte, keine Event-Handler).
  // display = true: nur zum Anzeigen – Bilder laden erst beim Hinscrollen, Links öffnen einen neuen Tab.
  // <base> wird immer entfernt: ein <base href> aus einer Mail würde sonst alle Adressen der Seite umbiegen.
  function sanitize(html, display = false) {
    const doc = new DOMParser().parseFromString(`<div>${html || ''}</div>`, 'text/html');
    doc.querySelectorAll('script,style,iframe,frame,frameset,object,embed,applet,link,meta,base,title,form,input,button,select,textarea,noscript,template,portal').forEach(n => n.remove());
    doc.querySelectorAll('*').forEach(n => {
      for (const a of [...n.attributes]) {
        if (/^on/i.test(a.name) || /^(srcdoc|formaction|ping)$/i.test(a.name) || (/^(href|src|xlink:href|action)$/i.test(a.name) && /^\s*(javascript|vbscript):/i.test(a.value))) n.removeAttribute(a.name);
      }
      if (!display) return;
      if (n.tagName === 'IMG') { n.setAttribute('loading', 'lazy'); n.setAttribute('decoding', 'async'); }
      else if (n.tagName === 'A' && n.getAttribute('href') && !/^\s*#/.test(n.getAttribute('href'))) { n.setAttribute('target', '_blank'); n.setAttribute('rel', 'noopener noreferrer'); }
    });
    return doc.body.firstChild ? doc.body.firstChild.innerHTML : '';
  }
  const showHtml = html => sanitize(html, true);
  // Reiner Text für Vorschauen/Protokoll. Eingebettete Bilder werden vorher entfernt und sehr lange Inhalte gekürzt,
  // damit große Mails die Seite nicht ausbremsen; geparst wird in einem inaktiven Dokument (lädt keine Bilder).
  const htmlToText = html => {
    let s = String(html || '');
    if (!s) return '';
    if (s.length > 20000) s = s.replace(/data:[^"'\s)>]{100,}/gi, '');
    if (s.length > 80000) s = s.slice(0, 80000);
    s = s.replace(/<(br|\/p|\/div|\/li|\/tr|\/td|\/th|\/h\d)[^>]*>/gi, ' $&');
    const d = new DOMParser().parseFromString(s, 'text/html');
    d.querySelectorAll('script,style,title,noscript,template').forEach(n => n.remove());
    return (d.body ? d.body.textContent : '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  };
  // Ortszeit im Format der MultiData-Datumsfelder (ohne Zeitzone), für eigene Zeitstempel
  const localISO = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  const store = {
    get(k, def) { try { return JSON.parse(localStorage.getItem(k)) ?? def; } catch { return def; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* ignore */ } },
  };
  // Pro Browser-Tab (bleibt bei F5 erhalten, wird beim Öffnen eines neuen Tabs per window.open kopiert)
  const tabStore = {
    get(k, def) { try { return JSON.parse(sessionStorage.getItem('mdqt.tab.' + k)) ?? def; } catch { return def; } },
    set(k, v) { try { sessionStorage.setItem('mdqt.tab.' + k, JSON.stringify(v)); } catch { /* ignore */ } },
    del(k) { try { sessionStorage.removeItem('mdqt.tab.' + k); } catch { /* ignore */ } },
  };
  // Datei im Browser herunterladen (CSV-Export, Team-Konfiguration)
  function download(name, content, type = 'text/plain;charset=utf-8') {
    const url = URL.createObjectURL(new Blob([content], { type }));
    const a = document.createElement('a'); a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 5000);
  }
  CFG.legacyKeys.forEach(k => { try { localStorage.removeItem(k); } catch { /* ignore */ } });

  // Team-Konfiguration (kundenspezifisch, nicht im Code): wird unter ⚙ gepflegt bzw. als Datei importiert
  //   nonBillable: Kunden mit Servicevertrag (Zeit standardmäßig nicht abrechenbar)
  //   intern:      eigene Firmen (Zeiten-Tab „Intern“, nie abrechenbar)
  //   othersBillable: Vorschlag für alle übrigen Kunden
  const team = () => ({ nonBillable: [], intern: [], othersBillable: true, ...store.get(CFG.store.team, {}) });
  const teamConfigured = () => { const t = store.get(CFG.store.team, null); return !!t && ('nonBillable' in t || 'intern' in t); };
  const normName = s => String(s || '').replace(/^\d+\s*-\s*/, '').toUpperCase().replace(/[^A-ZÄÖÜ0-9]+/g, ' ').trim();
  const inList = (list, kndId, name) => kndId ? list.some(c => String(c.id) === String(kndId))
    : !!name && list.some(c => { const a = normName(c.name), b = normName(name); return a && b && (a.includes(b) || b.includes(a)); });
  function billableDefault({ kndId, name }) {
    const tc = team();
    if (inList(tc.nonBillable, kndId, name) || inList(tc.intern, kndId, name)) return false;
    return tc.othersBillable !== false;
  }
  const isIntern = kndId => team().intern.some(c => String(c.id) === String(kndId));
  function log(action, detail) {
    const l = store.get(CFG.store.log, []);
    l.unshift({ t: new Date().toISOString(), action, detail });
    store.set(CFG.store.log, l.slice(0, 300));
    if (ui.tab === 'log') renderLog();
  }

  // ===========================================================================
  // 3. Synchronisation zwischen Werkbank-Tabs
  // ===========================================================================
  // bus.emit(typ, daten) erreicht diesen und alle anderen offenen Werkbank-Tabs (BroadcastChannel).
  // Änderungen an gemeinsam gespeicherten Daten (Entwürfe, Inbox, Einstellungen …) kommen als 'store'-Ereignis.
  const TAB_ID = Math.random().toString(36).slice(2, 10);
  const bus = (() => {
    const handlers = {};
    const bc = 'BroadcastChannel' in window ? new BroadcastChannel('mdqt') : null;
    const fire = (type, data, remote) => (handlers[type] || []).forEach(h => { try { h(data, remote); } catch (e) { console.warn('[Werkbank]', e); } });
    if (bc) bc.onmessage = ev => { const m = ev.data || {}; if (m.from !== TAB_ID) fire(m.type, m.data, true); };
    window.addEventListener('storage', ev => { if (ev.key && ev.key.startsWith('mdqt.')) fire('store', ev.key, true); });
    return {
      on(type, h) { (handlers[type] ||= []).push(h); },
      emit(type, data) { fire(type, data, false); try { bc?.postMessage({ type, data, from: TAB_ID }); } catch { /* ignore */ } },
    };
  })();
  // Nach jeder Schreibaktion: betroffene Tickets melden (Suche, offenes Ticket und Zeiten aktualisieren sich)
  const OWN_KEY = 'mdqt.ownChanged';
  const ticketsChanged = (...sids) => {
    const list = sids.filter(Boolean).map(Number);
    try { const own = JSON.parse(localStorage.getItem(OWN_KEY) || '{}'), now = Date.now(); for (const sid of list) own[sid] = now;
      for (const [k, v] of Object.entries(own)) if (now - v > 864e5) delete own[k]; localStorage.setItem(OWN_KEY, JSON.stringify(own)); } catch { /* egal */ }
    bus.emit('tickets', list);
  };

  // ===========================================================================
  // 4. API-Schicht
  // ===========================================================================
  function token() {
    const raw = localStorage.getItem(CFG.tokenKey);
    if (!raw) throw new Error('Kein Sitzungs-Token – bitte neu anmelden.');
    try { return JSON.parse(raw); } catch { return raw; }
  }
  // Token läuft nach wenigen Minuten ab; MultiData erneuert es nur bei eigener Aktivität → Aktualisierung anstoßen.
  // Laufen mehrere Anfragen gleichzeitig in den Ablauf, wird nur einmal erneuert.
  let renewing = null;
  const renewToken = () => renewing ||= doRenewToken().finally(() => { renewing = null; });
  async function doRenewToken() {
    const old = localStorage.getItem(CFG.tokenKey);
    const btn = [...document.querySelectorAll('[aria-label="refresh"]')].find(b => b.offsetParent !== null && !b.closest('#mdqt-panel'));
    if (btn) btn.click();
    for (let i = 0; i < 40 && localStorage.getItem(CFG.tokenKey) === old; i++) await new Promise(r => setTimeout(r, 250));
    return localStorage.getItem(CFG.tokenKey) !== old;
  }
  // Jede Anfrage hat ein Zeitlimit: Lesezugriffe werden bei Zeitüberschreitung/Netzfehler einmal wiederholt,
  // danach gibt es eine Fehlermeldung (statt endlos „Lade …“). Schreibzugriffe werden nie automatisch wiederholt.
  async function api(path, body, method = 'POST', retry = true, attempt = 0) {
    const read = method === 'GET' || path.startsWith('data/load/') || path.startsWith('data/InitNewRow/');
    const ms = (read ? CFG.apiTimeoutSec : CFG.writeTimeoutSec) * 1000;
    const ac = new AbortController(), timer = setTimeout(() => ac.abort(), ms);
    let res, text;
    try {
      res = await fetch('/mdapi/' + path, {
        method, signal: ac.signal,
        headers: { 'Accept': 'application/json, text/plain, */*', 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + token() },
        body: body === undefined ? undefined : JSON.stringify(body),
      });
      text = await res.text();
    } catch (e) {
      const timeout = e.name === 'AbortError';
      if (read && attempt === 0) { await sleep(timeout ? 0 : 1000); return api(path, body, method, retry, 1); }
      throw new Error(timeout
        ? (read ? `MultiData antwortet nicht (keine Antwort nach ${ms / 1000} s, auch nicht beim zweiten Versuch). Bitte „↻ Neu laden“.`
          : `MultiData hat nach ${ms / 1000} s nicht geantwortet – bitte neu laden und prüfen, ob die Aktion ausgeführt wurde.`)
        : `Keine Verbindung zu MultiData (${e.message}).`);
    } finally { clearTimeout(timer); }
    if (res.status === 401) {
      if (retry && await renewToken()) return api(path, body, method, false, attempt);
      throw new Error('Sitzung abgelaufen – in MultiData einmal „Aktualisieren“ klicken oder F5.');
    }
    if (!res.ok) {
      let msg = text.slice(0, 300);
      try { msg = JSON.parse(text).message || msg; } catch { /* ignore */ }
      const err = new Error(`MultiData-Fehler (${res.status}): ${msg}`); err.status = res.status;
      throw err;
    }
    try { return text ? JSON.parse(text) : {}; } catch { return text; }
  }
  const load = (tableName, opts) => api('data/load/MDERRDA', { tableName, ...opts }).then(r => r.data || []);

  // Datei-Upload (wie der Kommentardialog): multipart "files[]" → Liste von Datei-IDs für Mt_Document
  async function uploadFiles(files, retry = true) {
    if (!files.length) return [];
    const fd = new FormData();
    for (const f of files) {
      if (f.size > CFG.maxUploadMB * 1024 * 1024) throw new Error(`${f.name} ist größer als ${CFG.maxUploadMB} MB.`);
      fd.append('files[]', f, f.name);
    }
    const res = await fetch('/mdapi/data/uploadFiles', { method: 'POST', headers: { 'Accept': 'application/json', 'Authorization': 'Bearer ' + token() }, body: fd });
    if (res.status === 401 && retry && await renewToken()) return uploadFiles(files, false);
    const text = await res.text();
    if (!res.ok) throw new Error(`Upload fehlgeschlagen (${res.status}): ${text.slice(0, 200)}`);
    const ids = JSON.parse(text);
    if (!Array.isArray(ids) || ids.length !== files.length) throw new Error('Upload: unerwartete Antwort ' + text.slice(0, 200));
    return ids;
  }

  // Anhang öffnen/herunterladen: 1) Download-Token holen, 2) Datei-URL im (vorab geöffneten) Fenster laden
  async function docUrl(doc, download, { pdf = true } = {}, retry = true) {
    const qs = new URLSearchParams({
      rexId: 'MDERRDA', tableName: 'MDERRDA_MDDOC', blobToPdf: pdf ? 'true' : 'false',
      filter: JSON.stringify([[['ROW_ID', '=', doc.ROW_ID]], 'and', [['MDERRDA_SID', '=', Number(doc.MDERRDA_SID)]]]),
      sqlColumns: JSON.stringify(DOC_COLS), options: JSON.stringify([{ column: 'MDDOC.DOCUMENT' }]), // muss eine Liste sein
    });
    const res = await fetch('/mdapi/data/downloadFile?' + qs, { headers: { 'Accept': 'application/json', 'Authorization': 'Bearer ' + token() } });
    if (res.status === 401 && retry && await renewToken()) return docUrl(doc, download, { pdf }, false);
    if (!res.ok) throw new Error(`Anhang „${doc.DOCUMENT_NAME}“ nicht abrufbar (${res.status}).`);
    const fi = (await res.json()).fileInfo?.[0];
    if (!fi?.actionToken) throw new Error('Kein Download-Token erhalten.');
    return { url: `/mdapi/action/DownloadFile/${encodeURIComponent(fi.filename)}?tok=${fi.actionToken}&download=${download ? 'true' : 'false'}`, fi };
  }
  async function openDocument(doc, download, win) {
    const { url } = await docUrl(doc, download);
    if (win && !win.closed) win.location.href = url; else window.open(url, '_blank');
  }
  // Anhang als Datei laden (Original, nicht als PDF) – z. B. zum Weiterleiten
  async function docAsFile(doc) {
    const { url, fi } = await docUrl(doc, true, { pdf: false });
    const r = await fetch(url);
    if (!r.ok) throw new Error(`Anhang „${doc.DOCUMENT_NAME}“ konnte nicht geladen werden (${r.status}).`);
    const blob = await r.blob();
    return new File([blob], doc.DOCUMENT_NAME || fi.filename, { type: blob.type || fi.mimeType || 'application/octet-stream' });
  }
  // --- Office-Dateien lokal öffnen ---
  // Die Originaldatei wird heruntergeladen; der Browser öffnet sie im installierten Office (Word, Excel, PowerPoint, Visio).
  // Ohne Rückfrage geht das, wenn im Browser „Dateien dieses Typs immer öffnen“ gesetzt ist (einmal je Dateityp).
  const OFFICE_EXT = new Set(['doc', 'docx', 'docm', 'dot', 'dotx', 'dotm', 'odt', 'xls', 'xlsx', 'xlsm', 'xlsb', 'ods', 'ppt', 'pptx', 'pptm', 'pps', 'ppsx', 'pot', 'potx', 'odp', 'vsd', 'vsdx']);
  const fileExt = n => (String(n || '').toLowerCase().match(/\.([a-z0-9]+)$/) || [])[1] || '';
  async function openLocal(doc) {
    const { url, fi } = await docUrl(doc, true, { pdf: false });
    const a = document.createElement('a'); a.href = url; a.download = doc.DOCUMENT_NAME || fi.filename || 'Datei'; a.rel = 'noopener';
    document.body.appendChild(a); a.click(); a.remove();
  }
  const OFFICE_ACK = 'mdqt.officeAck'; // Dateitypen, für die „immer öffnen“ eingerichtet wurde (bzw. Hinweis aus)
  const officeAck = () => store.get(OFFICE_ACK, { all: false, ext: [] });
  const officeHintNeeded = ext => !officeAck().all && !officeAck().ext.includes(ext);
  const isEdge = () => /\bEdg\//.test(navigator.userAgent);
  const officeHowTo = ext => isEdge()
    ? `Edge: oben rechts erscheint der Download. Dort bei der .${ext}-Datei auf „…“ klicken → „Dateien dieses Typs immer öffnen“.`
    : `Chrome: oben rechts auf das Download-Symbol, dann mit der rechten Maustaste auf die .${ext}-Datei → „Dateien dieses Typs immer öffnen“.`;
  // Fenster-Hilfen für das vorab geöffnete Fenster (Popup-Blocker)
  function winMessage(win, text) {
    try { win.document.open(); win.document.write(`<!doctype html><meta charset="utf-8"><title>Werkbank</title><body style="font:15px Segoe UI,Arial,sans-serif;padding:40px;color:#333"><h2 style="color:#00796b">⚡ Werkbank</h2><p>${esc(text)}</p></body>`); win.document.close(); } catch { /* fremde Seite */ }
  }

  // --- .eml-Vorschau (lokal im Browser, nichts wird hochgeladen) ---
  const bin2bytes = s => { const b = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i) & 255; return b; };
  const bytes2bin = b => { let s = ''; for (let i = 0; i < b.length; i += 32768) s += String.fromCharCode.apply(null, b.subarray(i, i + 32768)); return s; };
  const decodeCharset = (bytes, cs) => { try { return new TextDecoder((cs || 'utf-8').toLowerCase().replace(/^(us-ascii|ascii)$/, 'utf-8')).decode(bytes); } catch { return new TextDecoder('windows-1252').decode(bytes); } };
  const qpDecode = s => bin2bytes(s.replace(/=\r?\n/g, '').replace(/=([0-9A-Fa-f]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))));
  const b64Decode = s => { try { return bin2bytes(atob(s.replace(/[^A-Za-z0-9+/=]/g, ''))); } catch { return new Uint8Array(0); } };
  // RFC 2047: =?utf-8?B?…?= / =?iso-8859-1?Q?…?=
  const decodeWords = v => String(v || '').replace(/(=\?[^?]+\?[bBqQ]\?[^?]*\?=)\s+(?==\?)/g, '$1').replace(/=\?([^?*]+)(?:\*[^?]*)?\?([bBqQ])\?([^?]*)\?=/g, (_, cs, enc, txt) =>
    decodeCharset(enc.toUpperCase() === 'B' ? b64Decode(txt) : qpDecode(txt.replace(/_/g, ' ')), cs));
  function headerParams(v) {
    const parts = String(v || '').split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/), out = { value: parts.shift().trim().toLowerCase() };
    const ext = {};
    for (const p of parts) {
      const m = p.match(/^\s*([^=\s]+)\s*=\s*(.*)$/s); if (!m) continue;
      let [, k, val] = m; k = k.toLowerCase(); val = val.trim().replace(/^"(.*)"$/s, '$1');
      const star = k.match(/^([^*]+)\*(\d+)?(\*)?$/);
      if (star) { (ext[star[1]] ||= []).push({ n: +(star[2] || 0), enc: !!star[3] || (!star[2] && k.endsWith('*')), val }); continue; }
      out[k] = decodeWords(val);
    }
    for (const [k, segs] of Object.entries(ext)) { // RFC 2231
      segs.sort((a, b) => a.n - b.n);
      let cs = 'utf-8', raw = '';
      segs.forEach((sg, i) => { let v = sg.val; if (sg.enc && i === 0) { const mm = v.match(/^([^']*)'[^']*'(.*)$/s); if (mm) { cs = mm[1] || cs; v = mm[2]; } } raw += sg.enc ? v.replace(/%([0-9A-Fa-f]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))) : v; });
      out[k] = decodeCharset(bin2bytes(raw), cs);
    }
    return out;
  }
  function parseMime(bin) {
    const sep = bin.search(/\r?\n\r?\n/);
    const head = sep < 0 ? bin : bin.slice(0, sep), body = sep < 0 ? '' : bin.slice(sep).replace(/^\r?\n\r?\n/, '');
    const headers = {};
    for (const line of head.replace(/\r?\n[ \t]+/g, ' ').split(/\r?\n/)) { const i = line.indexOf(':'); if (i > 0) { const k = line.slice(0, i).trim().toLowerCase(); if (!(k in headers)) headers[k] = line.slice(i + 1).trim(); } }
    const ct = headerParams(headers['content-type'] || 'text/plain'), cd = headerParams(headers['content-disposition'] || '');
    const part = { headers, type: ct.value, ct, cd, cid: (headers['content-id'] || '').replace(/[<>]/g, '').trim(), name: cd.filename || ct.name || '' };
    if (part.type.startsWith('multipart/') && ct.boundary) {
      const b = '--' + ct.boundary, chunks = body.split(new RegExp('\\r?\\n?' + b.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?:--)?[ \\t]*(?:\\r?\\n|$)'));
      part.parts = chunks.slice(1).filter(c => c.trim()).map(parseMime);
    } else {
      const te = (headers['content-transfer-encoding'] || '').toLowerCase();
      part.bytes = te === 'base64' ? b64Decode(body) : te === 'quoted-printable' ? qpDecode(body) : bin2bytes(body);
    }
    return part;
  }
  function mailContent(root) {
    let html = null, text = null; const atts = [], cids = {};
    const walk = p => {
      if (p.parts) {
        if (p.type === 'multipart/alternative') {
          const pick = [...p.parts].reverse().find(x => x.type === 'text/html' || x.parts) || p.parts[p.parts.length - 1];
          p.parts.forEach(x => { if (x !== pick && !x.parts && x.cd.value === 'attachment') atts.push(x); });
          return walk(pick);
        }
        return p.parts.forEach(walk);
      }
      const isAtt = p.cd.value === 'attachment' || (!!p.name && !/^text\/(html|plain)$/.test(p.type)) || p.type === 'message/rfc822';
      if (!isAtt && p.type === 'text/html' && html === null) html = decodeCharset(p.bytes, p.ct.charset);
      else if (!isAtt && p.type === 'text/plain' && text === null && html === null) text = decodeCharset(p.bytes, p.ct.charset);
      else if (p.cid && p.type.startsWith('image/') && p.cd.value !== 'attachment') cids[p.cid] = p;
      else if (p.bytes && (isAtt || !/^text\//.test(p.type))) atts.push(p);
    };
    walk(root);
    // Bilder, die nicht im Text verwendet werden, als Anhang zeigen
    for (const [cid, p] of Object.entries(cids)) if (!html || !html.includes('cid:' + cid)) atts.push(p);
    return { html, text, atts, cids };
  }
  // .eml im vorab geöffneten Fenster anzeigen. Mailinhalt läuft in einer abgeschotteten Ansicht ohne Skripte;
  // externe Bilder werden erst auf Klick geladen.
  function renderEml(win, bytes, fallbackName) {
    const root = parseMime(bytes2bin(bytes)), h = root.headers, c = mailContent(root);
    const toData = p => `data:${p.type};base64,${btoa(bytes2bin(p.bytes))}`;
    let body = c.html ?? `<pre style="white-space:pre-wrap;font:13px Consolas,monospace">${esc(c.text || '')}</pre>`;
    body = body.replace(/(["'(])cid:([^"')\s>]+)/gi, (m, q, id) => { const p = c.cids[decodeURIComponent(id)] || c.cids[id]; return p ? q + toData(p) : m; });
    const remote = /<img[^>]+src\s*=\s*["']?https?:/i.test(body) || /url\(\s*["']?https?:/i.test(body);
    const frame = allow => `<!doctype html><html><head><meta charset="utf-8"><base target="_blank">
      <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: ${allow ? 'https: http:' : ''}; style-src 'unsafe-inline' ${allow ? 'https:' : ''}; font-src data: ${allow ? 'https:' : ''}">
      <style>body{font:14px Calibri,Segoe UI,Arial,sans-serif;margin:12px;color:#222;background:#fff}img{max-width:100%;height:auto}</style></head><body>${body}</body></html>`;
    const subj = decodeWords(h.subject || '') || fallbackName || '(ohne Betreff)';
    const fmtD = v => { const d = new Date(v); return isNaN(d) ? (v || '') : d.toLocaleString('de-DE'); };
    const rows = [['Von', h.from], ['An', h.to], ['Cc', h.cc], ['Datum', h.date && fmtD(h.date)], ['Betreff', h.subject]].filter(r => r[1]).map(([k, v]) => `<tr><th>${k}</th><td>${esc(decodeWords(v))}</td></tr>`).join('');
    const d = win.document;
    d.open(); d.write(`<!doctype html><html><head><meta charset="utf-8"><title>${esc(subj)}</title><style>
      body{margin:0;font:13px Segoe UI,Arial,sans-serif;color:#222;background:#f4f6f6;display:flex;flex-direction:column;height:100vh}
      header{background:#fff;border-bottom:1px solid #ddd;padding:12px 16px}h1{font-size:18px;margin:0 0 8px;color:#00695c}
      table{border-collapse:collapse}th{text-align:left;color:#666;font-weight:600;padding:2px 12px 2px 0;vertical-align:top;white-space:nowrap}td{padding:2px 0}
      .att{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}.att a{border:1px solid #00897b;border-radius:12px;padding:2px 10px;color:#00695c;text-decoration:none;background:#fff}
      .bar{margin-top:8px;color:#666}.bar button{border:1px solid #00897b;background:#e0f2f1;color:#00695c;border-radius:4px;padding:3px 10px;cursor:pointer}
      iframe{flex:1;border:0;background:#fff;width:100%}</style></head><body>
      <header><h1></h1><table>${rows}</table><div class="att"></div><div class="bar"></div></header><iframe sandbox="allow-popups allow-popups-to-escape-sandbox"></iframe></body></html>`);
    d.close();
    d.querySelector('h1').textContent = '✉ ' + subj;
    const ifr = d.querySelector('iframe'); ifr.srcdoc = frame(false);
    if (remote) {
      const b = d.createElement('button'); b.textContent = 'Externe Bilder laden';
      const note = d.createElement('span'); note.textContent = ' Externe Bilder wurden zum Schutz der Privatsphäre blockiert. ';
      b.addEventListener('click', () => { ifr.srcdoc = frame(true); d.querySelector('.bar').remove(); });
      d.querySelector('.bar').append(note, b);
    }
    const ab = d.querySelector('.att');
    for (const p of c.atts) {
      const name = p.name || (p.type === 'message/rfc822' ? 'Nachricht.eml' : 'Anhang');
      const a = d.createElement('a'); a.textContent = '📎 ' + name + ` (${Math.max(1, Math.round(p.bytes.length / 1024))} KB)`;
      const blob = new Blob([p.bytes], { type: p.type || 'application/octet-stream' });
      a.href = win.URL.createObjectURL(blob);
      const kind = previewKind(fileExt(name)) || (/^image\//.test(p.type) ? 'image' : /^video\//.test(p.type) ? 'video' : null);
      if (/^application\/pdf/.test(p.type) || /\.pdf$/i.test(name)) { a.target = '_blank'; a.title = 'Klick: im Browser öffnen'; } else a.download = name;
      if (kind) {
        a.title = 'Klick: Vorschau · Rechtsklick: speichern';
        a.addEventListener('click', ev => { ev.preventDefault(); const w2 = win.open('about:blank', '_blank'); if (w2) renderPreview(w2, p.bytes, name, kind).catch(e => winMessage(w2, '✖ ' + (e.message || e))); });
      }
      if (p.type === 'message/rfc822' || fileExt(name) === 'eml') {
        a.title = 'Klick: Vorschau · Rechtsklick: speichern';
        a.addEventListener('click', ev => { ev.preventDefault(); const w2 = win.open('about:blank', '_blank'); if (w2) renderEml(w2, p.bytes, name); });
      }
      ab.appendChild(a);
    }
    if (!c.atts.length) ab.remove();
  }
  async function openEml(doc, win) {
    winMessage(win, `„${doc.DOCUMENT_NAME}“ wird geladen …`);
    const f = await docAsFile(doc);
    renderEml(win, new Uint8Array(await f.arrayBuffer()), doc.DOCUMENT_NAME);
  }

  // --- Vorschau im Browser: Bilder, Video, Audio, Text, Word (.docx), Excel (.xlsx/.xls/.ods/.csv) ---
  // Die Datei wird nur in den Arbeitsspeicher geladen und im Fenster angezeigt – kein Download, kein Upload.
  // Dokumentinhalte laufen wie bei .eml in einer abgeschotteten Ansicht ohne Skripte.
  const PREVIEW = {
    image: ['png', 'jpg', 'jpeg', 'jfif', 'gif', 'webp', 'bmp', 'svg', 'avif', 'ico'],
    video: ['mp4', 'm4v', 'webm', 'mov', 'ogv', 'mkv'],
    audio: ['mp3', 'wav', 'm4a', 'aac', 'ogg', 'oga', 'opus', 'flac'],
    text: ['txt', 'log', 'json', 'xml', 'ini', 'cfg', 'conf', 'md', 'ps1', 'psm1', 'bat', 'cmd', 'sh', 'yml', 'yaml', 'reg'],
    word: ['docx', 'docm', 'dotx'],
    sheet: ['xlsx', 'xlsm', 'xlsb', 'xls', 'ods', 'csv'],
  };
  const previewKind = ext => Object.keys(PREVIEW).find(k => PREVIEW[k].includes(ext)) || null;
  const MEDIA_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp',
    svg: 'image/svg+xml', avif: 'image/avif', ico: 'image/x-icon', mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/mp4', webm: 'video/webm', ogv: 'video/ogg',
    mkv: 'video/webm', mp3: 'audio/mpeg', wav: 'audio/wav', m4a: 'audio/mp4', aac: 'audio/aac', ogg: 'audio/ogg', oga: 'audio/ogg', opus: 'audio/ogg', flac: 'audio/flac' };
  const PREVIEW_MAX_ROWS = 2000; // Excel: je Blatt höchstens so viele Zeilen anzeigen
  const PREVIEW_MAX_TEXT = 2 * 1024 * 1024;

  // Grundgerüst des Vorschaufensters: Kopfzeile mit Name, Größe, Herunterladen; darunter der Inhalt
  function previewShell(win, name, bytes, icon) {
    const d = win.document;
    d.open(); d.write(`<!doctype html><html><head><meta charset="utf-8"><title></title><style>
      body{margin:0;font:13px Segoe UI,Arial,sans-serif;color:#222;background:#f4f6f6;display:flex;flex-direction:column;height:100vh}
      header{background:#fff;border-bottom:1px solid #ddd;padding:10px 16px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
      h1{font-size:17px;margin:0;color:#00695c;flex:1;min-width:200px;word-break:break-all}.sz{color:#777}
      header button,.tabs button{border:1px solid #00897b;background:#e0f2f1;color:#00695c;border-radius:4px;padding:4px 10px;cursor:pointer;font:inherit}
      .tabs{display:flex;gap:4px;flex-wrap:wrap;padding:6px 16px 0;background:#fff;border-bottom:1px solid #ddd}
      .tabs button{border-radius:4px 4px 0 0;border-bottom:none;background:#f4f6f6}.tabs button.on{background:#00897b;color:#fff}
      .note{padding:6px 16px;color:#8a5a00;background:#fff8e1;border-bottom:1px solid #ffe0a0}
      main{flex:1;min-height:0;display:flex;overflow:auto}
      .stage{margin:auto;padding:16px;text-align:center}.stage img{max-width:calc(100vw - 32px);max-height:calc(100vh - 110px);cursor:zoom-in;background:#fff;
        background-image:linear-gradient(45deg,#eee 25%,transparent 25%,transparent 75%,#eee 75%),linear-gradient(45deg,#eee 25%,transparent 25%,transparent 75%,#eee 75%);
        background-size:16px 16px;background-position:0 0,8px 8px;box-shadow:0 1px 6px #0002}
      .stage img.full{max-width:none;max-height:none;cursor:zoom-out}
      .stage video{max-width:calc(100vw - 32px);max-height:calc(100vh - 110px);background:#000}.stage audio{width:min(640px,calc(100vw - 32px))}
      pre{margin:0;padding:16px;white-space:pre-wrap;word-break:break-word;font:12.5px Consolas,monospace;background:#fff;flex:1}
      iframe{flex:1;border:0;background:#fff;width:100%}
      .err{margin:auto;padding:24px;max-width:560px;text-align:center;color:#555}</style></head><body>
      <header><h1></h1><span class="sz"></span><button data-a="dl">⬇ Herunterladen</button></header><main></main></body></html>`);
    d.close();
    d.title = name;
    d.querySelector('h1').textContent = `${icon} ${name}`;
    d.querySelector('.sz').textContent = bytes.length >= 1048576 ? (bytes.length / 1048576).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(bytes.length / 1024)) + ' KB';
    d.querySelector('[data-a=dl]').addEventListener('click', () => {
      const a = d.createElement('a'); a.href = win.URL.createObjectURL(new win.Blob([bytes], { type: 'application/octet-stream' })); a.download = name;
      d.body.appendChild(a); a.click(); a.remove();
    });
    return { d, main: d.querySelector('main'), header: d.querySelector('header') };
  }
  const previewFail = (main, text) => { const e = main.ownerDocument.createElement('div'); e.className = 'err'; e.textContent = text; main.replaceChildren(e); };
  // Abgeschottete Ansicht für Dokumentinhalte (keine Skripte, nur eingebettete Bilder/Schriften, Links in neuem Tab)
  const sandboxDoc = (css, body) => `<!doctype html><html><head><meta charset="utf-8"><base target="_blank">
    <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; font-src data:">
    <style>${css}</style></head><body>${body}</body></html>`;
  function sandboxFrame(d, html) {
    const f = d.createElement('iframe');
    f.setAttribute('sandbox', 'allow-popups allow-popups-to-escape-sandbox');
    f.srcdoc = html; return f;
  }

  async function renderPreview(win, bytes, name, kind = previewKind(fileExt(name))) {
    const ext = fileExt(name);
    const icon = { image: '🖼', video: '🎬', audio: '🎵', text: '📄', word: '📝', sheet: '📊' }[kind] || '📄';
    const { d, main, header } = previewShell(win, name, bytes, icon);
    const blobUrl = type => win.URL.createObjectURL(new win.Blob([bytes], { type }));
    if (kind === 'image') {
      const st = d.createElement('div'); st.className = 'stage';
      const img = d.createElement('img'); img.alt = name; img.src = blobUrl(MEDIA_MIME[ext] || 'image/*');
      img.title = 'Klick: Originalgröße / einpassen';
      img.addEventListener('click', () => img.classList.toggle('full'));
      img.addEventListener('error', () => previewFail(main, 'Dieses Bild kann der Browser nicht anzeigen. Bitte herunterladen.'));
      st.appendChild(img); main.appendChild(st);
    } else if (kind === 'video' || kind === 'audio') {
      const st = d.createElement('div'); st.className = 'stage';
      const m = d.createElement(kind); m.controls = true; m.preload = 'metadata'; m.src = blobUrl(MEDIA_MIME[ext] || kind + '/*');
      m.addEventListener('error', () => previewFail(main, `Dieses ${kind === 'video' ? 'Video' : 'Audio'}format (.${ext}) kann der Browser nicht abspielen. Bitte herunterladen.`));
      st.appendChild(m); main.appendChild(st);
    } else if (kind === 'text') {
      let t = decodeCharset(bytes.subarray(0, PREVIEW_MAX_TEXT), 'utf-8');
      if (t.includes('�')) t = decodeCharset(bytes.subarray(0, PREVIEW_MAX_TEXT), 'windows-1252');
      const pre = d.createElement('pre'); pre.textContent = t + (bytes.length > PREVIEW_MAX_TEXT ? '\n\n… (gekürzt – vollständig über „Herunterladen“)' : '');
      main.appendChild(pre);
    } else if (kind === 'word') {
      if (!LIBS.docx?.renderAsync) return previewFail(main, 'Word-Vorschau nicht verfügbar (Bibliothek nicht geladen). Bitte „In Office öffnen“.');
      previewFail(main, 'Dokument wird aufbereitet …');
      const body = document.createElement('div'), style = document.createElement('div');
      try {
        await LIBS.docx.renderAsync(new Blob([bytes]), body, style, { className: 'docx', inWrapper: true, useBase64URL: true, breakPages: true,
          ignoreLastRenderedPageBreak: true, renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true, experimental: false });
      } catch (e) { return previewFail(main, 'Dieses Word-Dokument lässt sich nicht als Vorschau anzeigen (' + (e.message || e) + '). Bitte „In Office öffnen“.'); }
      const css = 'body{margin:0;background:#f4f6f6}.docx-wrapper{background:#f4f6f6 !important;padding:16px !important}.docx-wrapper>section.docx{box-shadow:0 1px 6px #0002 !important;margin-bottom:16px !important}';
      main.replaceChildren(sandboxFrame(d, sandboxDoc(css, style.innerHTML + body.innerHTML)));
    } else if (kind === 'sheet') {
      const X = LIBS.XLSX;
      if (!X?.read) return previewFail(main, 'Excel-Vorschau nicht verfügbar (Bibliothek nicht geladen). Bitte „In Office öffnen“.');
      let wb;
      const opts = { sheetRows: PREVIEW_MAX_ROWS + 1, cellDates: true, cellStyles: false, cellFormula: false, dense: true };
      try {
        if (ext === 'csv') { // Zeichensatz selbst erkennen (UTF-8, sonst Windows-1252 wie aus Excel)
          let txt = decodeCharset(bytes, 'utf-8'); if (txt.includes('\uFFFD')) txt = decodeCharset(bytes, 'windows-1252');
          wb = X.read(txt.replace(/^\uFEFF/, ''), { ...opts, type: 'string' });
        } else wb = X.read(bytes, { ...opts, type: 'array' });
      }
      catch (e) { return previewFail(main, 'Diese Tabelle lässt sich nicht als Vorschau anzeigen (' + (e.message || e) + '). Bitte „In Office öffnen“.'); }
      const names = (wb.SheetNames || []).filter(n => !wb.Workbook?.Sheets?.find(s => s.name === n && s.Hidden));
      if (!names.length) return previewFail(main, 'Die Tabelle enthält keine sichtbaren Blätter.');
      const css = `body{margin:0;font:12.5px Calibri,Segoe UI,Arial,sans-serif;color:#222}table{border-collapse:collapse}
        td,th{border:1px solid #d4d4d4;padding:2px 6px;white-space:pre-wrap;vertical-align:top;max-width:480px}
        tr:first-child td{background:#f3f6f6;font-weight:600;position:sticky;top:0}`;
      const tabs = d.createElement('div'); tabs.className = 'tabs';
      const note = d.createElement('div'); note.className = 'note'; note.style.display = 'none';
      const show = n => {
        const ws = wb.Sheets[n];
        tabs.querySelectorAll('button').forEach(b => b.classList.toggle('on', b.dataset.n === n));
        const full = ws['!fullref'] && ws['!ref'] && ws['!fullref'] !== ws['!ref'];
        const total = full ? X.utils.decode_range(ws['!fullref']).e.r + 1 : 0;
        note.textContent = full ? `Vorschau zeigt die ersten ${PREVIEW_MAX_ROWS.toLocaleString('de-DE')} von ${total.toLocaleString('de-DE')} Zeilen. Vollständig: „In Office öffnen“.` : '';
        note.style.display = full ? '' : 'none';
        const html = ws['!ref'] ? X.utils.sheet_to_html(ws, { header: '', footer: '' }) : '<p style="padding:16px;color:#777">(leeres Blatt)</p>';
        main.replaceChildren(sandboxFrame(d, sandboxDoc(css, html)));
      };
      for (const n of names) {
        const b = d.createElement('button'); b.textContent = n; b.dataset.n = n;
        b.addEventListener('click', () => show(n)); tabs.appendChild(b);
      }
      if (names.length > 1 || ext !== 'csv') header.after(tabs);
      (names.length > 1 || ext !== 'csv' ? tabs : header).after(note);
      show(names[0]);
    } else {
      previewFail(main, `Für .${ext}-Dateien gibt es keine Vorschau. Bitte herunterladen bzw. in Office öffnen.`);
    }
  }
  async function openPreview(doc, win) {
    winMessage(win, `„${doc.DOCUMENT_NAME}“ wird geladen …`);
    const f = await docAsFile(doc);
    await renderPreview(win, new Uint8Array(await f.arrayBuffer()), doc.DOCUMENT_NAME || f.name);
  }

  const exec = (workItem, commandName, action, data, extra = {}) =>
    api(`data/execCommand/${workItem}`, { workItemName: workItem, commandName, rexId: workItem, action, data, ...extra });

  // Generisches Update (wie die Oberfläche): nur geänderte Felder + Originalwerte; prüft danach das Ergebnis.
  async function updateRow(tableName, row, changes, cols) {
    const values = {}, originalValues = {};
    for (const [k, v] of Object.entries(changes)) {
      if (row[k] === v || (row[k] == null && v == null)) continue;
      values[k] = v; originalValues[k] = row[k] ?? null;
    }
    if (!Object.keys(values).length) return null; // nichts geändert
    const r = await api('data/MDERRDA', { tableName, key: { ROW_ID: row.ROW_ID }, values, originalValues, dbParameters: [], sqlColumns: cols }, 'PUT');
    const saved = r.data && r.data[0];
    if (!saved) throw new Error('Keine Antwort nach dem Speichern – bitte neu laden und prüfen.');
    const bad = Object.keys(values).filter(k => !['NOTIZ', 'LST_DATUM'].includes(k) && String(saved[k] ?? '').replace(/\.000Z$/, '') !== String(values[k] ?? '').replace(/\.000Z$/, '') && Number(saved[k]) !== Number(values[k]));
    if (bad.length) throw new Error('Nicht übernommen: ' + bad.join(', ') + ' – MultiData hat die Werte verändert oder abgelehnt.');
    return saved;
  }
  const deleteRows = (tableName, rowIds) => api('data/MDERRDA', { tableName, key: null, rowIds, values: {} }, 'DELETE');

  // ===========================================================================
  // 5. Fachfunktionen
  // ===========================================================================
  // Stammdaten werden einmal pro Tab geladen; gleichzeitige Aufrufe teilen sich dieselbe Anfrage.
  const once = (get, set, fn) => { let p = null; return () => get() != null ? Promise.resolve(get()) : (p ||= fn().then(v => { set(v); return v; }).finally(() => { p = null; })); };
  let ME = null;
  const me = once(() => ME, v => { ME = v; }, async () =>
    (await api('data/InitNewRow/DLG_TICKET_CREATE', { tableName: 'DLG_TICKET_CREATE', values: { MEMO_BATCH: 'true' }, copy: false })).BEARBEITER_USER_ID);

  // --- Tickets ---
  const ticketBy = async filter => (await load('MDERRDA', { filter, sqlColumns: TICKET_DETAIL_COLS }))[0] || null;
  // Alle Felder eines Tickets (ohne Spaltenauswahl) – für Kontaktdaten wie Telefon oder Ansprechpartner.
  // Welche Felder es gibt, hängt von der MultiData-Konfiguration ab; die Werkbank erkennt sie am Namen.
  const ticketAllFields = sid => load('MDERRDA', { filter: [['SID', '=', Number(sid)]], take: 1 }).then(r => r[0] || null);
  const ticketBySid = sid => ticketBy([['SID', '=', Number(sid)]]);
  const ticketByRowId = id => ticketBy([['ROW_ID', '=', id]]);
  const orFilter = (field, vals) => vals.map(v => [field, '=', v]).flatMap((f, i) => i ? ['or', f] : [f]);
  const andAll = parts => parts.filter(Boolean).flatMap((p, i) => i ? ['and', p] : [p]);
  // „leer“ als Filterwert (z. B. Tickets ohne Bearbeiter / ohne Queue)
  const NONE = '__NONE__';
  const isEmptyVal = v => v === null || v === undefined || v === '' || v === 0;
  function valueFilter(field, vals, { numeric = false } = {}) {
    const real = vals.filter(v => v !== NONE).map(v => numeric ? Number(v) : v);
    const conds = real.map(v => [field, '=', v]);
    if (vals.includes(NONE)) { conds.push([field, '=', null]); if (!numeric) conds.push([field, '=', '']); }
    return conds.flatMap((f, i) => i ? ['or', f] : [f]);
  }
  // Sicherheitsnetz: Ergebnis zusätzlich im Browser prüfen (falls MultiData „= null“ anders auslegt)
  const matchesVals = (v, vals, numeric) => vals.some(x => x === NONE ? isEmptyVal(v) : (numeric ? Number(x) === Number(v) : String(x) === String(v)));

  async function currentPageTicket() {
    const m = decodeURIComponent(location.pathname).match(/\/rwi\/MDERRDA\/(\{.*\})/);
    if (!m) return null;
    try { const k = JSON.parse(m[1]); return k.SID ? ticketBySid(k.SID) : k.ROW_ID ? ticketByRowId(k.ROW_ID) : null; } catch { return null; }
  }

  // Suche. f = { users[] ('__ME__' = ich, leer = alle), kndIds[], queues[], statuses[], dateMode: 'created'|'booked'|'none', from, to, text }
  // opts.cols/take erlauben schlanke Abfragen (z. B. für die Kunden-Übersicht)
  async function searchTickets(f, opts = {}) {
    const cols = opts.cols || TICKET_COLS, take = opts.take || CFG.searchLimit;
    const meId = await me();
    const users = [...new Set((f.users || []).map(u => u === '__ME__' ? meId : u))];
    const queues = f.queues || [];
    const userFilter = users.length ? valueFilter('BEARBEITER_USER_ID', users) : null;
    const parts = [];
    let bookedHours = null;
    if (f.statuses.length) parts.push(orFilter('STATUS', f.statuses));
    if (queues.length) parts.push(valueFilter('ERRQ_ID', queues, { numeric: true }));
    if (f.kndIds.length) parts.push(orFilter('KND_ID', f.kndIds));
    if (f.text) parts.push(/^\d{5,}$/.test(f.text) ? ['SID', '=', Number(f.text)] : ['TITEL', 'contains', f.text]);
    if (f.titleAny && f.titleAny.length) parts.push(f.titleAny.map(w => ['TITEL', 'contains', w]).flatMap((x, i) => i ? ['or', x] : [x])); // Thema: eines der Stichwörter
    if (f.prios && f.prios.length) parts.push(orFilter('PRIORITY', f.prios));

    if (f.dateMode === 'booked') {
      // Tickets, auf die im Zeitraum Zeit gebucht wurde (von mir bzw. von allen)
      const realUsers = users.filter(u => u !== NONE);
      if (users.includes(NONE)) parts.push(valueFilter('BEARBEITER_USER_ID', [NONE])); // Ticket ohne Bearbeiter
      const cf = andAll([
        realUsers.length ? orFilter('BEARBEITER_USER_ID', realUsers) : null,
        f.from ? ['LST_DATUM', '>=', f.from + 'T00:00:00'] : null,
        f.to ? ['LST_DATUM', '<', addDays(f.to, 1) + 'T00:00:00'] : null,
      ]);
      const comments = await load('MDERRDA_MDERRDAC', { take: 5000, filter: cf.length ? cf : undefined, sqlColumns: ['SID', 'MDERRDA_SID', 'LFZ_STD', 'INABR_STD'] });
      bookedHours = {};
      for (const c of comments) {
        const b = bookedHours[c.MDERRDA_SID] ||= { std: 0, abr: 0 };
        b.std += c.LFZ_STD || 0; b.abr += c.INABR_STD || 0;
      }
      const sids = Object.keys(bookedHours).map(Number);
      if (!sids.length) return { rows: [], bookedHours };
      const rows = [];
      for (let i = 0; i < sids.length; i += 60) {
        const chunk = sids.slice(i, i + 60);
        rows.push(...await load('MDERRDA', { take: 1000, filter: andAll([orFilter('SID', chunk), ...parts]), sqlColumns: cols }));
      }
      rows.sort((a, b) => b.SID - a.SID);
      const ok = rows.filter(r => !queues.length || !('ERRQ_ID' in r) || matchesVals(r.ERRQ_ID, queues, true));
      return { rows: ok.slice(0, take), total: ok.length, bookedHours };
    }

    if (userFilter) parts.push(userFilter);
    if (f.dateMode === 'created') {
      if (f.from) parts.push(['ANLAGE_DATUM', '>=', f.from + 'T00:00:00']);
      if (f.to) parts.push(['ANLAGE_DATUM', '<', addDays(f.to, 1) + 'T00:00:00']);
    }
    const r = await api('data/load/MDERRDA', {
      tableName: 'MDERRDA', take, requireTotalCount: true,
      filter: parts.length ? andAll(parts) : undefined, sort: [{ selector: 'SID', desc: true }], sqlColumns: cols,
    });
    let rows = r.data || [];
    const n0 = rows.length;
    if (users.includes(NONE) && rows.length && 'BEARBEITER_USER_ID' in rows[0]) rows = rows.filter(x => matchesVals(x.BEARBEITER_USER_ID, users, false));
    if (queues.includes(NONE) && rows.length && 'ERRQ_ID' in rows[0]) rows = rows.filter(x => matchesVals(x.ERRQ_ID, queues, true));
    return { rows, total: rows.length === n0 ? r.totalCount : rows.length, bookedHours: null };
  }

  // Kunden-Übersicht: welche Kunden kommen in den Tickets der aktuellen Filter (ohne Kundenfilter) vor?
  async function customerFacets(f) {
    const res = await searchTickets({ ...f, kndIds: [] }, { cols: ['SID', 'KND_ID', 'MATCHCODE'], take: 5000 });
    const map = {};
    for (const r of res.rows) if (r.KND_ID) (map[r.KND_ID] ||= { id: r.KND_ID, name: r.MATCHCODE || r.KND_ID, n: 0 }).n++;
    return { list: Object.values(map).sort((a, b) => b.n - a.n), truncated: (res.total || 0) > res.rows.length };
  }
  // Kundensuche über alle Tickets (Kurzname/Nummer enthält q)
  async function searchCustomersByTickets(q) {
    const rows = await load('MDERRDA', { take: 3000, filter: [/^\d+$/.test(q) ? ['KND_ID', '=', q] : ['MATCHCODE', 'contains', q]], sort: [{ selector: 'SID', desc: true }], sqlColumns: ['SID', 'KND_ID', 'MATCHCODE'] });
    const map = {};
    for (const r of rows) if (r.KND_ID) (map[r.KND_ID] ||= { id: r.KND_ID, name: r.MATCHCODE || r.KND_ID, n: 0 }).n++;
    return Object.values(map).sort((a, b) => b.n - a.n);
  }

  async function searchAddresses(q) {
    const r = await api('data/load/DLG_TICKET_CREATE', {
      tableName: 'DLG_TICKET_CREATE', lookupColumnName: 'MEMO_ADRSEARCH', skip: 0, take: 20, searchValue: q, searchExpr: ['MATCH'], options: [], userData: {},
    });
    return r.data || [];
  }

  // Kundennummer zu einer Adresse (Firmensuche „Neues Ticket“) – aus bisherigen Tickets dieser Firma ermittelt.
  // Nur eindeutige Treffer zählen; sonst entscheidet billableDefault über den Namen.
  const kndCache = {};
  async function kndForAddress(c) {
    if (c.KND_ID) return c.KND_ID;
    if (c.ROW_ID in kndCache) return kndCache[c.ROW_ID];
    let id = null;
    try {
      const name = String(c.MATCH || '').trim();
      if (name.length >= 3) {
        const rows = await load('MDERRDA', { take: 200, filter: [['MATCHCODE', 'contains', name.slice(0, 40)]], sort: [{ selector: 'SID', desc: true }], sqlColumns: ['SID', 'KND_ID', 'MATCHCODE'] });
        const ids = [...new Set(rows.filter(r => r.KND_ID && normName(r.MATCHCODE) === normName(name)).map(r => String(r.KND_ID)))];
        if (ids.length === 1) id = ids[0];
      }
    } catch { /* Fallback: Name */ }
    return (kndCache[c.ROW_ID] = id);
  }

  // Bearbeiter-Liste (MultiData-Benutzer) – einmal pro Sitzung geladen
  let USERS = null;
  const loadUsers = once(() => USERS, v => { USERS = v; }, async () =>
    (await load('MDERRDA', { lookupColumnName: 'BEARBEITER_USER_ID', skip: 0, take: 2000, options: [] }))
      .filter(u => u.USER_ID).map(u => ({ id: u.USER_ID, name: `${u.VORNAME || ''} ${u.ZUNAME || ''}`.trim(), abt: u.ABT_ID || '', email: u.EMAIL || '' }))
      .sort((a, b) => a.name.localeCompare(b.name, 'de')));
  const userLabel = id => { const u = (USERS || []).find(x => x.id === id); return u ? `${u.name} (${u.id})` : (id || '–'); };

  // Ticket in Zielticket zusammenführen (wie „Zusätze → Tickets zusammenführen…“)
  async function mergeTickets(src, target) {
    if (Number(src.SID) === Number(target.SID)) throw new Error('Quelle und Ziel sind dasselbe Ticket.');
    await exec('MDERRDA', 'Cmd.Ticket.Merge', 'Md_Crm.TicketMerge', { destSID: Number(target.SID), retType: 'JSON', cmdName: 'Cmd.Ticket.Merge' }, { rowIds: [src.ROW_ID] });
    histOwn(src, {}, { k: '_', label: 'Zusammengeführt', to: `in #${target.SID}` });
    log('Tickets zusammengeführt', `#${src.SID} „${src.TITEL}“ → #${target.SID} „${target.TITEL}“`);
    ticketsChanged(src.SID, target.SID);
  }
  // Child-Ticket anlegen (wie „Zusätze → Child-Ticket erstellen“) – liefert die neue Ticket-ID
  async function createChildTicket(parent) {
    const r = await exec('MDERRDA', 'Cmd.Ticket.CreateSlave', 'Md_Crm.CreateSlaveTicket', { sid: Number(parent.SID) });
    if (!r || !r.ret) throw new Error('Child-Ticket wurde evtl. nicht angelegt.');
    log('Child-Ticket angelegt', `#${r.ret} unter #${parent.SID} „${parent.TITEL}“`);
    ticketsChanged(parent.SID, r.ret);
    return r.ret;
  }

  let QUEUES = null;
  const loadQueues = once(() => QUEUES, v => { QUEUES = v; }, async () =>
    (await load('MDERRDA', { lookupColumnName: 'ERRQ_ID', skip: 0, take: 200, options: [] })).map(q => ({ id: q.ERRQ_ID, name: q.MEMO_FK_DISPLAY || String(q.ERRQ_ID) })));
  const loadChildren = sid => load('MDERRDA', { take: 200, filter: [['MDERRDA_SID', '=', Number(sid)]], sort: [{ selector: 'SID', desc: true }], sqlColumns: TICKET_COLS });

  async function updateTicket(t, changes) {
    const saved = await updateRow('MDERRDA', t, changes, TICKET_DETAIL_COLS);
    if (saved) {
      histOwn(t, changes);
      log('Ticket geändert', `#${t.SID}: ` + Object.entries(changes).map(([k, v]) => `${k}=${k === 'STATUS' ? statusInfo(v)[1] : v}`).join(', '));
      ticketsChanged(t.SID);
    }
    return saved;
  }
  async function changeFirm(t, adr) {
    await exec('MDERRDA', 'Cmd.Ticket.ChangeAdr', 'Md_WebUser.ChangeTicketAdr', { SID: Number(t.SID), rowId: adr.ROW_ID });
    histOwn(t, {}, { k: 'MATCHCODE', label: 'Firma', from: histFmt('MATCHCODE', t.MATCHCODE), to: adr.MATCH });
    log('Firma geändert', `#${t.SID}: ${t.MATCHCODE} → ${adr.MATCH}`);
    ticketsChanged(t.SID);
  }
  // Zelle mit „QuickClose“ für Ticketlisten (Übersicht, Suche). Nur bei gesetztem Haken; Schließen erst beim zweiten Klick.
  function qcCell(r, where) {
    const td = el('td', { className: 'qcc' });
    if (r.STATUS === 'Z' || !r.ROW_ID) return td;
    const b = el('button', { type: 'button', className: 'btn sm warn', textContent: 'QuickClose', title: `#${r.SID} per QuickClose schließen – zum Bestätigen nochmal klicken` });
    for (const ev of ['mousedown', 'auxclick']) b.addEventListener(ev, e => e.stopPropagation());
    confirmBtn(b, 'Wirklich schließen?', async () => {
      const tr = b.closest('tr');
      try {
        await quickClose(r);
        r.STATUS = 'Z';
        if (tr) tr.classList.add('qcdone');
        b.replaceWith(el('span', { className: 'hint', textContent: '✔ geschlossen' }));
        toast(`✔ #${r.SID} „${r.TITEL || ''}“ per QuickClose geschlossen.`, 'ok', 5000);
      } catch (e) { toast(`✖ QuickClose #${r.SID} (${where}): ${e.message}`, 'err'); }
    });
    td.appendChild(b);
    return td;
  }
  async function quickClose(t) {
    await exec('MDERRDA', 'IND_TICKET.QuickClose', 'IND_TICKET.QuickClose', { cmdName: 'IND_TICKET.QuickClose' }, { rowIds: [t.ROW_ID] });
    histOwn(t, {}, { k: '_', label: 'QuickClose' });
    log('QuickClose', `#${t.SID} ${t.TITEL}`);
    ticketsChanged(t.SID);
  }

  // --- MultiData-Protokoll (Reiter „Protokoll“ im Ticket): wer hat wann welches Feld geändert ---
  // FIELDS/INFO sind HTML mit einer Zeile je Feld („Bearbeiter<br>Abteilung“ ↔ „A -> B<br>C -> D“)
  async function loadProtocol(sid) {
    const rows = await load('MDERRDA_MDERRDAP', { take: 500, sort: [{ selector: 'LOG_TIME', desc: true }], filter: [['MDERRDA_SID', '=', Number(sid)]],
      sqlColumns: ['ROW_ID', 'MDERRDA_SID', 'LOG_TIME', 'USER_ID', 'FIELDS', 'INFO'] });
    const lines = h => String(h || '').split(/<br\s*\/?>/i).map(htmlToText);
    const out = [];
    for (const r of rows) {
      const f = lines(r.FIELDS), i = lines(r.INFO);
      for (let k = 0; k < Math.max(f.length, i.length); k++) {
        if (!f[k] && !i[k]) continue;
        const [from, to] = String(i[k] || '').split(/\s*->\s*/), v = x => (x === 'Undefined' ? '' : x); // „Undefined“ = leer
        out.push({ at: String(r.LOG_TIME || '').slice(0, 19), user: r.USER_ID || '', label: f[k] || 'Änderung', from: to === undefined ? '' : v(from), to: v(to === undefined ? (i[k] || '') : to) });
      }
    }
    return out;
  }

  // --- Ticket-Verlauf: Änderungen an Status, Bearbeiter, Queue … ---
  // Änderungen über die Werkbank werden direkt eingetragen. Änderungen in MultiData oder durch Kolleg:innen erkennt die
  // Werkbank beim Öffnen/Aktualisieren des Tickets durch Vergleich mit dem zuletzt gesehenen Stand (nur in diesem Browser).
  const HIST_FIELDS = [['STATUS', 'Status'], ['BEARBEITER_USER_ID', 'Bearbeiter'], ['ERRQ_ID', 'Queue'], ['PRIORITY', 'Priorität'],
    ['MATCHCODE', 'Firma'], ['TITEL', 'Betreff'], ['MDERRDA_SID', 'Parent-Ticket'], ['SUPPRESS_NOTIFY', 'Keine Benachrichtigungen']];
  const histAll = () => store.get(CFG.store.history, {});
  const histGet = sid => histAll()[sid] || null;
  function histSave(sid, h) {
    const a = histAll(); a[sid] = h;
    const keys = Object.keys(a);
    if (keys.length > 400) keys.sort((x, y) => String(a[x].seen || '').localeCompare(String(a[y].seen || ''))).slice(0, keys.length - 400).forEach(k => delete a[k]);
    store.set(CFG.store.history, a);
  }
  const histSnap = t => ({ ...Object.fromEntries(HIST_FIELDS.map(([k]) => [k, t[k] ?? null])), _QUEUE: t.MDERRQ_FK__NAME_KB ?? null });
  function histFmt(k, v, snap = {}) {
    if (v == null || v === '') return '–';
    if (k === 'STATUS') return statusInfo(v)[1];
    if (k === 'PRIORITY') return prioInfo(v)[1];
    if (k === 'ERRQ_ID') return snap._QUEUE || ((QUEUES || []).find(q => String(q.id) === String(v)) || {}).name || String(v);
    if (k === 'BEARBEITER_USER_ID') return userLabel(v);
    if (k === 'SUPPRESS_NOTIFY') return v == 1 ? 'ja' : 'nein';
    if (k === 'MATCHCODE') return String(v).replace(/^\d+\s*-\s*/, '');
    if (k === 'MDERRDA_SID') return '#' + v;
    return String(v);
  }
  function histOwn(t, ch, note = null) {
    const now = localISO();
    const h = histGet(t.SID) || { since: now, seen: now, snap: histSnap(t), ch: [] };
    const next = { ...h.snap, ...ch, ...(ch.MDERRQ_FK__NAME_KB ? { _QUEUE: ch.MDERRQ_FK__NAME_KB } : {}) };
    for (const [k, label] of HIST_FIELDS) if (k in ch) h.ch.unshift({ at: now, k, label, from: histFmt(k, h.snap[k], h.snap), to: histFmt(k, ch[k], next), src: 'wb', by: ME || '' });
    if (note) h.ch.unshift({ at: now, src: 'wb', by: ME || '', from: '', to: '', ...note });
    h.own = Date.now(); h.ch = h.ch.slice(0, 150);
    histSave(t.SID, h);
  }
  // Beim Laden: Unterschiede zum zuletzt gesehenen Stand eintragen
  function histDetect(t) {
    const now = localISO(), snap = histSnap(t), h = histGet(t.SID);
    if (!h) { histSave(t.SID, { since: now, seen: now, snap, ch: [] }); return; }
    const own = Date.now() - (h.own || 0) < 120000; // eben über die Werkbank geändert
    for (const [k, label] of HIST_FIELDS) {
      if (String(h.snap[k] ?? '') === String(snap[k] ?? '')) continue;
      if (own && h.ch.some(c => c.k === k && c.src === 'wb' && Date.now() - Date.parse(c.at) < 180000)) continue; // schon eingetragen
      h.ch.unshift({ at: own ? now : (t.DATE_MODIFIED || now), k, label, from: histFmt(k, h.snap[k], h.snap), to: histFmt(k, snap[k], snap),
        src: own ? 'wb' : 'ext', by: own ? (ME || '') : '', after: own ? null : h.seen });
    }
    h.snap = snap; h.seen = now; h.ch = h.ch.slice(0, 150);
    histSave(t.SID, h);
  }
  // userId: undefined = Standard (ich), null = kein Bearbeiter (Ticket bleibt in der Queue), sonst Benutzer-ID; errqId: Queue (leer = Standard)
  async function createTicket({ adrRowId, title, html, suppressNotify, priority = null, status = null, userId, errqId = null }) {
    const d = await api('data/InitNewRow/DLG_TICKET_CREATE', { tableName: 'DLG_TICKET_CREATE', values: { MEMO_BATCH: 'true' }, copy: false });
    const r = await exec('DLG_TICKET_CREATE', 'Cmd.CreateTicket', 'Md_WebUser.CreateTicket', {
      adrRowId, title, theNotiz: html, priority: priority ?? d.PRIORITY ?? 3, status: status ?? d.STATUS ?? 'N', errId: d.ERR_ID ?? 'REQUEST',
      errqId: errqId ?? d.ERRQ_ID ?? 1, userId: userId === undefined ? d.BEARBEITER_USER_ID : userId, abtId: null, termin: null, vDate: null,
      supNotify: !!suppressNotify, noSla: false, ticketIdExt: null, prjId: null, Mt_Document: null,
    });
    const rowId = JSON.parse(r.selectInfos || '[]')[0]?.rowIds?.[0];
    if (!rowId) throw new Error('Ticket angelegt, aber keine ID erhalten.');
    let t = await ticketByRowId(rowId);
    // Hat MultiData Bearbeiter/Queue anders gesetzt als gewünscht (z. B. Ersteller als Bearbeiter), gleich korrigieren
    const fix = {};
    if (userId !== undefined && (t.BEARBEITER_USER_ID || null) !== (userId || null)) fix.BEARBEITER_USER_ID = userId || null;
    if (errqId != null && String(t.ERRQ_ID ?? '') !== String(errqId)) fix.ERRQ_ID = Number(errqId);
    if (Object.keys(fix).length) { await updateRow('MDERRDA', t, fix, TICKET_DETAIL_COLS); t = await ticketByRowId(rowId); }
    log('Ticket angelegt', `#${t.SID} ${title}${t.BEARBEITER_USER_ID ? '' : ' (ohne Bearbeiter)'}`);
    ticketsChanged(t.SID);
    return t;
  }

  // --- Kommentare ---
  async function loadCommentRows(opts) {
    if (WEG_OK) {
      try { return await load('MDERRDA_MDERRDAC', { ...opts, sqlColumns: commentCols() }); }
      catch (e) { if (!e.status) throw e; WEG_OK = false; console.warn('[Werkbank] Wegzeit/Wegstrecke nicht verfügbar – Vor-Ort-Kennzeichen deaktiviert.', e.message); }
    }
    return load('MDERRDA_MDERRDAC', { ...opts, sqlColumns: COMMENT_COLS });
  }
  const loadComments = sid => loadCommentRows({ take: 1000, filter: [['MDERRDA_SID', '=', Number(sid)]], sort: [{ selector: 'LST_DATUM', desc: true }] });
  const commentBySid = async sid => (await loadCommentRows({ filter: [['SID', '=', Number(sid)]] }))[0];

  const loadDocs = sid => load('MDERRDA_MDDOC', { take: 500, filter: [['MDERRDA_SID', '=', Number(sid)]], sort: [{ selector: 'DATUM', desc: true }], sqlColumns: DOC_COLS });

  // Empfänger-Vorschläge (Kontakte der Firma) – wie das Feld „An“ in MultiData
  async function emailSuggestions(kndId) {
    try {
      const r = await load('MDERRDA', { lookupColumnName: 'EMAIL_TO', skip: 0, take: 300,
        options: [{ parameters: [{ name: 'pKndId', value: null, dbType: 28 }, { name: 'kndId', value: String(kndId), dbType: 28 }] }] });
      return r.filter(x => x.EMAIL).map(x => ({ email: x.EMAIL, label: (x.BEZEICHNUNG || x.EMAIL).trim() }));
    } catch { return []; }
  }
  const splitMails = s => String(s || '').split(/[;,\s]+/).map(x => x.trim()).filter(Boolean);
  const validMail = m => /^[^@\s;,<>]+@[^@\s;,<>]+\.[a-z]{2,}$/i.test(m);

  // Neuer Kommentar inkl. Zeit. minutes = 0 → reiner Kommentar ohne Zeit.
  // mail = { to[], cc[], bcc[] } → wird als Mail versendet (emailKz). files = File[] → Anhänge.
  async function addComment(t, { date, minutes, html, kontaktart, billable, abrHours, mail = null, files = [], onsite = false }) {
    if (onsite && !WEG_OK) throw new Error('Vor-Ort-Kennzeichen nicht möglich: MultiData liefert die Felder Wegzeit/Wegstrecke nicht. Nichts gespeichert.');
    if (mail) {
      const fresh = await load('MDERRDA', { filter: [['SID', '=', Number(t.SID)]], sqlColumns: ['ROW_ID', 'SID', 'SUPPRESS_NOTIFY'] }).then(r => r[0]);
      if (!fresh) throw new Error(`Ticket #${t.SID} nicht gefunden – Mail nicht gesendet.`);
      t.SUPPRESS_NOTIFY = fresh.SUPPRESS_NOTIFY;
      if (fresh.SUPPRESS_NOTIFY == 1) {
        const e = new Error('Am Ticket ist (inzwischen) „Keine Benachrichtigungen“ gesetzt – Mail wurde NICHT gesendet. Haken entfernen und erneut senden.');
        e.code = 'SUPPRESS'; throw e;
      }
      const all = [...mail.to, ...mail.cc, ...mail.bcc];
      if (!mail.to.length) throw new Error('Mindestens ein Empfänger in „An“ nötig.');
      const bad = all.filter(m => !validMail(m));
      if (bad.length) throw new Error('Ungültige Adresse(n): ' + bad.join(', '));
    }
    const docIds = await uploadFiles(files);
    let start;
    if (date === todayStr()) { const n = new Date(); start = Math.max(0, Math.floor((n.getHours() * 60 + n.getMinutes()) / CFG.roundTo) * CFG.roundTo - minutes); }
    else start = CFG.defaultStartIfPast;
    const end = Math.min(start + minutes, 23 * 60 + 59);
    await api('data/InitNewRow/DLG_MDERRDAC', { tableName: 'DLG_MDERRDAC', values: { ROW_ID: crypto.randomUUID() }, copy: false });
    const r = await exec('DLG_MDERRDAC', 'CMD.CreateComment', 'Md_WebUser.CreateTicketComment', {
      sid: Number(t.SID), title: t.TITEL, lstId: kontaktart || (mail ? 'MAIL' : CFG.defaultKontaktart), status: 'Z',
      emailKz: !!mail, // nur bei ausdrücklichem Mailversand
      notiz: html, Mt_Document: docIds.length ? docIds : null, startTime: apiDT(date, start), endTime: apiDT(date, end), timeText: null,
      isComment: false,
      mailTo: mail ? mail.to.join(';') : null, mailCc: mail && mail.cc.length ? mail.cc.join(';') : null, mailBcc: mail && mail.bcc.length ? mail.bcc.join(';') : null,
      CSID: null, parentCSID: null, createThread: false,
    });
    const cid = r && r.ret;
    if (!cid) throw new Error('Kommentar wurde evtl. nicht angelegt.');
    await exec('DLG_MDERRDAC', 'CMD.UpdateInAbrStd', 'IND_WEB_RESETABRSTD', { commentSid: cid, setAbrStd: !!billable });
    let c = null;
    if (billable && minutes > 0) {
      // Beim Anlegen übernimmt MultiData „abrechenbar“ i. d. R. direkt; abweichende Stunden bzw. Fallback über „Manuell“
      c = await commentBySid(cid);
      const want = abrHours ?? c.LFZ_STD;
      if (Number(c.INABR_STD) !== Number(want)) await updateRow('MDERRDA_MDERRDAC', c, { INABR_STD: want, LFZ_STD_MAN: 1 }, commentCols());
    }
    if (onsite) {
      c = await commentBySid(cid);
      if (!WEG_OK || !c) throw new Error('Kommentar angelegt, aber Wegzeit/Wegstrecke konnten nicht gesetzt werden – bitte in MultiData nachtragen.');
      await updateRow('MDERRDA_MDERRDAC', c, { WEGZEIT: 1, WEGSTRECKE: 1 }, commentCols());
    }
    if (mail) {
      c = await commentBySid(cid);
      log('Mail gesendet', `#${t.SID}: An ${mail.to.join(', ')}${mail.cc.length ? ' · Cc ' + mail.cc.join(', ') : ''}${mail.bcc.length ? ' · Bcc ' + mail.bcc.join(', ') : ''}` +
        `${files.length ? ' · ' + files.length + ' Anhang/Anhänge' : ''} · ${c?.EMAIL_DATUM ? 'versendet ' + fmtDateTime(c.EMAIL_DATUM) : 'Versandzeit noch offen'}`);
    }
    log('Kommentar angelegt', `#${t.SID}: ${fmtDate(date)} ${minutes} min${billable ? ', abrechenbar ' + fmtH(abrHours ?? minutes / 60) : ''}${onsite ? ', vor Ort' : ''}${files.length ? ', ' + files.length + ' Anhang/Anhänge' : ''}`);
    ticketsChanged(t.SID);
    return { cid, emailDate: c?.EMAIL_DATUM || null };
  }

  // Kommentar bearbeiten. changes: { html?, date?, from?, to?, manual?, std?, abr?, kontaktart?, onsite? }
  async function editComment(c, ch) {
    const v = {};
    if (ch.onsite != null) { v.WEGZEIT = ch.onsite ? 1 : 0; v.WEGSTRECKE = ch.onsite ? 1 : 0; }
    if (ch.html != null) v.NOTIZ = ch.html;
    if (ch.kontaktart) v.LST_ID = ch.kontaktart;
    if (ch.date && ch.from != null && ch.to != null) {
      v.LFZ_VON = dbDT(ch.date, ch.from); v.LFZ_BIS = dbDT(ch.date, ch.to); v.LST_DATUM = dbDT(ch.date, ch.from);
    }
    if (ch.manual) { v.LFZ_STD_MAN = 1; if (ch.std != null) v.LFZ_STD = ch.std; if (ch.abr != null) v.INABR_STD = ch.abr; }
    else if (ch.manual === false) { v.LFZ_STD_MAN = 0; }
    const saved = await updateRow('MDERRDA_MDERRDAC', c, v, commentCols());
    if (!saved) return null;
    log('Kommentar geändert', `#${c.MDERRDA_SID} / K${c.SID}: ` + Object.keys(v).map(k => k === 'NOTIZ' ? 'Text' : `${k}=${v[k]}`).join(', '));
    ticketsChanged(c.MDERRDA_SID);
    return saved;
  }
  async function deleteComment(c) {
    await deleteRows('MDERRDA_MDERRDAC', [c.ROW_ID]);
    log('Kommentar gelöscht', `#${c.MDERRDA_SID} / K${c.SID} (${fmtDateTime(c.LST_DATUM)}, ${fmtH(c.LFZ_STD)} h): ${htmlToText(c.NOTIZ).slice(0, 120)}`);
    ticketsChanged(c.MDERRDA_SID);
  }

  let KONTAKTARTEN = null;
  const kontaktarten = once(() => KONTAKTARTEN, v => { KONTAKTARTEN = v; }, async () => {
    try { return (await load('MDERRDA_MDERRDAC', { lookupColumnName: 'LST_ID', skip: 0, take: 100, options: [] })).map(x => [x.LST_ID, x.BEZEICHNUNG1 || x.LST_ID]); }
    catch { return [['SUPPORT', 'Support'], ['VORORT', 'vor Ort'], ['TELEFON', 'Telefonisch'], ['WARTUNG', 'Wartung'], ['INFO', 'interne Notiz']]; }
  });

  // --- Einstellungen (Signatur, eigene Textbausteine) – nur in diesem Browser ---
  const settings = () => ({ signature: '', autoSignature: true, blocks: [], showMdBlocks: true, ...store.get(CFG.store.settings, {}) });
  const saveSettings = s => store.set(CFG.store.settings, s);

  // --- Internes Zeiten-Ticket (ein Ticket je Monat, z. B. „Zeiten LE NOV 26“) ---
  const MONTHS_EN = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const monthKey = d => String(d).slice(0, 7);                       // '2026-11'
  const prevMonth = k => { let [y, m] = k.split('-').map(Number); if (--m < 1) { m = 12; y--; } return `${y}-${pad(m)}`; };
  const monthTag = k => `${MONTHS_EN[+k.slice(5, 7) - 1]} ${k.slice(2, 4)}`; // 'NOV 26'
  const internCfg = () => ({ k: '', pattern: CFG.intern.pattern, firm: null, tickets: {}, ...(settings().intern || {}) });
  const saveIntern = patch => saveSettings({ ...settings(), intern: { ...internCfg(), ...patch } });
  // ältere Version: „Fehlzeiten ausgleichen auf Ticket …“ → als Ticket des aktuellen Monats übernehmen
  if (settings().timesTicket && !internCfg().tickets[monthKey(todayStr())]) {
    saveIntern({ tickets: { ...internCfg().tickets, [monthKey(todayStr())]: Number(settings().timesTicket) } });
    const s0 = settings(); delete s0.timesTicket; saveSettings(s0);
  }
  async function internKuerzel() {
    const c = internCfg(); if (c.k) return c.k.trim();
    const id = await me(), u = (await loadUsers().catch(() => [])).find(x => x.id === id);
    return (u && u.name ? u.name.split(/\s+/).filter(Boolean).map(w => w[0]).join('') : String(id)).toUpperCase().slice(0, 4);
  }
  async function internTitle(k) {
    return (internCfg().pattern || CFG.intern.pattern).replace('{K}', await internKuerzel()).replace('{MON}', MONTHS_EN[+k.slice(5, 7) - 1])
      .replace('{YYYY}', k.slice(0, 4)).replace('{YY}', k.slice(2, 4)).replace(/\s+/g, ' ').trim();
  }
  // Ticket für einen Monat: zuerst das gemerkte, sonst per Betreff suchen (und merken)
  async function findInternTicket(k) {
    const c = internCfg();
    if (c.tickets[k]) { const t = await ticketBySid(c.tickets[k]); if (t) return t; }
    const title = await internTitle(k);
    const rows = await load('MDERRDA', { take: 20, filter: [['TITEL', 'contains', title]], sort: [{ selector: 'SID', desc: true }], sqlColumns: TICKET_COLS });
    const t = rows.find(r => String(r.TITEL || '').trim().toUpperCase() === title.toUpperCase()) || null;
    if (t) saveIntern({ tickets: { ...internCfg().tickets, [k]: t.SID } });
    return t;
  }
  async function internAddress() {
    const c = internCfg(); if (c.firm && c.firm.ROW_ID) return c.firm;
    const name = String((team().intern[0] || {}).name || '').replace(/^\d+\s*-\s*/, '');
    if (!name) throw new Error('Bitte unter ⚙ → Internes Zeiten-Ticket die Firma wählen.');
    const res = await searchAddresses(name);
    const best = res.find(a => normName(a.MATCH) === normName(name)) || res.find(a => normName(a.MATCH).includes(normName(name)));
    if (!best) throw new Error(`Firma „${name}“ nicht gefunden – bitte unter ⚙ → Internes Zeiten-Ticket wählen.`);
    const firm = { ROW_ID: best.ROW_ID, MATCH: best.MATCH }; saveIntern({ firm });
    return firm;
  }
  // Neues Monats-Ticket: Firma (Standard: erste interne Firma), Priorität Niedrig, Status Warten intern; Vormonat per QuickClose schließen
  async function createInternTicket(k) {
    const exists = await findInternTicket(k).catch(() => null);
    if (exists) throw new Error(`Für ${monthTag(k)} gibt es schon #${exists.SID} „${exists.TITEL}“.`);
    const title = await internTitle(k), firm = await internAddress();
    const t = await createTicket({ adrRowId: firm.ROW_ID, title, html: `<p>Interne Zeiten ${monthTag(k)}</p>`, suppressNotify: true,
      priority: CFG.intern.priority, status: CFG.intern.status });
    const fix = {};
    if (Number(t.PRIORITY) !== CFG.intern.priority) fix.PRIORITY = CFG.intern.priority;
    if (t.STATUS !== CFG.intern.status) fix.STATUS = CFG.intern.status;
    if (t.SUPPRESS_NOTIFY != 1) fix.SUPPRESS_NOTIFY = 1;
    if (Object.keys(fix).length) await updateTicket(t, fix);
    saveIntern({ tickets: { ...internCfg().tickets, [k]: t.SID } });
    let closed = null;
    const old = await findInternTicket(prevMonth(k)).catch(() => null);
    if (old && old.STATUS !== 'Z') { await quickClose(old); closed = old; }
    log('Internes Zeiten-Ticket angelegt', `#${t.SID} ${title}${closed ? ` · #${closed.SID} geschlossen` : ''}`);
    return { t, closed };
  }

  // Textbausteine aus MultiData (nur HTML-Bausteine; RTF-Bausteine sind für Berichte gedacht)
  let MD_BLOCKS = null;
  async function mdTextBlocks() {
    if (MD_BLOCKS) return MD_BLOCKS;
    try {
      const l = await api('rex/TextBlocks/SYTXTBR_HTML', undefined, 'GET');
      MD_BLOCKS = (Array.isArray(l) ? l : []).filter(b => b.text && !/^\{\\rtf/.test(b.text) && /<\w/.test(b.text))
        .map(b => ({ id: b.id, name: (b.title && b.title !== 'x' ? b.title : b.id), html: b.text, group: b.grouping || '' }));
    } catch { MD_BLOCKS = []; }
    return MD_BLOCKS;
  }

  // --- Entwürfe (automatisch gespeichert, pro Ticket bzw. für „Neues Ticket“) ---
  const drafts = {
    all: () => store.get(CFG.store.drafts, {}),
    get: key => drafts.all()[key] || null,
    set(key, d) { const a = drafts.all(); a[key] = { ...d, key, tab: TAB_ID, savedAt: new Date().toISOString() }; store.set(CFG.store.drafts, a); updateBadges(); },
    del(key) { const a = drafts.all(); delete a[key]; store.set(CFG.store.drafts, a); updateBadges(); },
  };

  // --- Inbox: Benachrichtigungen aus meinen Tickets ---
  // Typen: assign (neu zugewiesen), reply (Kundenantwort), comment (Kommentar von Kolleg:in), reopen (Wieder neu), due (Termin fällig), md (MultiData)
  const INBOX_TYPES = { assign: '🆕 Neu zugewiesen', reply: '✉ Kundenantwort', comment: '💬 Kommentar Kolleg:in', reopen: '🔁 Wieder neu', due: '⏰ Termin fällig', change: '✎ Änderung', md: '🔔 MultiData' };
  const muteStatuses = () => new Set(String(settings().muteStatus ?? 'ZP').split(/[\s,;]+/).map(x => x.trim().toUpperCase()).filter(Boolean));
  const inboxState = () => ({ items: {}, known: null, last: null, ...store.get(CFG.store.inbox, {}) });
  // --- Ton bei neuen / mir zugewiesenen Tickets (⚙ → Benachrichtigungen) ---
  // Der Klang wird hier erzeugt (WAV), kein Download. Lautsprecher-Wahl über setSinkId (Chrome/Edge); sonst Standard-Lautsprecher.
  const SND_KEY = 'mdqt.sndPlayed';
  const sndCfg = () => { const st = settings(); return { onNew: st.sndNew !== false, onAssign: st.sndAssign !== false, tone: st.sndTone || 'gong', vol: st.sndVol ?? 70, sink: st.sndSink || '' }; };
  const SND_TONES = { gong: [[660, 0, .55], [880, .16, .75]], ping: [[1320, 0, .35]], dreiklang: [[523, 0, .3], [659, .13, .3], [784, .26, .6]], glocke: [[988, 0, 1.1], [1482, 0, .7]] };
  function sndWav(tone, vol) {
    const notes = SND_TONES[tone] || SND_TONES.gong, rate = 22050;
    const len = Math.ceil(rate * Math.max(...notes.map(([, at, d]) => at + d)) + rate * .05);
    const buf = new ArrayBuffer(44 + len * 2), v = new DataView(buf);
    const str = (o, t) => [...t].forEach((c, i) => v.setUint8(o + i, c.charCodeAt(0)));
    str(0, 'RIFF'); v.setUint32(4, 36 + len * 2, true); str(8, 'WAVEfmt '); v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true);
    v.setUint32(24, rate, true); v.setUint32(28, rate * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true); str(36, 'data'); v.setUint32(40, len * 2, true);
    const amp = Math.max(0, Math.min(100, vol)) / 100 * .5 / notes.length;
    for (let i = 0; i < len; i++) {
      const t = i / rate; let x = 0;
      for (const [f, at, d] of notes) {
        const u = t - at; if (u < 0 || u > d) continue;
        const env = Math.min(1, u / .008) * Math.exp(-u * 4.5 / d); // weicher Anschlag, ausklingen
        x += env * (Math.sin(2 * Math.PI * f * u) + .25 * Math.sin(4 * Math.PI * f * u));
      }
      v.setInt16(44 + i * 2, Math.max(-1, Math.min(1, x * amp)) * 32767, true);
    }
    return URL.createObjectURL(new Blob([buf], { type: 'audio/wav' }));
  }
  async function sndPlay(cfg = sndCfg()) {
    const url = sndWav(cfg.tone, cfg.vol), a = new Audio(url);
    try {
      if (cfg.sink && typeof a.setSinkId === 'function') { try { await a.setSinkId(cfg.sink); } catch { /* Gerät weg → Standard */ } }
      await a.play();
      await new Promise(r => { a.onended = r; setTimeout(r, 3000); });
    } finally { URL.revokeObjectURL(url); }
  }
  // kind: 'new' | 'assign'. Pro Ticket nur EIN Ton, auch über mehrere Tabs (gemeinsamer Speicher).
  async function sndNotify(kind, sids) {
    const cfg = sndCfg();
    if (!(kind === 'new' ? cfg.onNew : cfg.onAssign) || !sids.length) return;
    const played = store.get(SND_KEY, {}), now = Date.now();
    for (const k of Object.keys(played)) if (now - played[k] > 864e5) delete played[k];
    const todo = sids.filter(x => !played[x]);
    if (!todo.length) return;
    todo.forEach(x => { played[x] = now; });
    store.set(SND_KEY, played);
    try { await sndPlay(cfg); }
    catch { // Browser lässt Ton erst nach einem Klick auf der Seite zu → ein anderer Tab darf es versuchen
      const p = store.get(SND_KEY, {}); todo.forEach(x => delete p[x]); store.set(SND_KEY, p);
    }
  }
  let inboxBusy = null;
  function refreshInbox() { return inboxBusy ||= doRefreshInbox().finally(() => { inboxBusy = null; }); }
  async function doRefreshInbox() {
    const meId = await me();
    const st = inboxState();
    const firstRun = !st.known;
    const now = new Date().toISOString(), today = todayStr();
    const since = addDays(today, -CFG.inboxDays) + 'T00:00:00';
    const add = (key, item, readOnFirstRun = true) => {
      if (st.items[key]) return;
      st.items[key] = { ...item, key, found: now, read: firstRun && readOnFirstRun && (item.date || '') < addDays(today, -1) };
    };
    const mine = await load('MDERRDA', {
      take: 3000, filter: andAll([['BEARBEITER_USER_ID', '=', meId], [['STATUS', '<>', 'Z'], 'or', ['DATE_MODIFIED', '>=', since]]]),
      sqlColumns: [...TICKET_COLS, 'TERMIN'],
    });
    const bySid = Object.fromEntries(mine.map(t => [t.SID, t]));
    const open = mine.filter(t => t.STATUS !== 'Z');
    const base = t => ({ sid: t.SID, title: t.TITEL, cust: t.MATCHCODE, kndId: t.KND_ID });
    // 1) Neu zugewiesen: offene Tickets, die beim letzten Abruf noch nicht meine waren
    const known = new Set(st.known || []);
    const assigned = [];
    for (const t of open) {
      if (!firstRun && !known.has(t.SID)) assigned.push(t.SID);
      if (firstRun ? (t.ANLAGE_DATUM || '') >= today : !known.has(t.SID))
        add('assign:' + t.SID + ':' + (t.DATE_MODIFIED || ''), { type: 'assign', date: t.DATE_MODIFIED || t.ANLAGE_DATUM, ...base(t), text: `Status: ${statusInfo(t.STATUS)[1]}` }, false);
    }
    st.known = open.map(t => t.SID);
    // 2) Wieder neu  3) Termin fällig
    for (const t of open) {
      if (t.STATUS === 'NR') add('reopen:' + t.SID + ':' + (t.DATE_MODIFIED || ''), { type: 'reopen', date: t.DATE_MODIFIED, ...base(t), text: 'Ticket wurde wieder geöffnet.' });
      if (t.TERMIN && t.TERMIN.slice(0, 10) <= today) add('due:' + t.SID + ':' + t.TERMIN.slice(0, 10), { type: 'due', date: t.TERMIN, ...base(t), text: `Termin ${fmtDateTime(t.TERMIN)}` }, false);
    }
    // 4) Kundenantworten und Kommentare anderer in meinen Tickets
    const sids = Object.keys(bySid).map(Number);
    for (let i = 0; i < sids.length; i += 60) {
      const cs = await load('MDERRDA_MDERRDAC', {
        take: 2000, filter: andAll([orFilter('MDERRDA_SID', sids.slice(i, i + 60)), ['LST_DATUM', '>=', since], ['BEARBEITER_USER_ID', '<>', meId]]),
        sqlColumns: ['SID', 'MDERRDA_SID', 'BEARBEITER_USER_ID', 'LST_DATUM', 'LST_ID', 'MEMO_IA', 'EMAIL_TO', 'NOTIZ'],
      });
      for (const c of cs) {
        const t = bySid[c.MDERRDA_SID]; if (!t) continue;
        const snip = htmlToText(c.NOTIZ).slice(0, 220);
        if (c.MEMO_IA === '1' || c.MEMO_IA === 1) add('reply:' + c.SID, { type: 'reply', date: c.LST_DATUM, ...base(t), from: c.EMAIL_TO, text: snip });
        else if (c.BEARBEITER_USER_ID && c.BEARBEITER_USER_ID !== 'SUPPORT') add('comment:' + c.SID, { type: 'comment', date: c.LST_DATUM, ...base(t), from: c.BEARBEITER_USER_ID, text: snip });
      }
    }
    // 5) Änderungen an meinen offenen Tickets (Status, Felder …), die keine Antwort/kein Kommentar waren und nicht von mir über die Werkbank kamen
    const prevMod = st.mod || {}, own = (() => { try { return JSON.parse(localStorage.getItem(OWN_KEY) || '{}'); } catch { return {}; } })();
    const mute = muteStatuses();
    // schon vorhandene Änderungs-Meldungen zu Tickets in einem stummen Status entfernen
    for (const [k, v] of Object.entries(st.items)) if (v.type === 'change' && bySid[v.sid] && mute.has(String(bySid[v.sid].STATUS || '').toUpperCase())) delete st.items[k];
    const eventSids = new Set(Object.values(st.items).filter(x => (x.found || '') === now).map(x => x.sid));
    for (const t of open) {
      const was = prevMod[t.SID];
      if (firstRun || !was || !t.DATE_MODIFIED || t.DATE_MODIFIED === was || eventSids.has(t.SID)) continue;
      if (mute.has(String(t.STATUS || '').toUpperCase())) continue; // z. B. ZP: keine Meldung
      const modTs = Date.parse(t.DATE_MODIFIED);
      if (own[t.SID] && Math.abs(modTs - own[t.SID]) < 10 * 60e3) continue; // eigene Änderung
      add('change:' + t.SID + ':' + t.DATE_MODIFIED, { type: 'change', date: t.DATE_MODIFIED, ...base(t), text: `Ticket geändert – Status: ${statusInfo(t.STATUS)[1]}` }, false);
    }
    st.mod = Object.fromEntries(open.map(t => [t.SID, t.DATE_MODIFIED || '']));
    // 6) Benachrichtigungen von MultiData selbst
    try {
      const n = await api('notification/load', {});
      for (const x of (n.notifications || [])) {
        const id = x.id ?? x.ID ?? x.SID ?? JSON.stringify(x).slice(0, 80);
        add('md:' + id, { type: 'md', date: x.date || x.created || x.DATE_CREATED || now, sid: x.sid || x.SID || null, title: x.title || x.subject || x.TITEL || 'MultiData', cust: '', text: x.text || x.message || x.body || '' }, false);
      }
    } catch { /* optional */ }
    // Alte Einträge (> 30 Tage) aufräumen
    const cut = addDays(today, -30);
    for (const [k, v] of Object.entries(st.items)) if ((v.found || '') < cut) delete st.items[k];
    st.last = now;
    store.set(CFG.store.inbox, st);
    if (assigned.length) sndNotify('assign', assigned);
    return st;
  }
  // Ticket-Updates auf der Übersicht entfernen (in der Inbox bleiben sie als gelesen erhalten)
  function dismissInbox(keys) {
    const st = inboxState();
    for (const k of keys) if (st.items[k]) { st.items[k].dismissed = true; st.items[k].read = true; }
    store.set(CFG.store.inbox, st);
  }
  function setInboxRead(keys, read = true) {
    const st = inboxState();
    for (const k of keys) if (st.items[k]) st.items[k].read = read;
    store.set(CFG.store.inbox, st);
  }

  // ===========================================================================
  // 6. Oberfläche
  // ===========================================================================
  const css = `
  /* ---------- Design-Tokens (hell) – Farben, Radien, Schatten an einer Stelle ---------- */
  #mdqt-panel,#mdqt-fab{--mq-accent:#0d9488;--mq-accent-h:#0f766e;--mq-accent-a:#115e59;--mq-on-accent:#fff;--mq-ring:rgba(13,148,136,.28);
    --mq-danger:#dc2626;--mq-danger-h:#b91c1c;--mq-ok:#15803d;--mq-warn:#ea580c;--mq-amber:#f59e0b;
    --mq-r-sm:6px;--mq-r:8px;--mq-r-lg:12px;
    --mq-font:"Segoe UI Variable Text","Segoe UI",system-ui,-apple-system,Roboto,"Helvetica Neue",Arial,sans-serif}
  #mdqt-panel{--mq-bg:#fff;--mq-fg:#1e293b;--mq-input:#fff;--mq-soft:#f8fafc;--mq-soft2:#f1f5f9;--mq-border:#e2e8f0;--mq-border2:#cbd5e1;--mq-line:#eef2f6;
    --mq-muted:#64748b;--mq-muted2:#475569;--mq-accent-soft:#e6f6f4;--mq-accent-soft2:#ccede9;--mq-accent-fg:#0f766e;--mq-edit:#f3fbfa;--mq-btn:#fff;
    --mq-warn-bg:#fff7ed;--mq-warn-bd:#fed7aa;--mq-mail-bg:#f5f9ff;--mq-unread:#fffbeb;--mq-hover:#f1f9f8;--mq-tag:#f1f5f9;--mq-link2:#1d4ed8;--mq-link:#0f766e;
    --mq-hdr:#fff;--mq-hdr-fg:#475569;--mq-shadow:0 24px 48px -12px rgba(15,23,42,.28),0 4px 12px rgba(15,23,42,.08);--mq-shadow-sm:0 1px 2px rgba(15,23,42,.06);
    --mq-scheme:light}
  /* ---------- Design-Tokens (dunkel) ---------- */
  #mdqt-panel.dark{--mq-accent:#14b8a6;--mq-accent-h:#2dd4bf;--mq-accent-a:#5eead4;--mq-on-accent:#042f2e;--mq-ring:rgba(45,212,191,.35);
    --mq-bg:#16181d;--mq-fg:#e5e7eb;--mq-input:#1d2026;--mq-soft:#1c1f25;--mq-soft2:#23272e;--mq-border:#2f343c;--mq-border2:#3c424b;--mq-line:#262a31;
    --mq-muted:#8b929c;--mq-muted2:#aab1bb;--mq-accent-soft:#12302d;--mq-accent-soft2:#174440;--mq-accent-fg:#5eead4;--mq-edit:#142725;--mq-btn:#1f2329;
    --mq-warn-bg:#2d2214;--mq-warn-bd:#5c3d16;--mq-mail-bg:#17202d;--mq-unread:#25231a;--mq-hover:#1b2a29;--mq-tag:#262b33;--mq-link2:#93c5fd;--mq-link:#5eead4;
    --mq-hdr:#1b1e24;--mq-hdr-fg:#aab1bb;--mq-shadow:0 24px 48px -12px rgba(0,0,0,.6),0 4px 12px rgba(0,0,0,.35);--mq-shadow-sm:0 1px 2px rgba(0,0,0,.3);
    --mq-scheme:dark}

  /* ---------- Schnellstart-Knopf ---------- */
  #mdqt-fab{position:fixed;right:20px;bottom:20px;z-index:99998;display:inline-flex;align-items:center;gap:6px;
    background:linear-gradient(135deg,#14b8a6,#0f766e);color:#fff;border:none;border-radius:999px;padding:11px 18px;
    font:600 13px/1 var(--mq-font);letter-spacing:.01em;box-shadow:0 8px 20px -6px rgba(13,148,136,.65),0 2px 6px rgba(15,23,42,.18);
    cursor:pointer;transition:transform .15s ease,box-shadow .15s ease}
  #mdqt-fab:hover{transform:translateY(-2px);box-shadow:0 12px 26px -6px rgba(13,148,136,.7),0 3px 8px rgba(15,23,42,.2)}
  #mdqt-fab:active{transform:translateY(0)}
  #mdqt-fab:focus-visible{outline:none;box-shadow:0 0 0 3px #fff,0 0 0 6px var(--mq-accent)}

  /* ---------- Fenster ---------- */
  #mdqt-panel{position:fixed;top:56px;right:12px;bottom:66px;z-index:99999;width:min(1040px,calc(100vw - 24px));display:none;
    flex-direction:column;background:var(--mq-bg);color:var(--mq-fg);border-radius:var(--mq-r-lg);border:1px solid var(--mq-border);box-shadow:var(--mq-shadow);
    font:13px/1.45 var(--mq-font);color-scheme:var(--mq-scheme);overflow:hidden;-webkit-font-smoothing:antialiased}
  #mdqt-panel.open{display:flex;animation:mqPanelIn .16s ease-out}
  @keyframes mqPanelIn{from{opacity:0;transform:translateY(6px) scale(.995)}to{opacity:1;transform:none}}
  #mdqt-panel *{box-sizing:border-box}
  #mdqt-panel ::selection{background:var(--mq-accent-soft2)}
  #mdqt-panel *{scrollbar-width:thin;scrollbar-color:var(--mq-border2) transparent}
  #mdqt-panel ::-webkit-scrollbar{width:10px;height:10px}
  #mdqt-panel ::-webkit-scrollbar-thumb{background:var(--mq-border2);border-radius:10px;border:2px solid var(--mq-bg)}
  #mdqt-panel ::-webkit-scrollbar-track{background:transparent}

  /* ---------- Kopfzeile mit Reitern ---------- */
  #mdqt-panel .hdr{display:flex;align-items:center;gap:2px;padding:5px 6px 5px 12px;background:var(--mq-hdr);color:var(--mq-hdr-fg);
    border-bottom:1px solid var(--mq-border);flex:none;min-height:44px}
  #mdqt-panel .hdr .tabs{display:flex;align-items:center;gap:2px;min-width:0;overflow-x:auto;overflow-y:hidden;scrollbar-width:none}
  #mdqt-panel .hdr .tabs::-webkit-scrollbar{display:none}
  #mdqt-panel .hdr .brand{display:inline-flex;align-items:center;gap:8px;font-weight:700;font-size:14px;color:var(--mq-fg);margin-right:8px;white-space:nowrap;user-select:none}
  #mdqt-panel .hdr .brand i{display:inline-grid;place-items:center;width:24px;height:24px;border-radius:7px;font-style:normal;font-size:13px;
    background:linear-gradient(135deg,#14b8a6,#0f766e);color:#fff;box-shadow:0 2px 6px -1px rgba(13,148,136,.5)}
  #mdqt-panel .hdr button.tab{display:inline-flex;align-items:center;gap:6px;background:none;border:none;color:var(--mq-hdr-fg);padding:6px 10px;border-radius:var(--mq-r);
    cursor:pointer;font:600 13px/1 var(--mq-font);white-space:nowrap;transition:background .12s,color .12s}
  #mdqt-panel .hdr button.tab:hover{background:var(--mq-soft2);color:var(--mq-fg)}
  #mdqt-panel .hdr button.tab.active{background:var(--mq-accent-soft);color:var(--mq-accent-fg)}
  #mdqt-panel .hdr .sp{flex:1;min-width:8px}
  #mdqt-panel .hdr .ic,#mdqt-panel .hdr .x{display:inline-grid;place-items:center;width:30px;height:30px;padding:0;background:none;border:none;border-radius:var(--mq-r);
    color:var(--mq-hdr-fg);font-size:15px;cursor:pointer;flex:none;text-decoration:none;transition:background .12s,color .12s}
  #mdqt-panel .hdr .x{font-size:20px}
  #mdqt-panel .hdr .ic:hover,#mdqt-panel .hdr .x:hover{background:var(--mq-soft2);color:var(--mq-fg)}
  #mdqt-panel .hdr .x:hover{background:#fee2e2;color:var(--mq-danger)}
  #mdqt-panel.dark .hdr .x:hover{background:#3b1d1d;color:#fca5a5}

  /* ---------- Inhalt ---------- */
  #mdqt-panel .body{flex:1;overflow:auto;padding:12px 14px;background:var(--mq-bg)}
  #mdqt-panel section{display:none}#mdqt-panel section.active{display:block;animation:mqFade .12s ease-out}
  @keyframes mqFade{from{opacity:.4}to{opacity:1}}
  #mdqt-panel h3{font-size:14px;font-weight:700;letter-spacing:-.005em;color:var(--mq-fg)}
  #mdqt-panel details.set{margin-top:6px;padding:0;box-shadow:none}
  #mdqt-panel details.set:first-child{margin-top:0}
  #mdqt-panel details.set>summary{margin:0;padding:9px 12px;color:var(--mq-fg);font-size:13px;list-style:none;display:flex;align-items:center;gap:8px;border-radius:var(--mq-r)}
  #mdqt-panel details.set>summary::-webkit-details-marker{display:none}
  #mdqt-panel details.set>summary::before{content:'▸';color:var(--mq-muted);font-size:11px;width:10px;transition:transform .12s}
  #mdqt-panel details.set[open]>summary::before{transform:rotate(90deg)}
  #mdqt-panel details.set>summary:hover{background:var(--mq-soft)}
  #mdqt-panel details.set[open]{padding:0 12px 10px}
  #mdqt-panel details.set[open]>summary{margin:0 -12px 4px;border-bottom:1px solid var(--mq-line);border-radius:var(--mq-r) var(--mq-r) 0 0}
  #mdqt-panel h4{margin:12px 0 4px;font-size:13px}
  #mdqt-panel label.l{display:block;margin:7px 0 3px;color:var(--mq-muted2);font-size:12px;font-weight:600}
  #mdqt-panel label.l .hint{font-weight:400}

  /* ---------- Eingabefelder ---------- */
  #mdqt-panel input[type=text],#mdqt-panel input[type=password],#mdqt-panel input[type=date],#mdqt-panel input[type=time],#mdqt-panel input[type=number],#mdqt-panel select,#mdqt-panel textarea,#mdqt-panel .rte{
    width:100%;border:1px solid var(--mq-border2);border-radius:var(--mq-r);padding:4px 8px;font:13px/1.4 var(--mq-font);background:var(--mq-input) !important;color:var(--mq-fg) !important;
    min-height:30px;transition:border-color .12s,box-shadow .12s}
  #mdqt-panel input:hover:not(:disabled),#mdqt-panel select:hover:not(:disabled),#mdqt-panel textarea:hover{border-color:var(--mq-muted)}
  #mdqt-panel input[type=text]:focus,#mdqt-panel input[type=password]:focus,#mdqt-panel input[type=date]:focus,#mdqt-panel input[type=time]:focus,#mdqt-panel input[type=number]:focus,#mdqt-panel select:focus,#mdqt-panel textarea:focus,#mdqt-panel .rte:focus{
    outline:none;border-color:var(--mq-accent);box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel input::placeholder,#mdqt-panel textarea::placeholder{color:var(--mq-muted);opacity:.85}
  #mdqt-panel textarea{min-height:64px;resize:vertical}
  #mdqt-panel .rte{min-height:70px;max-height:300px;overflow:auto;resize:vertical;padding:8px 10px}
  #mdqt-panel input[type=checkbox]{appearance:auto !important;-webkit-appearance:checkbox !important;width:16px;height:16px;margin:0;accent-color:var(--mq-accent);flex:none;cursor:pointer}

  /* ---------- Layout-Helfer ---------- */
  #mdqt-panel .row{display:flex;gap:8px;flex-wrap:wrap;align-items:flex-end}
  #mdqt-panel .row>.c{flex:1;min-width:120px}
  #mdqt-panel .row>.c.s{flex:0 0 110px;min-width:0}
  #mdqt-panel .chk{display:inline-flex;gap:6px;align-items:center;margin:6px 12px 0 0;cursor:pointer;user-select:none}

  /* ---------- Chips (Filter, Status, Vorlagen) ---------- */
  #mdqt-panel .chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:4px}
  #mdqt-panel .chip{display:inline-flex;align-items:center;border:1px solid var(--mq-border2);color:var(--mq-muted2);background:var(--mq-bg);border-radius:999px;
    padding:2px 10px;cursor:pointer;font:500 12px/1.5 var(--mq-font);transition:background .12s,border-color .12s,color .12s}
  #mdqt-panel .chip:hover{border-color:var(--mq-accent);color:var(--mq-accent-fg);background:var(--mq-accent-soft)}
  #mdqt-panel .chip.sel{background:var(--mq-accent);border-color:var(--mq-accent);color:var(--mq-on-accent)}
  #mdqt-panel .chip.sel:hover{background:var(--mq-accent-h);border-color:var(--mq-accent-h);color:var(--mq-on-accent)}
  #mdqt-panel .chip.more{border-style:dashed;font-weight:600}
  #mdqt-panel .chip .n{opacity:.7;margin-left:5px;font-size:11px}
  #mdqt-panel .chip.sel .dot{box-shadow:0 0 0 2px rgba(255,255,255,.85)}

  /* ---------- Mehrfachauswahl (Bearbeiter, Kunden, Queues) ---------- */
  #mdqt-panel .mp{position:relative;display:flex;flex-wrap:wrap;gap:4px;align-items:center;border:1px solid var(--mq-border2);border-radius:var(--mq-r);padding:2px 4px;
    background:var(--mq-input);min-height:30px;cursor:text;transition:border-color .12s,box-shadow .12s}
  #mdqt-panel .mp:focus-within{border-color:var(--mq-accent);box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel .mp .pill{background:var(--mq-accent-soft2);color:var(--mq-accent-fg);border-radius:999px;padding:2px 4px 2px 10px;font-size:12px;font-weight:600;display:inline-flex;align-items:center;gap:2px;max-width:100%}
  #mdqt-panel .mp .pill span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .mp .pill b{cursor:pointer;padding:0 5px;font-weight:700;border-radius:999px;opacity:.7}
  #mdqt-panel .mp .pill b:hover{opacity:1;background:rgba(0,0,0,.08)}
  #mdqt-panel .mp input[type=text]{border:none !important;box-shadow:none !important;flex:1;min-width:120px;min-height:24px;padding:2px !important;outline:none}
  #mdqt-panel .mp .results{position:absolute;left:0;right:0;top:calc(100% + 4px);z-index:6}

  /* ---------- Aufklappmenüs ---------- */
  #mdqt-panel .row.bar{align-items:center}
  #mdqt-panel .row.bar input[type=text]{min-height:32px}
  #mdqt-panel .row.fbar{align-items:center;margin-top:8px;gap:6px}
  #mdqt-panel .row.fbar .chk{margin:0 0 0 6px}
  #mdqt-panel .dd{position:relative;flex:none}
  #mdqt-panel .ddb .car{font-size:10px;opacity:.6;margin-left:2px}
  #mdqt-panel .ddb b{font-weight:600;color:var(--mq-muted2);max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .ddb.set{border-color:var(--mq-accent);background:var(--mq-accent-soft);color:var(--mq-accent-fg)}
  #mdqt-panel .ddb.set b{color:var(--mq-accent-fg)}
  #mdqt-panel .dd.open>.ddb{border-color:var(--mq-accent);box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel .ddm{display:none;position:absolute;top:calc(100% + 6px);left:0;z-index:30;min-width:240px;max-width:min(520px,calc(100vw - 40px));max-height:min(420px,60vh);overflow:auto;
    background:var(--mq-bg);border:1px solid var(--mq-border);border-radius:var(--mq-r-lg);box-shadow:0 16px 36px -10px rgba(15,23,42,.3),0 2px 6px rgba(15,23,42,.08);padding:8px 10px 10px}
  #mdqt-panel.dark .ddm{box-shadow:0 16px 36px -10px rgba(0,0,0,.7)}
  #mdqt-panel .dd.r>.ddm{left:auto;right:0}
  #mdqt-panel .dd.ai.inl>.ddm{left:0;right:auto}
  #mdqt-panel .dd.open>.ddm{display:block;animation:mqFade .1s ease-out}
  #mdqt-panel .ddh{font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.04em;color:var(--mq-muted);margin:2px 2px 6px}
  #mdqt-panel .ddsep{height:1px;background:var(--mq-line);margin:8px -10px}
  #mdqt-panel .chips.list{flex-direction:column;flex-wrap:nowrap;gap:1px;margin:0}
  #mdqt-panel .chips.list .chip{border:none;border-radius:var(--mq-r-sm);background:transparent;color:var(--mq-fg);padding:5px 8px;width:100%;justify-content:flex-start;text-align:left;font-size:13px}
  #mdqt-panel .chips.list .chip:hover{background:var(--mq-soft2);color:var(--mq-fg)}
  #mdqt-panel .chips.list .chip b{margin-left:auto !important;opacity:.5;padding:0 4px}
  #mdqt-panel .chips.list .chip b:hover{opacity:1;color:var(--mq-danger)}
  #mdqt-panel .chips.list.check .chip::before{content:'';flex:none;width:14px;height:14px;margin-right:8px;border:1.5px solid var(--mq-border2);border-radius:4px;
    display:inline-grid;place-items:center;font-size:10px;line-height:1;color:var(--mq-on-accent)}
  #mdqt-panel .chips.list.check .chip.sel{background:transparent;color:var(--mq-fg)}
  #mdqt-panel .chips.list.check .chip.sel:hover{background:var(--mq-soft2)}
  #mdqt-panel .chips.list.check .chip.sel::before{content:'✓';background:var(--mq-accent);border-color:var(--mq-accent)}
  #mdqt-panel .chips.list.check .chip.sel .dot{box-shadow:none}
  #mdqt-panel .ddm .chk.blk{display:flex;margin:4px 0}
  #mdqt-panel .ddm .btn.mi{display:flex;width:100%;justify-content:flex-start;border:none;box-shadow:none;background:transparent;color:var(--mq-fg);font-weight:500;font-size:13px;min-height:30px}
  #mdqt-panel .ddm .btn.mi:hover{background:var(--mq-soft2);color:var(--mq-fg)}
  #mdqt-panel .tb .ddm button.mi{display:flex;width:100%;justify-content:flex-start;border:none;background:transparent;font-size:13px;padding:5px 8px;min-height:28px}
  #mdqt-panel .tb .ddm button.mi:hover{background:var(--mq-soft2)}
  #mdqt-panel .tb .dd .ddm{padding:6px}
  #mdqt-panel .tb .dd.open>.ddb{background:var(--mq-accent-soft);border-color:var(--mq-accent)}
  #mdqt-panel .togs{display:flex;flex-wrap:wrap;align-items:center;gap:6px;margin-top:8px}
  #mdqt-panel .chk.tgl{margin:0;padding:3px 10px 3px 8px;min-height:28px;border:1px solid var(--mq-border2);border-radius:999px;background:var(--mq-btn);font-size:12px;font-weight:500;
    transition:background .12s,border-color .12s,color .12s}
  #mdqt-panel .chk.tgl input{width:14px;height:14px}
  #mdqt-panel .chk.tgl:hover{border-color:var(--mq-accent)}
  #mdqt-panel .chk.tgl:has(input:checked){background:var(--mq-accent-soft);border-color:var(--mq-accent);color:var(--mq-accent-fg)}
  #mdqt-panel .tgrp{display:inline-flex;align-items:center}
  #mdqt-panel .tgrp .abr{display:inline-flex;align-items:center;gap:4px;margin-left:-1px}
  #mdqt-panel .tgrp .abr input{width:84px;min-height:28px;border-radius:0 999px 999px 0 !important;padding:2px 10px !important;font-size:12px}
  #mdqt-panel .tgrp:has(.abr:not([style*="none"])) .chk.tgl{border-radius:999px 0 0 999px}
  #mdqt-panel tr.ghead{cursor:pointer;user-select:none}
  #mdqt-panel tr.ghead:hover td{background:var(--mq-accent-soft)}
  #mdqt-panel tr.ghead .gtog{display:inline-block;width:14px;color:var(--mq-muted);font-size:11px}
  #mdqt-panel tr.ghead .gcnt{font-weight:500;font-size:12px;color:var(--mq-muted);margin-left:8px}
  #mdqt-panel .tag.topic{--tc:#0d9488;background:color-mix(in srgb,var(--tc) 15%,transparent);color:color-mix(in srgb,var(--tc) 75%,#000);margin-left:4px;font-weight:600}
  #mdqt-panel.dark .tag.topic{background:color-mix(in srgb,var(--tc) 22%,transparent);color:color-mix(in srgb,var(--tc) 60%,#fff)}
  #mdqt-panel .topic-row input[type=color]{width:34px;height:30px;padding:2px;border:1px solid var(--mq-border2);border-radius:var(--mq-r);background:var(--mq-input);cursor:pointer;flex:none}
  #mdqt-panel .topic-row input.ticon{width:44px !important;flex:none;text-align:center}
  #mdqt-panel .topic-row .tprev{flex:none;min-width:90px}
  #mdqt-panel .topic-row .tprev .tag{margin-left:0}
  #mdqt-panel .topic-row{margin-top:6px;align-items:center;gap:6px}
  #mdqt-panel .favbar{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:-2px 0 10px;padding-bottom:10px;border-bottom:1px solid var(--mq-line)}
  #mdqt-panel .favbar::before{content:'★';color:var(--mq-amber);font-size:14px;margin-right:2px}
  #mdqt-panel .fchip{border:1px solid var(--mq-border2);background:var(--mq-btn);color:var(--mq-fg);border-radius:999px;padding:4px 12px;font:600 12px/1.3 var(--mq-font);cursor:pointer;
    transition:background .12s,border-color .12s,color .12s}
  #mdqt-panel .fchip:hover{border-color:var(--mq-accent);color:var(--mq-accent-fg);background:var(--mq-accent-soft)}
  #mdqt-panel .fchip.on{background:var(--mq-accent);border-color:var(--mq-accent);color:var(--mq-on-accent)}
  #mdqt-panel .fchip:focus-visible{outline:none;box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel .chips.list .chip .star{font-style:normal;color:var(--mq-muted);margin-right:8px;padding:0 2px;border-radius:4px;font-size:14px}
  #mdqt-panel .chips.list .chip .star:hover{color:var(--mq-amber);background:var(--mq-soft2)}
  #mdqt-panel .chips.list .chip .star.on{color:var(--mq-amber)}
  #mdqt-panel .mic{border:1px solid transparent;background:transparent;border-radius:var(--mq-r-sm);cursor:pointer;font-size:13px;line-height:1;padding:3px 7px;min-height:24px}
  #mdqt-panel .tb .mic{margin-left:auto}
  #mdqt-panel .mic:hover:not(:disabled){background:var(--mq-btn);border-color:var(--mq-border2)}
  #mdqt-panel .mic:disabled{opacity:.35;cursor:not-allowed}
  #mdqt-panel .mic.on{background:#fee2e2;border-color:#ef4444;animation:mqRec 1.2s ease-in-out infinite}
  #mdqt-panel.dark .mic.on{background:#3b1d1d}
  @keyframes mqRec{0%,100%{box-shadow:0 0 0 0 rgba(239,68,68,.45)}50%{box-shadow:0 0 0 5px rgba(239,68,68,0)}}
  #mdqt-panel label.lmic{display:flex;align-items:center;gap:6px}
  #mdqt-panel .mic.inl{padding:1px 6px;min-height:22px;font-size:12px}
  #mdqt-panel.nomic .mic{display:none}
  #mdqt-panel .dd.ai .aib{border:1px solid transparent;background:transparent;border-radius:var(--mq-r-sm);cursor:pointer;font-size:13px;padding:3px 6px;min-height:24px;color:var(--mq-fg)}
  #mdqt-panel .aibusy{opacity:.55;cursor:progress !important;animation:mdqtAiPulse 1.2s ease-in-out infinite}
  @keyframes mdqtAiPulse{50%{opacity:.35}}
  #mdqt-panel .gembox.off{display:none}
  #mdqt-panel .dd.ai .aib:hover{background:var(--mq-btn);border-color:var(--mq-border2)}
  #mdqt-panel .dd.ai.inl .aib{padding:1px 5px;min-height:22px;font-size:12px}
  #mdqt-panel .dd.ai .ddm button.mi{display:flex;width:100%;justify-content:flex-start;border:none;background:transparent;font:500 13px/1.3 var(--mq-font);color:var(--mq-fg);padding:6px 8px;border-radius:var(--mq-r-sm);cursor:pointer}
  #mdqt-panel .dd.ai .ddm button.mi:hover{background:var(--mq-soft2)}
  #mdqt-panel label.lmic .dd.ai .ddm{font-weight:400;text-transform:none}
  #mdqt-panel .dictbar.aibar{border-color:#a5b4fc;border-radius:var(--mq-r-lg);max-width:min(720px,calc(100% - 32px))}
  #mdqt-panel .dictbar.aibar .im{white-space:normal;font-style:normal;font-size:12px;color:var(--mq-muted2);line-height:1.35}
  #mdqt-panel .ai-row{margin-top:8px;padding:8px;border:1px solid var(--mq-line);border-radius:var(--mq-r);display:flex;flex-direction:column;gap:6px}
  #mdqt-panel .ai-row textarea{min-height:48px}
  #mdqt-panel .dd.ai .ddm button.mi .code{margin-left:auto;padding-left:12px;font:600 11px/1.6 ui-monospace,Consolas,monospace;color:var(--mq-muted)}
  #mdqt-panel .aipaste{position:absolute;left:50%;top:40%;transform:translate(-50%,-50%);z-index:61;width:min(420px,calc(100% - 32px));background:var(--mq-bg);border:1px solid var(--mq-border);
    border-radius:var(--mq-r-lg);box-shadow:var(--mq-shadow);padding:14px;display:flex;flex-direction:column;gap:8px}
  #mdqt-panel .aipaste .dt{font-weight:700;font-size:14px}
  #mdqt-panel .aipaste .aitarget{min-height:70px;border:2px dashed var(--mq-accent);border-radius:var(--mq-r);padding:8px;outline:none}
  #mdqt-panel .dictbar{position:absolute;left:50%;bottom:18px;transform:translateX(-50%);z-index:59;display:none;align-items:center;gap:10px;max-width:min(640px,calc(100% - 32px));
    padding:7px 8px 7px 14px;border-radius:999px;background:var(--mq-bg);border:1px solid #fca5a5;box-shadow:0 12px 28px -8px rgba(0,0,0,.35);font-size:13px}
  #mdqt-panel .dictbar.show{display:flex}
  #mdqt-panel .dictbar .rec{width:10px;height:10px;border-radius:50%;background:#ef4444;flex:none;animation:mqBlink 1s ease-in-out infinite}
  @keyframes mqBlink{50%{opacity:.25}}
  #mdqt-panel .dictbar .dt{font-weight:600;white-space:nowrap}
  #mdqt-panel .dictbar .im{color:var(--mq-muted);font-style:italic;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0;flex:1}
  #mdqt-panel .wk{display:flex}
  #mdqt-panel .wk .btn{border-radius:0;margin-left:-1px;box-shadow:none;padding:5px 10px}
  #mdqt-panel .wk .btn:first-child{border-radius:var(--mq-r) 0 0 var(--mq-r);margin-left:0;font-size:16px;line-height:1}
  #mdqt-panel .wk .btn:last-child{border-radius:0 var(--mq-r) var(--mq-r) 0;font-size:16px;line-height:1}
  #mdqt-panel .inpdd{display:flex}
  #mdqt-panel .inpdd>input{border-top-right-radius:0 !important;border-bottom-right-radius:0 !important;min-width:0}
  #mdqt-panel .inpdd .stp{border-radius:0;margin-left:-1px;min-height:30px;min-width:30px;padding:0 8px;box-shadow:none;font-weight:700;font-size:15px;line-height:1}
  #mdqt-panel .inpdd .ddb{border-top-left-radius:0;border-bottom-left-radius:0;margin-left:-1px;min-height:30px;padding:0 9px;box-shadow:none}
  #mdqt-panel .chips.list .chip.mi{font-variant-numeric:tabular-nums}

  /* ---------- Knöpfe ---------- */
  #mdqt-panel .btn{display:inline-flex;align-items:center;justify-content:center;gap:5px;padding:5px 12px;min-height:30px;border:1px solid transparent;border-radius:var(--mq-r);
    background:var(--mq-accent);color:var(--mq-on-accent);font:600 13px/1.2 var(--mq-font);cursor:pointer;white-space:nowrap;
    box-shadow:var(--mq-shadow-sm);transition:background .12s,border-color .12s,box-shadow .12s,transform .06s}
  #mdqt-panel .btn:hover:not(:disabled){background:var(--mq-accent-h)}
  #mdqt-panel .btn:active:not(:disabled){transform:translateY(1px)}
  #mdqt-panel .btn:focus-visible,#mdqt-panel .chip:focus-visible,#mdqt-panel .hdr button:focus-visible,#mdqt-panel .tb button:focus-visible,#mdqt-panel .btabs button:focus-visible{
    outline:none;box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel .btn.sec{background:var(--mq-btn);color:var(--mq-fg);border-color:var(--mq-border2)}
  #mdqt-panel .btn.sec:hover:not(:disabled){background:var(--mq-accent-soft);border-color:var(--mq-accent);color:var(--mq-accent-fg)}
  #mdqt-panel .btn.warn{background:var(--mq-danger);color:#fff}
  #mdqt-panel .btn.warn:hover:not(:disabled){background:var(--mq-danger-h)}
  #mdqt-panel .btn.sm{padding:2px 9px;min-height:26px;font-size:12px;border-radius:var(--mq-r-sm)}
  #mdqt-panel .btn:disabled{opacity:.5;cursor:default;box-shadow:none}
  #mdqt-panel a.btn{text-decoration:none}

  /* ---------- Meldungen ---------- */
  #mdqt-panel .msg{margin:8px 0;font-size:12px;white-space:pre-wrap}
  #mdqt-panel .msg:empty{display:none}
  #mdqt-panel .msg.err{color:var(--mq-danger)}#mdqt-panel .msg.ok{color:var(--mq-ok)}
  #mdqt-panel.dark .msg.err{color:#fca5a5}#mdqt-panel.dark .msg.ok{color:#86efac}
  #mdqt-panel .toasts{position:absolute;left:50%;bottom:20px;transform:translateX(-50%);z-index:60;display:flex;flex-direction:column;align-items:center;gap:8px;
    width:max-content;max-width:min(560px,calc(100% - 32px));pointer-events:none}
  #mdqt-panel .toast{pointer-events:auto;display:flex;align-items:flex-start;gap:12px;padding:10px 14px;border-radius:10px;font-size:13px;line-height:1.4;
    white-space:pre-wrap;color:#fff;background:#b91c1c;box-shadow:0 12px 28px -8px rgba(0,0,0,.45);cursor:pointer;animation:mqToastIn .18s ease-out}
  #mdqt-panel .toast.warn{background:#c2410c}
  #mdqt-panel .toast.ok{background:#15803d}
  #mdqt-panel .toast b{font-size:16px;line-height:1;opacity:.8}
  @keyframes mqToastIn{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
  #mdqt-panel .hint{color:var(--mq-muted);font-size:12px}
  #mdqt-panel .warnbox{background:var(--mq-warn-bg);border:1px solid var(--mq-warn-bd);border-left:4px solid var(--mq-amber);border-radius:var(--mq-r);padding:8px 12px;margin-top:8px;font-size:12px}

  /* ---------- Tabellen ---------- */
  #mdqt-panel table{width:100%;border-collapse:separate;border-spacing:0;margin-top:8px;color:var(--mq-fg);font-size:inherit}
  #mdqt-panel th{text-align:left;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.04em;color:var(--mq-muted);
    border-bottom:1px solid var(--mq-border);padding:6px 8px;cursor:pointer;white-space:nowrap;position:sticky;top:-12px;background:var(--mq-bg);z-index:1}
  #mdqt-panel th:hover{color:var(--mq-fg)}
  #mdqt-panel td{border-bottom:1px solid var(--mq-line);padding:5px 8px;vertical-align:top}
  #mdqt-panel tr.r td{transition:background .08s}
  #mdqt-panel tr.r:hover td{background:var(--mq-hover);cursor:pointer}
  #mdqt-panel td.n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
  #mdqt-panel .dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px;vertical-align:middle;flex:none}
  #mdqt-panel .flag{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px;vertical-align:middle}
  #mdqt-panel tr.ghead td{background:var(--mq-soft2);font-weight:700;padding-top:9px;border-bottom-color:var(--mq-border)}
  #mdqt-panel tr.dgh{cursor:default}
  #mdqt-panel td.qcc{width:1%;white-space:nowrap;text-align:right;padding-top:3px;padding-bottom:3px}
  #mdqt-panel td.qcc .btn{min-height:24px;padding:0 9px;font-size:12px}
  #mdqt-panel tr.qcdone td{opacity:.55}
  #mdqt-panel tr.qcdone td.qcc{opacity:1}
  #mdqt-panel .remk{display:inline-block;margin-left:6px;padding:0 6px;border-radius:999px;font-size:11px;font-weight:600;line-height:17px;white-space:nowrap;vertical-align:1px;
    background:var(--mq-accent-soft);color:var(--mq-accent-fg);cursor:help}
  #mdqt-panel .remk.due{background:var(--mq-warn-bg);color:var(--mq-warn);box-shadow:inset 0 0 0 1px var(--mq-warn-bd)}
  #mdqt-panel tr.dgh .dghi{display:flex;align-items:center;gap:8px;justify-content:space-between}
  #mdqt-panel tr.dgh select.dgsort{width:auto;min-height:0;height:24px;padding:0 22px 0 8px;font-size:12px;font-weight:500;color:var(--mq-muted2);background-color:transparent;border-color:transparent;box-shadow:none;cursor:pointer}
  #mdqt-panel tr.dgh select.dgsort:hover,#mdqt-panel tr.dgh select.dgsort:focus{border-color:var(--mq-border2);background-color:var(--mq-input)}
  #mdqt-panel tr.gsum td{color:var(--mq-muted);border-bottom:1px solid var(--mq-border2);font-size:12px}
  #mdqt-panel tr.tsum td{border-top:2px solid var(--mq-border2);font-weight:600}
  #mdqt-panel tr.r td.l{padding:0}
  #mdqt-panel a.rl{display:block;padding:5px 8px;color:inherit;text-decoration:none;min-height:1em}

  /* ---------- Karten (Kommentare, Anhänge, Abschnitte) ---------- */
  #mdqt-panel .card{border:1px solid var(--mq-border);border-radius:var(--mq-r);padding:8px 12px;margin-top:8px;background:var(--mq-bg);box-shadow:var(--mq-shadow-sm)}
  #mdqt-panel .card.edit{border-color:var(--mq-accent);background:var(--mq-edit);box-shadow:0 0 0 3px var(--mq-ring)}
  #mdqt-panel .card .meta{display:flex;gap:10px;flex-wrap:wrap;font-size:12px;color:var(--mq-muted2);align-items:center}
  #mdqt-panel .card .meta b{color:var(--mq-fg)}
  #mdqt-panel .card .txt{margin-top:6px;overflow-x:auto;contain:content}
  #mdqt-panel .card .txt p,#mdqt-panel .tile .txt p,#mdqt-panel .rte p{margin:2px 0}
  #mdqt-panel .tile>.txt{overflow-x:auto;contain:content}
  #mdqt-panel .dtools{display:flex;align-items:center;gap:4px;margin:2px 0 6px;flex-wrap:wrap}
  #mdqt-panel .dtools .btn{min-height:24px;padding:1px 8px;font-variant-numeric:tabular-nums}
  #mdqt-panel .dtools .btn.on{background:var(--mq-accent-soft);border-color:var(--mq-accent);color:var(--mq-accent-fg)}
  #mdqt-panel .dtools [data-ref=dFix]{color:var(--mq-warn)}
  #mdqt-panel .txt.inv{filter:invert(1) hue-rotate(180deg)}
  #mdqt-panel .txt.inv img,#mdqt-panel .txt.inv video{filter:invert(1) hue-rotate(180deg)}
  #mdqt-panel .tile>.txt.rsz{overflow:auto;resize:vertical;max-height:340px;min-height:60px;padding:6px 8px;border:1px solid var(--mq-line);border-radius:var(--mq-r)}
  #mdqt-panel .grip{cursor:grab;user-select:none;opacity:.6;font-size:14px;line-height:1;padding:0 2px;margin-right:-4px;align-self:center}
  #mdqt-panel .grip:hover{opacity:1}
  #mdqt-panel .grip:active{cursor:grabbing}
  #mdqt-panel .toasts.moved{align-items:flex-start}
  #mdqt-panel .card .txt ul,#mdqt-panel .card .txt ol,#mdqt-panel .tile .txt ul,#mdqt-panel .tile .txt ol,#mdqt-panel .rte ul,#mdqt-panel .rte ol{margin:2px 0;padding-left:26px}
  #mdqt-panel .card .txt li,#mdqt-panel .rte li{margin:1px 0}
  #mdqt-panel .card .meta[data-ref=cHead]{cursor:pointer}
  #mdqt-panel .card .tog::before{content:'▾';color:var(--mq-accent);font-size:11px}
  #mdqt-panel .card.collapsed .tog::before{content:'▸'}
  #mdqt-panel .card .prev{display:none;color:var(--mq-muted);font-style:italic;flex:1 1 0;min-width:0;max-width:520px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;padding-right:4px}
  #mdqt-panel .card.collapsed .prev{display:block}
  #mdqt-panel .card.collapsed .txt,#mdqt-panel .card.collapsed .mailinfo{display:none !important}
  #mdqt-panel details summary{cursor:pointer;color:var(--mq-accent-fg);font-weight:600;margin-top:4px;padding:2px 0;list-style-position:inside}
  #mdqt-panel details summary:hover{color:var(--mq-accent)}
  #mdqt-panel details[open]>summary{margin-bottom:6px}


  /* ---------- Layout: Kacheln frei anordnen ---------- */
  #mdqt-panel .lt-hidden{display:none !important}
  #mdqt-panel .lgrid{display:grid;grid-template-columns:repeat(var(--lt-cols),minmax(0,1fr));grid-auto-rows:minmax(var(--lt-rowh),auto);gap:var(--lt-gap);align-items:start;position:relative}
  #mdqt-panel .tview .lgrid{margin-top:12px}
  #mdqt-panel .lgrid>.lt{margin:0 !important;min-width:0;box-sizing:border-box;position:relative;top:auto !important;max-height:none !important}
  #mdqt-panel .lgrid>.lt.lt-fixed{overflow:auto}
  #mdqt-panel .lgrid>.ltw{border:1px solid var(--mq-border);border-radius:var(--mq-r-lg);background:var(--mq-bg);padding:12px 14px;box-shadow:var(--mq-shadow-sm)}
  #mdqt-panel .lgrid.ltedit{padding-bottom:180px;
    background-image:linear-gradient(to bottom,transparent var(--lt-rowh),var(--mq-bg) var(--lt-rowh)),linear-gradient(to right,var(--mq-accent-soft) var(--lt-cw),transparent var(--lt-cw));
    background-size:100% calc(var(--lt-rowh) + var(--lt-gap)),calc(var(--lt-cw) + var(--lt-gap)) 100%}
  #mdqt-panel .lgrid.ltedit>.lt{overflow:hidden}
  #mdqt-panel .lto{z-index:6;align-self:stretch;min-height:100%;border:2px dashed var(--mq-accent);border-radius:var(--mq-r-lg);background:color-mix(in srgb,var(--mq-accent) 7%,transparent);position:relative;box-sizing:border-box}
  #mdqt-panel .ltoh{display:flex;align-items:center;gap:6px;padding:5px 8px;background:var(--mq-accent);color:var(--mq-on-accent);border-radius:9px 9px 0 0;cursor:grab;font:600 12px/1.3 var(--mq-font);user-select:none;touch-action:none;flex-wrap:wrap}
  #mdqt-panel .ltoh .ltn{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}
  #mdqt-panel .ltoh .ltsz{font-weight:500;opacity:.85;font-variant-numeric:tabular-nums;white-space:nowrap}
  #mdqt-panel .ltoh button{border:none;background:rgba(255,255,255,.2);color:inherit;border-radius:4px;padding:2px 7px;cursor:pointer;font:600 11px/1.4 var(--mq-font);white-space:nowrap}
  #mdqt-panel .ltoh button:hover{background:rgba(255,255,255,.35)}
  #mdqt-panel .ltor{position:absolute;right:-2px;bottom:-2px;width:20px;height:20px;cursor:nwse-resize;touch-action:none;border-radius:0 0 var(--mq-r-lg) 0;background:linear-gradient(135deg,transparent 50%,var(--mq-accent) 50%)}
  #mdqt-panel .lgrid.ltdrag,#mdqt-panel .lgrid.ltdrag .ltoh{cursor:grabbing;user-select:none}
  #mdqt-panel .lcols{display:flex;gap:var(--lt-gap,12px);align-items:flex-start;position:relative}
  #mdqt-panel .lcol{display:flex;flex-direction:column;gap:var(--lt-gap,12px);min-width:0}
  #mdqt-panel .lcell{position:relative;min-width:0;display:flex;flex-direction:column}
  #mdqt-panel .lcell>.lt{margin:0 !important;min-width:0;box-sizing:border-box;position:relative;top:auto !important;max-height:none !important;flex:1 1 auto}
  #mdqt-panel .lcell>.lt.lt-fixed{overflow:auto;min-height:0}
  #mdqt-panel .lcols:not(.ltedit) .lcell:has(> [style*="display: none"]){display:none}
  #mdqt-panel .lcols.ltedit .lcol{min-height:160px;padding:4px;border-radius:var(--mq-r-lg);background:var(--mq-accent-soft);outline:1px dashed var(--mq-accent-soft2)}
  #mdqt-panel .lcols.ltedit .lcell{min-height:64px}
  #mdqt-panel .lcols.ltedit .lcell>.lt{overflow:hidden}
  #mdqt-panel .lcell>.lto{position:absolute;inset:0;min-height:0}
  #mdqt-panel .lcell.lc-drag{opacity:.45}
  #mdqt-panel .lcell [data-ref=dList],#mdqt-panel .lgrid [data-ref=dList]{overflow-x:auto} /* breite Tabelle scrollt waagrecht statt über den Rand zu ragen */
  #mdqt-panel .lcins{height:4px;border-radius:2px;background:var(--mq-accent);box-shadow:0 0 0 3px var(--mq-ring);flex:none}
  #mdqt-panel .ltorh{position:absolute;left:0;right:0;bottom:-3px;height:12px;cursor:ns-resize;touch-action:none;
    background:linear-gradient(var(--mq-accent),var(--mq-accent)) center/40px 4px no-repeat}
  #mdqt-panel .lsplit{flex:0 0 10px;align-self:stretch;margin:0 calc(-5px - var(--lt-gap,12px) / 2);cursor:col-resize;touch-action:none;z-index:7;position:relative;
    background:linear-gradient(var(--mq-accent),var(--mq-accent)) center/4px 48px no-repeat}
  #mdqt-panel .lsplit:hover{background:linear-gradient(var(--mq-accent),var(--mq-accent)) center/4px 100% no-repeat}
  #mdqt-panel .lcols.ltdrag,#mdqt-panel .lcols.ltdrag *{cursor:grabbing !important;user-select:none}
  #mdqt-panel .ltbar{position:sticky;top:-12px;z-index:20;display:flex;flex-wrap:wrap;align-items:center;gap:8px 12px;padding:8px 12px;margin:0 0 10px;background:var(--mq-accent-soft);border:1px solid var(--mq-accent-soft2);border-radius:var(--mq-r);font-size:13px}
  #mdqt-panel .ltbar label{display:inline-flex;align-items:center;gap:6px;white-space:nowrap}
  #mdqt-panel .ltbar select{width:auto !important;min-height:28px;padding-top:2px !important;padding-bottom:2px !important}
  #mdqt-panel .hdr .ic.on{background:var(--mq-accent-soft);color:var(--mq-accent-fg)}
  @container wb (max-width:700px){
    #mdqt-panel .lgrid{display:flex;flex-direction:column}
    #mdqt-panel .lgrid>.lt{height:auto !important;min-height:0 !important}
    #mdqt-panel .lgrid .lto{display:none}
    #mdqt-panel .lcols{flex-direction:column;align-items:stretch}
    #mdqt-panel .lcol{flex:none !important;height:auto !important}
    #mdqt-panel .lcell{height:auto !important;flex:none !important}
    #mdqt-panel .lcell>.lt{height:auto !important}
    #mdqt-panel .lsplit,#mdqt-panel .lcell>.lto{display:none}
  }
  /* ---------- Ticket-Kopf ---------- */
  #mdqt-panel .body{container:wb / inline-size}
  #mdqt-panel .thero{padding:10px 12px;border:1px solid var(--mq-border);border-radius:var(--mq-r-lg);background:var(--mq-soft)}
  #mdqt-panel .thero .hrow1{display:flex;gap:8px;align-items:center}
  #mdqt-panel .thero .sid{font-size:19px;font-weight:700;letter-spacing:-.01em;color:var(--mq-accent-fg);white-space:nowrap;font-variant-numeric:tabular-nums}
  #mdqt-panel .thero .hrow1 input{font-weight:600;font-size:15px;min-height:36px}
  #mdqt-panel .tgrid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin-top:12px;align-items:start}
  #mdqt-panel .tcol{display:flex;flex-direction:column;gap:12px;min-width:0}
  @container wb (max-width:760px){
    #mdqt-panel .tgrid{display:flex;flex-direction:column}
    #mdqt-panel .tcol{display:contents}
    #mdqt-panel .t-data{order:1}#mdqt-panel .t-over{order:2}#mdqt-panel .t-desc{order:3}#mdqt-panel .t-att{order:4}
  }
  #mdqt-panel .tile{border:1px solid var(--mq-border);border-radius:var(--mq-r-lg);background:var(--mq-bg);padding:12px 14px;box-shadow:var(--mq-shadow-sm);min-width:0}
  #mdqt-panel .tile.tfull{margin-top:12px}
  #mdqt-panel [data-ref=hExtra]>.card{margin-top:12px;border-radius:var(--mq-r-lg);padding:12px 14px}
  #mdqt-panel [data-ref=hExtra]>.card>b:first-child{display:block;font-size:15px;margin:0 -14px 10px;padding:0 14px 10px;border-bottom:1px solid var(--mq-line)}
  #mdqt-panel .tth,#mdqt-panel details.tile>summary{display:flex;align-items:center;gap:8px;font-size:15px;font-weight:700;letter-spacing:-.005em;color:var(--mq-fg);
    margin:0 -14px 10px;padding:0 14px 10px;border-bottom:1px solid var(--mq-line);list-style:none}
  #mdqt-panel details.tile>summary{cursor:pointer;user-select:none}
  #mdqt-panel details.tile>summary::-webkit-details-marker{display:none}
  #mdqt-panel details.tile>summary::after{content:'▾';margin-left:auto;color:var(--mq-muted);font-size:12px;font-weight:400}
  #mdqt-panel details.tile:not([open])>summary{border-bottom:none;margin-bottom:0;padding-bottom:0}
  #mdqt-panel details.tile:not([open])>summary::after{content:'▸'}
  #mdqt-panel details.tile>summary:hover{color:var(--mq-accent-fg)}
  #mdqt-panel .cnt{display:inline-block;min-width:20px;padding:0 7px;border-radius:999px;background:var(--mq-tag);color:var(--mq-muted2);font-size:12px;font-weight:600;line-height:20px;text-align:center}
  #mdqt-panel .fgrid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 10px}
  #mdqt-panel .fgrid label.l{margin-top:4px}
  #mdqt-panel .fgrid .wide{grid-column:1/-1}
  #mdqt-panel .tfoot{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin-top:10px}
  #mdqt-panel .stats{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}
  #mdqt-panel .st{background:var(--mq-soft);border-radius:var(--mq-r);padding:7px 10px;min-width:0}
  #mdqt-panel .st span{display:block;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.04em;color:var(--mq-muted)}
  #mdqt-panel .st b{display:block;font-size:14px;overflow-wrap:anywhere}
  #mdqt-panel .st b i{font-style:normal}
  #mdqt-panel .st.wide{grid-column:1/-1}
  #mdqt-panel .tcom .btabs{margin:-2px -14px 4px;padding:0 10px;border-bottom:1px solid var(--mq-line)}
  #mdqt-panel .tcom .btabs button[data-b]{font-size:15px;font-weight:700;padding:4px 8px 10px}
  #mdqt-panel .tcom>div>.card:first-child{margin-top:6px}
  #mdqt-panel .doc .nm{flex:1;word-break:break-all}
  #mdqt-panel .contact{margin-top:10px;display:flex;flex-direction:column;gap:4px}
  #mdqt-panel .crow{display:flex;align-items:center;gap:6px;padding:4px 0;border-bottom:1px solid var(--mq-line);min-width:0}
  #mdqt-panel .crow:last-of-type{border-bottom:none}
  #mdqt-panel .crow .cl{flex:0 0 34%;max-width:170px;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.03em;color:var(--mq-muted);line-height:1.3}
  #mdqt-panel .crow .btn.cp{opacity:0;transition:opacity .1s}
  #mdqt-panel .crow:hover .btn.cp,#mdqt-panel .crow .btn.cp:focus-visible{opacity:1}
  #mdqt-panel .crow .cv{flex:1;min-width:0;overflow-wrap:anywhere;font-weight:600}
  #mdqt-panel .crow a.cv.ph{text-decoration:none;font-variant-numeric:tabular-nums}
  #mdqt-panel .crow a.cv.ph:hover{text-decoration:underline}
  #mdqt-panel .crow .btn.sm{flex:none}
  #mdqt-panel .crow a.btn{color:var(--mq-on-accent)}
  #mdqt-panel .cfields{margin-top:6px}
  #mdqt-panel .cfields summary{font-weight:500;font-size:12px;color:var(--mq-muted2)}
  #mdqt-panel .cflist{display:flex;flex-direction:column;gap:2px;margin-top:4px;max-height:220px;overflow:auto}
  #mdqt-panel .cflist .chk{margin:2px 0;font-size:12px}
  #mdqt-panel .cflist .chk i{color:var(--mq-muted);font-style:normal;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .remm{width:400px}
  #mdqt-panel .dgrid{display:grid;grid-template-columns:minmax(0,1fr) 310px;gap:12px;align-items:start}
  #mdqt-panel .dleft{display:flex;flex-direction:column;gap:12px;min-width:0}
  #mdqt-panel .drem{border-color:var(--mq-amber);box-shadow:0 0 0 3px color-mix(in srgb,var(--mq-amber) 18%,transparent)}
  #mdqt-panel .rmrow{display:flex;align-items:center;gap:8px;padding:6px 4px;border-bottom:1px solid var(--mq-line);font-size:13px;min-width:0;flex-wrap:wrap}
  #mdqt-panel .rmrow:last-child{border-bottom:none}
  #mdqt-panel .rmrow.due{background:var(--mq-unread);border-radius:var(--mq-r-sm)}
  #mdqt-panel .rmrow .rmt{display:flex;flex-direction:column;line-height:1.15;min-width:84px;font-size:12px}
  #mdqt-panel .rmrow .rmt b{font-size:14px;font-variant-numeric:tabular-nums}
  #mdqt-panel .rmrow .rmt span{color:var(--mq-muted)}
  #mdqt-panel .rmrow.late .rmt span{color:var(--mq-danger);font-weight:600}
  #mdqt-panel .rmrow .ul{min-width:0;max-width:50%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--mq-fg);text-decoration:none;cursor:pointer;font-weight:600}
  #mdqt-panel .rmrow .ul b{color:var(--mq-accent-fg)}
  #mdqt-panel .rmrow .rmn{color:var(--mq-muted2);font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
  #mdqt-panel .rmplan{margin-top:6px}
  #mdqt-panel .rmplan summary{font-weight:500;font-size:12px;color:var(--mq-muted2)}
  #mdqt-panel details.dupd>summary .btn{font-weight:600}
  #mdqt-panel .ufilt{display:flex;align-items:center;gap:10px;margin:0 0 4px;flex-wrap:wrap}
  #mdqt-panel .urow .umore{font-size:11px;font-weight:600;color:var(--mq-muted2);background:var(--mq-tag);border-radius:999px;padding:0 6px;cursor:help;white-space:nowrap}
  #mdqt-panel .ulist{display:flex;flex-direction:column;max-height:300px;overflow:auto}
  #mdqt-panel .urow{display:flex;align-items:center;gap:8px;padding:5px 4px;border-bottom:1px solid var(--mq-line);font-size:13px;min-width:0}
  #mdqt-panel .urow:last-child{border-bottom:none}
  #mdqt-panel .urow:hover{background:var(--mq-hover)}
  #mdqt-panel .urow.unread{box-shadow:inset 3px 0 0 var(--mq-amber)}
  #mdqt-panel .urow.unread .ul{font-weight:600}
  #mdqt-panel .urow .ul{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--mq-fg);text-decoration:none;cursor:pointer;font-weight:400}
  #mdqt-panel .urow .ul b{color:var(--mq-accent-fg);font-variant-numeric:tabular-nums}
  #mdqt-panel .urow .ul:hover span{text-decoration:underline}
  #mdqt-panel .urow .hint{white-space:nowrap;font-size:11px}
  #mdqt-panel .ut{flex:none;font-size:11px;font-weight:600;padding:1px 8px;border-radius:999px;background:var(--mq-tag);color:var(--mq-muted2);white-space:nowrap;min-width:92px;text-align:center}
  #mdqt-panel .ut-reply{background:#dbeafe;color:#1d4ed8}#mdqt-panel .ut-comment{background:#ede9fe;color:#6d28d9}#mdqt-panel .ut-change{background:#fef3c7;color:#b45309}
  #mdqt-panel .ut-assign{background:#dcfce7;color:#15803d}#mdqt-panel .ut-reopen{background:#fee2e2;color:#b91c1c}
  #mdqt-panel.dark .ut-reply{background:#172554;color:#93c5fd}#mdqt-panel.dark .ut-comment{background:#2e1065;color:#c4b5fd}#mdqt-panel.dark .ut-change{background:#451a03;color:#fcd34d}
  #mdqt-panel.dark .ut-assign{background:#052e16;color:#86efac}#mdqt-panel.dark .ut-reopen{background:#450a0a;color:#fca5a5}
  #mdqt-panel .urow .ux{flex:none;border:none;background:transparent;color:var(--mq-muted);cursor:pointer;border-radius:var(--mq-r-sm);padding:2px 6px;font-size:13px}
  #mdqt-panel .urow .ux:hover{background:#fee2e2;color:var(--mq-danger)}
  @container wb (max-width:900px){#mdqt-panel .dgrid{grid-template-columns:minmax(0,1fr)}#mdqt-panel .dside{order:-1}}
  #mdqt-panel .dside{position:sticky;top:-12px;max-height:calc(100vh - 140px);overflow:auto}
  #mdqt-panel .dtbl{margin-top:6px}
  #mdqt-panel .dtbl td:has(> .qshow){padding-top:3px;padding-bottom:3px}
  #mdqt-panel .qshow{display:inline-flex;align-items:center;gap:0;border:1px solid transparent;background:transparent;color:var(--mq-fg);font:13px/1.3 var(--mq-font);
    padding:2px 6px;margin:0 -6px;border-radius:var(--mq-r-sm);cursor:pointer;white-space:nowrap;text-align:left}
  #mdqt-panel .qshow .qcar{margin-left:4px;font-size:10px;color:var(--mq-muted);opacity:0;transition:opacity .1s}
  #mdqt-panel .qshow:hover,#mdqt-panel .qshow:focus-visible{border-color:var(--mq-border2);background:var(--mq-input);outline:none}
  #mdqt-panel .qshow:hover .qcar,#mdqt-panel .qshow:focus-visible .qcar{opacity:1}
  #mdqt-panel .qsel{width:auto !important;min-height:26px;padding:1px 6px !important;font-size:13px;max-width:200px}
  #mdqt-panel .qsel:disabled{opacity:.6;cursor:wait}
  #mdqt-panel .nwf{margin:-2px 0 8px}
  #mdqt-panel .nwf summary{font-weight:500;font-size:12px;color:var(--mq-muted2);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .nwlist{display:flex;flex-direction:column;gap:6px}
  #mdqt-panel .nwi{border:1px solid var(--mq-border);border-radius:var(--mq-r);padding:7px 9px;background:var(--mq-bg)}
  #mdqt-panel .nwi.fresh{border-color:var(--mq-amber);background:var(--mq-unread);box-shadow:inset 3px 0 0 var(--mq-amber)}
  #mdqt-panel .nwi .nwt{display:block;color:var(--mq-fg);text-decoration:none;font-weight:600;line-height:1.3;cursor:pointer}
  #mdqt-panel .nwi .nwt:hover .nwtt{text-decoration:underline}
  #mdqt-panel .nwi .nwid{color:var(--mq-accent-fg);font-variant-numeric:tabular-nums;white-space:nowrap}
  #mdqt-panel .nwi .nwm{display:flex;gap:8px;justify-content:space-between;font-size:12px;color:var(--mq-muted2);margin-top:2px}
  #mdqt-panel .nwi .nwm .nwc{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .dgrid.nwwide{grid-template-columns:minmax(0,1fr)}
  #mdqt-panel .dgrid.nwwide .dside{order:-1;position:static;max-height:none}
  #mdqt-panel .nwcols{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:10px;align-items:start}
  #mdqt-panel .nwcol{display:flex;flex-direction:column;gap:6px;padding:8px;border-radius:var(--mq-r);background:color-mix(in srgb,var(--qc) 7%,var(--mq-bg));border-top:3px solid var(--qc)}
  #mdqt-panel .nwch{display:flex;align-items:center;gap:6px;font-weight:700;font-size:13px;padding:0 2px 2px}
  #mdqt-panel .nwch .qn{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .qdot{width:9px;height:9px;border-radius:50%;background:var(--qc);flex:none}
  #mdqt-panel .nwi.qc{border-left:4px solid var(--qc)}
  #mdqt-panel .nwi.qc.fresh{box-shadow:none;border-color:var(--mq-amber);border-left-color:var(--qc)}
  #mdqt-panel .qtag{font-size:11px;font-weight:600;padding:0 7px;border-radius:999px;color:var(--qc);background:color-mix(in srgb,var(--qc) 14%,transparent);margin-right:2px;white-space:nowrap}
  #mdqt-panel .nwi .nwb{display:flex;align-items:center;gap:4px;margin-top:5px;font-size:12px}
  #mdqt-panel .remm .chips{margin-top:2px}
  #mdqt-panel .remm label.l{margin-top:8px}
  #mdqt-panel .doc .dinfo{flex:1;min-width:0;display:flex;flex-direction:column}
  #mdqt-panel .doc .dinfo .nm{word-break:break-all}
  #mdqt-panel .doc .dinfo .hint{font-size:11px}
  #mdqt-panel .sug{position:relative}#mdqt-panel .sug .results{position:absolute;left:0;right:0;top:calc(100% + 4px);z-index:6}
  #mdqt-panel .chg{outline:2px solid var(--mq-amber) !important;outline-offset:-1px;background:var(--mq-unread) !important}
  #mdqt-panel label.chk.chg{outline-offset:2px;border-radius:4px}

  /* ---------- Unter-Reiter (Kommentare / Verlauf) ---------- */
  #mdqt-panel .btabs{display:flex;align-items:center;gap:4px;margin-top:12px;border-bottom:1px solid var(--mq-border)}
  #mdqt-panel .btabs button[data-b]{background:none;border:none;border-bottom:2px solid transparent;margin-bottom:-1px;padding:6px 10px;cursor:pointer;
    font:600 13px/1.2 var(--mq-font);color:var(--mq-muted2);transition:color .12s,border-color .12s}
  #mdqt-panel .btabs button[data-b]:hover{color:var(--mq-fg)}
  #mdqt-panel .btabs button[data-b].on{color:var(--mq-accent-fg);border-bottom-color:var(--mq-accent)}
  #mdqt-panel .hist td{font-size:12px}#mdqt-panel .hist td.w{white-space:nowrap;color:var(--mq-muted2)}
  #mdqt-panel .hist .src{font-size:10px;padding:1px 5px;border-radius:4px;background:var(--mq-tag);color:var(--mq-muted2);margin-left:4px}
  #mdqt-panel .hist tr.chgrow td{background:var(--mq-soft)}

  /* ---------- Vorschlagslisten ---------- */
  #mdqt-panel .inl{display:inline-flex;gap:4px;align-items:center}#mdqt-panel .inl input{width:64px !important}
  #mdqt-panel .sums{font-size:12px;color:var(--mq-muted2)}
  #mdqt-panel .results{border:1px solid var(--mq-border);border-radius:var(--mq-r);max-height:220px;overflow:auto;margin-top:4px;background:var(--mq-bg);
    box-shadow:0 12px 24px -8px rgba(15,23,42,.2);padding:4px}
  #mdqt-panel .results div{padding:6px 9px;cursor:pointer;border-radius:var(--mq-r-sm)}
  #mdqt-panel .results div:hover{background:var(--mq-accent-soft);color:var(--mq-accent-fg)}

  /* ---------- Etiketten ---------- */
  #mdqt-panel .tag{display:inline-block;background:var(--mq-tag);border-radius:999px;padding:1px 8px;font-size:11px;font-weight:500;color:var(--mq-muted2)}
  #mdqt-panel .tag.abr{background:var(--mq-warn-bg);color:var(--mq-warn)}
  #mdqt-panel .tag.onsite{background:#e0f2fe;color:#0369a1}#mdqt-panel.dark .tag.onsite{background:#0c2a3d;color:#7dd3fc}
  #mdqt-panel a{color:var(--mq-link)}
  #mdqt-panel a.ic{text-decoration:none;display:inline-block}
  #mdqt-panel a.ibx{color:inherit;text-decoration:none}

  /* ---------- Fenster verschieben / Größe / Vollbild ---------- */
  #mdqt-panel .rz{position:absolute;z-index:2}
  #mdqt-panel .rz-l{left:0;top:0;bottom:0;width:6px;cursor:ew-resize}
  #mdqt-panel .rz-b{left:0;right:0;bottom:0;height:6px;cursor:ns-resize}
  #mdqt-panel .rz-bl{left:0;bottom:0;width:14px;height:14px;cursor:nesw-resize}
  #mdqt-panel .rz-r{right:0;top:0;bottom:0;width:6px;cursor:ew-resize}
  #mdqt-panel .rz-br{right:0;bottom:0;width:14px;height:14px;cursor:nwse-resize}
  #mdqt-panel.full,#mdqt-panel.app{top:0 !important;right:0 !important;left:0 !important;bottom:0 !important;width:auto !important;height:auto !important;border-radius:0;border:none}
  #mdqt-panel.full .rz,#mdqt-panel.app .rz{display:none}
  #mdqt-panel.app{z-index:2147483000}
  #mdqt-panel.app .hdr [data-ref=close],#mdqt-panel.app .hdr [data-ref=full]{display:none}
  #mdqt-panel.full .body>section,#mdqt-panel.app .body>section{max-width:1400px;margin-left:auto;margin-right:auto}

  /* ---------- Texteditor ---------- */
  #mdqt-panel .tb{display:flex;flex-wrap:wrap;align-items:center;gap:2px;margin-bottom:4px;padding:3px;background:var(--mq-soft);border:1px solid var(--mq-border);border-radius:var(--mq-r)}
  #mdqt-panel .tb button{border:1px solid transparent;background:transparent;border-radius:var(--mq-r-sm);padding:2px 7px;min-height:24px;cursor:pointer;font:12px/1.2 var(--mq-font);color:var(--mq-fg);
    transition:background .1s,border-color .1s}
  #mdqt-panel .tb button:hover{background:var(--mq-btn);border-color:var(--mq-border2)}
  #mdqt-panel .tb button.on{background:var(--mq-accent-soft);border-color:var(--mq-accent);color:var(--mq-accent-fg)}
  #mdqt-panel .tb select,#mdqt-panel .tb input[type=number]{width:auto !important;min-height:24px;padding:0 4px !important;font-size:12px !important}
  #mdqt-panel .tb [data-ref=fFont]{max-width:120px}#mdqt-panel .tb [data-ref=tbSel]{max-width:140px}
  #mdqt-panel .tb .sep{display:inline-block;width:1px;height:18px;background:var(--mq-border2);margin:0 4px;vertical-align:middle}
  #mdqt-panel .rte table td,#mdqt-panel .rte table th{border:1px solid #999}
  #mdqt-panel .rte img{max-width:100%}
  #mdqt-panel .txt img{max-width:100%}

  /* ---------- Dateien / Anhänge / Mail ---------- */
  #mdqt-panel .drop{border:2px dashed var(--mq-border2);border-radius:var(--mq-r);padding:8px;text-align:center;color:var(--mq-muted2);margin-top:6px;cursor:pointer;
    transition:background .12s,border-color .12s,color .12s}
  #mdqt-panel .drop:hover,#mdqt-panel .drop.over{background:var(--mq-accent-soft);border-color:var(--mq-accent);color:var(--mq-accent-fg)}
  #mdqt-panel .files{display:flex;flex-wrap:wrap;gap:6px;margin-top:6px}
  #mdqt-panel .file{background:var(--mq-tag);border-radius:999px;padding:2px 10px;font-size:12px}
  #mdqt-panel .file b{cursor:pointer;color:var(--mq-danger);margin-left:4px}
  #mdqt-panel .mailbox{border-left:3px solid #3b82f6;border-radius:0 var(--mq-r) var(--mq-r) 0;padding:6px 0 6px 12px;margin-top:8px;background:var(--mq-mail-bg)}
  #mdqt-panel .doc{display:flex;gap:8px;align-items:center;padding:6px 0;border-bottom:1px solid var(--mq-line)}
  #mdqt-panel .doc:last-child{border-bottom:none}
  #mdqt-panel .mailinfo{font-size:12px;color:var(--mq-link2);margin-top:4px}

  /* ---------- Zeiten ---------- */
  #mdqt-panel .kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;margin:8px 0}
  #mdqt-panel .kpi{background:var(--mq-soft);border:1px solid var(--mq-border);border-radius:var(--mq-r);padding:7px 12px}
  #mdqt-panel .kpi .kl{font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.04em;color:var(--mq-muted)}
  #mdqt-panel .kpi .kv{font-size:17px;font-weight:700;letter-spacing:-.01em;margin-top:2px;font-variant-numeric:tabular-nums}
  #mdqt-panel .kpi .ks{font-size:11px;color:var(--mq-muted);margin-top:2px}
  #mdqt-panel .ztbl tr.zday td{border-top:1px solid var(--mq-border2);padding-top:8px;background:var(--mq-soft)}
  #mdqt-panel .ztbl tr.z-red td{background:#fee2e2}#mdqt-panel .ztbl tr.z-yellow td{background:#fef9c3}#mdqt-panel .ztbl tr.z-green td{background:#dcfce7}
  #mdqt-panel .ztbl tr.z-free td{background:var(--mq-tag)}
  #mdqt-panel.dark .ztbl tr.z-red td{background:#3f1d20}#mdqt-panel.dark .ztbl tr.z-yellow td{background:#3a3417}#mdqt-panel.dark .ztbl tr.z-green td{background:#16331f}
  #mdqt-panel .ztbl tr.z-we td{opacity:.85}
  #mdqt-panel .ztbl tr.zgrp td{font-size:12px;color:var(--mq-muted2);font-weight:600}
  #mdqt-panel .ztbl tr.zi td{font-size:12px;border-bottom:none}
  #mdqt-panel td.neg{color:var(--mq-danger);font-weight:700}#mdqt-panel td.pos{color:var(--mq-warn);font-weight:700}
  #mdqt-panel.dark td.neg{color:#fca5a5}#mdqt-panel.dark td.pos{color:#fdba74}

  /* ---------- Zähler (Inbox, Entwürfe) ---------- */
  #mdqt-panel .badge{display:inline-block;min-width:18px;padding:0 5px;border-radius:999px;background:var(--mq-amber);color:#1f2937;font-size:11px;font-weight:700;line-height:18px;text-align:center}
  #mdqt-panel .badge:empty{display:none}
  #mdqt-fab .badge{display:inline-block;margin-left:2px;min-width:18px;padding:0 5px;border-radius:999px;background:#fbbf24;color:#1f2937;font-size:11px;font-weight:700;line-height:18px;text-align:center}
  #mdqt-fab .badge:empty{display:none}

  /* ---------- Inbox ---------- */
  #mdqt-panel .ibx{display:flex;gap:12px;padding:6px 8px;border-bottom:1px solid var(--mq-line);cursor:pointer;align-items:flex-start;border-radius:var(--mq-r);transition:background .08s}
  #mdqt-panel .ibx:hover{background:var(--mq-hover)}
  #mdqt-panel .iday{display:flex;align-items:center;gap:8px;position:sticky;top:-12px;z-index:2;margin:14px 0 4px;padding:8px 10px;
    background:var(--mq-soft2);border:1px solid var(--mq-border);border-radius:var(--mq-r);font-weight:700;font-size:14px}
  #mdqt-panel .iday:first-child{margin-top:6px}
  #mdqt-panel .iday .hint{font-weight:500}
  #mdqt-panel .ibx .dt{font-variant-numeric:tabular-nums;font-weight:600;color:var(--mq-muted2)}
  #mdqt-panel .ibx.unread{background:var(--mq-unread);box-shadow:inset 3px 0 0 var(--mq-amber)}
  #mdqt-panel .ibx.unread .tt{font-weight:700}
  #mdqt-panel .ibx .ty{flex:0 0 150px;font-size:12px;color:var(--mq-muted2)}
  #mdqt-panel .ibx .bd{flex:1;min-width:0}
  #mdqt-panel .ibx .sn{color:var(--mq-muted);font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #mdqt-panel .ibx .dt{flex:0 0 auto;font-size:12px;color:var(--mq-muted);white-space:nowrap}

  /* Mail-/Kommentarinhalte im Dark Mode auf hellem „Papier“, damit fremde Textfarben lesbar bleiben */
  #mdqt-panel.dark .rte,#mdqt-panel.dark .card .txt,#mdqt-panel.dark .tile>.txt{background:#f5f5f4 !important;color:#1c1917 !important;border-radius:var(--mq-r)}
  #mdqt-panel.dark .card .txt,#mdqt-panel.dark .tile>.txt{padding:8px 10px}
  #mdqt-panel.dark .card .txt a,#mdqt-panel.dark .tile>.txt a,#mdqt-panel.dark .rte a{color:#0f766e}
  #mdqt-panel.dark .card .txt .hint{color:#57534e}
  #mdqt-panel.dark .tb button,#mdqt-panel.dark .tb select{color:var(--mq-fg)}
  #mdqt-panel.dark .flag,#mdqt-panel.dark .dot{box-shadow:0 0 0 1px #0006}

  /* ---------- Schmale Fenster ---------- */
  @media (max-width:640px){
    #mdqt-panel .body{padding:12px}
    #mdqt-panel th{top:-12px}
    #mdqt-panel .hdr .brand span{display:none}
    #mdqt-panel .ibx .ty{flex-basis:100px}
  }
  @media (prefers-reduced-motion:reduce){#mdqt-panel *,#mdqt-panel,#mdqt-fab{animation:none !important;transition:none !important}}
  `;
  const styleEl = document.createElement('style'); styleEl.textContent = css; document.head.appendChild(styleEl);

  const fab = document.createElement('button');
  fab.id = 'mdqt-fab'; fab.innerHTML = '⚡ Werkbank<span class="badge"></span>'; fab.title = 'MultiData Werkbank (Alt+Q)';
  document.body.appendChild(fab);

  const panel = document.createElement('div');
  panel.id = 'mdqt-panel';
  panel.innerHTML = `
    <div class="hdr">
      <span class="brand" title="Kopfzeile ziehen = verschieben · Doppelklick = Vollbild"><i>⚡</i><span>Werkbank</span></span>
      <nav class="tabs">
      <button class="tab" data-tab="dash" title="Übersicht: meine Tickets und neue Tickets">🏠 Übersicht <span class="badge" data-ref="bDash"></span></button>
      <button class="tab" data-tab="inbox">📥 Inbox <span class="badge" data-ref="bInbox"></span></button>
      <button class="tab active" data-tab="search">🔎 Suche</button>
      <button class="tab" data-tab="ticket">🎫 Ticket</button>
      <button class="tab" data-tab="times">⏱ Zeiten</button>
      <button class="tab" data-tab="new">＋ Neues Ticket</button>
      <button class="tab" data-tab="drafts">📝 Entwürfe <span class="badge" data-ref="bDrafts"></span></button>
      <button class="tab" data-tab="log">📜 Protokoll</button>
      <button class="tab" data-tab="settings" title="Einstellungen: Signatur, Textbausteine">⚙</button>
      </nav>
      <span class="sp"></span>
      <button class="ic" data-ref="ltBtn" title="Kacheln anordnen: verschieben, Größe ändern, Raster wählen">▦</button>
      <button class="ic" data-ref="theme" title="Hell / Dunkel umschalten">🌙</button>
      <a class="ic" data-ref="app" href="#" title="Werkbank als eigene Seite in neuem Tab öffnen">↗</a>
      <button class="ic" data-ref="full" title="Vollbild an/aus">⤢</button>
      <button class="x" data-ref="close" title="Schließen (Alt+Q)">×</button>
    </div>
    <div class="rz rz-l" data-rz="l"></div><div class="rz rz-r" data-rz="r"></div><div class="rz rz-b" data-rz="b"></div><div class="rz rz-bl" data-rz="bl"></div><div class="rz rz-br" data-rz="br"></div>
    <div class="body">
      <div class="warnbox" data-ref="teamHint" style="display:none;margin-bottom:8px">Noch keine Team-Konfiguration: Bitte unter ⚙ festlegen, welche Kunden nicht abrechenbar bzw. intern sind – oder eine Datei von Kolleg:innen importieren.
        <button class="btn sm" data-ref="teamHintGo">Zu den Einstellungen</button> <button class="btn sm sec" data-ref="teamHintNo">Später</button></div>
      <!-- ÜBERSICHT -->
      <section data-tab="dash">
        <div class="dgrid">
          <div class="dleft">
          <div class="tile drem" data-ref="rmTile" style="display:none">
            <div class="tth">⏰ Erinnerungen <span class="cnt" data-ref="rmCount"></span></div>
            <div data-ref="rmList"></div>
            <details class="rmplan" data-ref="rmPlan"><summary>Geplant <span data-ref="rmPlanCount"></span></summary><div data-ref="rmPlanList"></div></details>
          </div>
          <details class="tile dupd" data-ref="uTile">
            <summary>🔔 Ticket-Updates <span class="cnt" data-ref="uCount">–</span><span style="flex:1"></span>
              <button type="button" class="btn sm sec" data-ref="uClear" title="Alle angezeigten Updates entfernen">✕ Alle entfernen</button></summary>
            <div class="ufilt"><div class="dd" data-dd="utypes">
              <button type="button" class="btn sm sec ddb">Kategorien: <b data-ref="ddUTypes">alle</b> <span class="car">▾</span></button>
              <div class="ddm"><div class="ddh">Kategorien anzeigen</div><div class="chips list check" data-ref="uTypes"></div></div>
            </div><span class="hint">je Ticket nur die neueste Änderung</span></div>
            <div data-ref="uList" class="ulist"></div>
          </details>
          <div class="dmain tile">
            <div class="tth">🏠 Meine Tickets <span class="cnt" data-ref="dCount">–</span><span style="flex:1"></span>
              <span class="hint" data-ref="dLast" style="font-weight:400"></span><button class="btn sm sec" data-ref="dReload" title="Jetzt aktualisieren">↻</button></div>
            <div class="row" style="align-items:flex-start">
              <div class="c"><label class="l" style="margin-top:0">Bearbeiter</label><div data-ref="dUsers"></div></div>
              <div class="c"><label class="l" style="margin-top:0">Kunden</label><div data-ref="dCusts"></div></div>
              <div class="c"><label class="l" style="margin-top:0">Queues</label><div data-ref="dQueues"></div></div>
            </div>
            <div class="row fbar">
              <div class="dd" data-dd="dstatus">
                <button type="button" class="btn sm sec ddb">Status: <b data-ref="ddDStatus">–</b> <span class="car">▾</span></button>
                <div class="ddm"><div class="row" style="gap:6px;margin-bottom:6px;align-items:center"><span class="ddh" style="flex:1;margin:0">Status</span>
                  <button class="btn sm sec" data-ref="dOpen">nur offene</button><button class="btn sm sec" data-ref="dAll">alle</button></div>
                  <div class="chips list check" data-ref="dStatus"></div></div>
              </div>
              <label class="chk"><input type="checkbox" data-ref="dGroup"> nach Status gruppieren</label>
              <label class="chk" title="Zeigt an jedem offenen Ticket einen Knopf „QuickClose“ (zum Schließen zweimal klicken)"><input type="checkbox" data-ref="dQc"> QuickClose-Knöpfe</label>
              <span class="hint" style="flex:1;text-align:right">Filter bleiben gespeichert · aktualisiert sich automatisch</span>
            </div>
            <div class="msg" data-ref="dMsg"></div>
            <div data-ref="dList"></div>
          </div>
          </div>
          <div class="dside tile">
            <div class="tth">🆕 Neue Tickets <span class="cnt" data-ref="nwCount">–</span><span style="flex:1"></span><button class="btn sm sec" data-ref="nwReload" title="Jetzt prüfen">↻</button></div>
            <details class="nwf" data-ref="nwFilter"><summary>⚙ <span data-ref="nwSum"></span></summary>
              <label class="l">Bearbeiter</label><div data-ref="nwUsers"></div>
              <label class="l">Kunden</label><div data-ref="nwCusts"></div>
              <label class="l">Queues</label><div data-ref="nwQueues"></div>
              <label class="l">Status</label><div class="chips" data-ref="nwStatus"></div>
              <label class="l">Betreff enthält nicht <span class="hint">(ausblenden, mehrere mit ; trennen)</span></label>
              <input type="text" data-ref="nwNot" placeholder="z. B. Backup; Monitoring; Spam">
              <div class="row" style="align-items:flex-end;gap:6px">
                <div class="c s" style="flex-basis:100%"><label class="l">Ansicht</label><select data-ref="nwView">
                  <option value="list">Liste</option><option value="color">Liste, farbig nach Queue</option><option value="cols">Spalten je Queue (breit über der Liste)</option></select></div>
                <div class="c s" style="flex-basis:110px"><label class="l">Prüfen alle</label><select data-ref="nwEvery"><option value="1">1 Min.</option><option value="2">2 Min.</option><option value="5">5 Min.</option><option value="10">10 Min.</option></select></div>
                <label class="chk" style="margin:0 0 7px"><input type="checkbox" data-ref="nwPop"> Pop-up bei neuen</label>
              </div>
            </details>
            <div data-ref="nwList" class="nwlist"></div>
            <div class="hint" data-ref="nwLast" style="margin-top:6px"></div>
          </div>
        </div>
      </section>

      <!-- SUCHE -->
      <section data-tab="search">
        <div class="favbar" data-ref="sFavBar" style="display:none"></div>
        <div class="row bar">
          <div class="c"><input type="text" data-ref="sText" placeholder="🔎 Betreff oder Ticket-Nr. …" title="Freitext: Betreff oder Ticket-ID"></div>
          <div class="dd r" data-dd="tpl">
            <button type="button" class="btn sec ddb" title="Gespeicherte Filter-Vorlagen">☆ Vorlagen <span class="car">▾</span></button>
            <div class="ddm">
              <div class="ddh">Vorlage anwenden</div>
              <div class="chips list" data-ref="sTpl"></div>
              <div class="ddsep"></div>
              <div data-ref="sTplNew" style="display:none;margin-bottom:6px"><div class="row" style="align-items:center;gap:6px"><div class="c"><input type="text" data-ref="sTplName" placeholder="Name der Vorlage"></div><button class="btn sm" data-ref="sTplOk">Speichern</button></div></div>
              <button class="btn sm sec" data-ref="sTplAdd" title="Aktuelle Filter (Bearbeiter, Kunden, Queues, Status, Zeitraum, Freitext) als Vorlage speichern">＋ Aktuelle Filter als Vorlage</button>
            </div>
          </div>
          <button class="btn sec" data-ref="sReset" title="Zurücksetzen: Bearbeiter Ich · nur offene · alle Kunden · Freitext und Zeitraum leeren">↺</button>
          <button class="btn" data-ref="sGo">Suchen</button>
        </div>
        <div class="row" style="align-items:flex-start">
          <div class="c"><label class="l" title="leer = alle · „ohne“ = nicht zugewiesen">Bearbeiter</label><div data-ref="sUsers"></div></div>
          <div class="c"><label class="l" title="suchen oder über „Kunden-Übersicht“ wählen – leer = alle">Kunden</label><div data-ref="sCusts"></div></div>
          <div class="c"><label class="l" title="leer = alle · „ohne“ = keine Queue">Queues</label><div data-ref="sQueues"></div></div>
        </div>
        <div class="row fbar">
          <div class="dd" data-dd="status">
            <button type="button" class="btn sm sec ddb">Status: <b data-ref="ddStatus">–</b> <span class="car">▾</span></button>
            <div class="ddm">
              <div class="row" style="gap:6px;margin-bottom:6px;align-items:center"><span class="ddh" style="flex:1;margin:0">Status</span><button class="btn sm sec" data-ref="sOpen">nur offene</button><button class="btn sm sec" data-ref="sAll">alle</button></div>
              <div class="chips list check" data-ref="sStatus"></div>
            </div>
          </div>
          <div class="dd" data-dd="range">
            <button type="button" class="btn sm sec ddb">Zeitraum: <b data-ref="ddRange">–</b> <span class="car">▾</span></button>
            <div class="ddm" style="width:320px">
              <label class="l" style="margin-top:0">Bezieht sich auf</label>
              <select data-ref="sDateMode"><option value="none">– kein Zeitraum –</option><option value="created">Anlagedatum</option><option value="booked">Gebuchte Zeit</option></select>
              <div class="row" style="gap:6px"><div class="c"><label class="l">von</label><input type="date" data-ref="sFrom"></div><div class="c"><label class="l">bis</label><input type="date" data-ref="sTo"></div></div>
              <div class="chips" data-ref="sRanges" style="margin-top:8px"></div>
            </div>
          </div>
          <div class="dd" data-dd="topic">
            <button type="button" class="btn sm sec ddb" title="Nach Stichwörtern im Betreff filtern (z. B. Wartung)">Thema: <b data-ref="ddTopic">alle</b> <span class="car">▾</span></button>
            <div class="ddm" style="min-width:260px">
              <div class="row" style="gap:6px;margin-bottom:6px;align-items:center"><span class="ddh" style="flex:1;margin:0">Thema (Betreff-Stichwörter)</span><button class="btn sm sec" data-ref="sTopicAll">alle</button></div>
              <div class="chips list check" data-ref="sTopics"></div>
              <div class="ddsep"></div>
              <button class="btn sm sec mi" data-ref="sTopicEdit">✎ Themen und Stichwörter bearbeiten …</button>
            </div>
          </div>
          <div class="dd" data-dd="more">
            <button type="button" class="btn sm sec ddb" title="Priorität filtern und Tickets mit bestimmten Wörtern im Betreff ausblenden">Mehr Filter · Ausschließen <b data-ref="ddMore"></b> <span class="car">▾</span></button>
            <div class="ddm" style="width:300px">
              <div class="row" style="gap:6px;margin-bottom:4px;align-items:center"><span class="ddh" style="flex:1;margin:0">Priorität</span><button class="btn sm sec" data-ref="sPrioAll">alle</button></div>
              <div class="chips list check" data-ref="sPrios"></div>
              <div class="ddsep"></div>
              <label class="l" style="margin-top:0">Betreff enthält nicht</label>
              <input type="text" data-ref="sNotText" placeholder="z. B. Test; Rechnung" title="Tickets ausblenden, deren Betreff eines dieser Wörter enthält (mehrere mit ; trennen)">
            </div>
          </div>
          <div class="dd" data-dd="facets">
            <button type="button" class="btn sm sec ddb" title="Kunden, die in den aktuellen Filtern vorkommen – Klick wählt aus/ab">Kunden-Übersicht <b data-ref="ddFacets"></b> <span class="car">▾</span></button>
            <div class="ddm" style="width:460px">
              <div class="row" style="align-items:center;gap:6px;margin-bottom:6px"><span class="hint" data-ref="sFacetHint" style="flex:1"></span>
                <select data-ref="sFacetSort" style="width:auto" title="Reihenfolge der Kunden">
                  <option value="n-desc">Anzahl ↓</option><option value="n-asc">Anzahl ↑</option>
                  <option value="name-asc">Name A–Z</option><option value="name-desc">Name Z–A</option></select></div>
              <div class="chips" data-ref="sFacets"><span class="hint">…</span></div>
            </div>
          </div>
          <span style="flex:1"></span>
          <div class="dd r" data-dd="view">
            <button type="button" class="btn sm sec ddb" title="Gruppieren und sortieren">Ansicht: <b data-ref="ddView"></b> <span class="car">▾</span></button>
            <div class="ddm" style="width:290px">
              <label class="l" style="margin-top:0">Gruppieren nach</label>
              <select data-ref="sGroupBy"><option value="none">– keine Gruppen –</option><option value="prio">Priorität</option><option value="topic">Thema (Betreff-Stichwörter)</option>
                <option value="status">Status</option><option value="cust">Kunde</option><option value="user">Bearbeiter</option></select>
              <label class="l">Sortieren nach</label>
              <div class="row" style="gap:6px;flex-wrap:nowrap"><div class="c"><select data-ref="sSortKey"></select></div>
                <button type="button" class="btn sec" data-ref="sSortDir" title="Richtung umkehren">↓</button></div>
              <div class="hint" style="margin-top:8px">Sortiert wird innerhalb der Gruppen. Spaltenköpfe sind ebenfalls klickbar; Klick auf eine Gruppe klappt sie ein und aus.</div>
            </div>
          </div>
          <label class="chk" title="Zeigt an jedem offenen Ticket einen Knopf „QuickClose“ (zum Schließen zweimal klicken)"><input type="checkbox" data-ref="sQc"> QuickClose-Knöpfe</label>
        </div>
        <div class="msg" data-ref="sMsg"></div>
        <div data-ref="sResults"></div>
      </section>

      <!-- TICKET -->
      <section data-tab="ticket">
        <div class="row" style="margin-bottom:8px">
          <div class="c s" style="flex-basis:160px"><input type="text" data-ref="tSid" placeholder="Ticket-ID"></div>
          <button class="btn sec" data-ref="tLoad">Laden</button>
          <button class="btn sec" data-ref="tPage" title="Das gerade in MultiData geöffnete Ticket laden">⇱ Aus MultiData</button>
          <span style="flex:1"></span>
          <button class="btn sec" data-ref="tReload">↻ Neu laden</button>
        </div>
        <div class="msg" data-ref="tMsg"></div>
        <div class="warnbox" data-ref="tBanner" style="display:none"><span></span> <button class="btn sm" data-ref="tBannerReload">Neu laden</button>
          <span class="hint">(ungespeicherte Eingaben im Formular bleiben als Entwurf erhalten)</span></div>
        <div data-ref="tView"><div class="hint">Ticket über die Suche öffnen oder ID eingeben.</div></div>
      </section>

      <!-- NEUES TICKET -->
      <section data-tab="new">
        <label class="l">Firma *</label>
        <input type="text" data-ref="nSearch" placeholder="Suchen (mind. 3 Zeichen) …">
        <div class="results" data-ref="nResults" style="display:none"></div>
        <div class="chips" data-ref="nRecent"></div>
        <div class="msg" data-ref="nFirm"></div>
        <label class="l lmic" data-ref="nTitleL">Betreff *</label><input type="text" data-ref="nTitle" spellcheck="true" lang="de">
        <label class="l lmic" data-ref="nDescL">Beschreibung</label><textarea data-ref="nDesc" spellcheck="true" lang="de"></textarea>
        <div class="row">
          <div class="c s" style="flex-basis:300px"><label class="l">Bearbeiter</label><select data-ref="nUser">
            <option value="__ME__">👤 Ich</option><option value="__NONE__">∅ Kein Bearbeiter – landet in der Queue</option></select></div>
          <div class="c s" style="flex-basis:240px"><label class="l">Queue</label><select data-ref="nQueue"><option value="">Standard (wie MultiData)</option></select></div>
        </div>
        <label class="chk"><input type="checkbox" data-ref="nNoNotify"> Keine Benachrichtigungen (dann gehen zu diesem Ticket keine Mails raus)</label>
        <label class="chk"><input type="checkbox" data-ref="nWithTime"> Direkt Zeit buchen</label>
        <div data-ref="nTimeBox" style="display:none"></div>
        <label class="chk"><input type="checkbox" data-ref="nClose"> Danach QuickClose</label>
        <div style="margin-top:10px"><button class="btn" data-ref="nGo">Ticket anlegen</button></div>
        <div class="msg" data-ref="nMsg"></div>
      </section>

      <!-- ZEITEN -->
      <section data-tab="times">
        <div class="row" style="align-items:flex-end">
          <div class="c" style="max-width:320px"><label class="l">Bearbeiter</label><div data-ref="zUsers"></div></div>
          <div class="c s" style="flex-basis:140px"><label class="l">von</label><input type="date" data-ref="zFrom"></div>
          <div class="c s" style="flex-basis:140px"><label class="l">bis</label><input type="date" data-ref="zTo"></div>
          <div><label class="l" data-ref="zWk" style="text-align:center">&nbsp;</label>
            <div class="wk"><button class="btn sec" data-ref="zPrev" title="Eine Woche zurück">‹</button><button class="btn sec" data-ref="zNow" title="Aktuelle Woche">Heute</button><button class="btn sec" data-ref="zNext" title="Eine Woche vor">›</button></div></div>
          <div class="dd" data-dd="zrange">
            <button type="button" class="btn sec ddb" title="Schnellwahl Zeitraum">Zeitraum <span class="car">▾</span></button>
            <div class="ddm"><div class="ddh">Zeitraum</div><div class="chips list" data-ref="zRanges"></div></div>
          </div>
          <button class="btn" data-ref="zGo">Laden</button>
          <span style="flex:1"></span>
          <div class="dd r" data-dd="zview">
            <button type="button" class="btn sec ddb">Ansicht <span class="car">▾</span></button>
            <div class="ddm" style="width:300px">
              <div class="ddh">Ansicht</div>
              <label class="chk blk"><input type="checkbox" data-ref="zColor"> Arbeitstage farbig</label>
              <label class="chk blk" style="padding-left:23px">grün ab <input type="text" data-ref="zLow" style="width:48px"> h</label>
              <label class="chk blk"><input type="checkbox" data-ref="zWeekend"> Wochenenden ohne Buchung ausblenden</label>
              <label class="chk blk"><input type="checkbox" data-ref="zDetails"> Einzelbuchungen anzeigen</label>
              <div class="ddsep"></div>
              <button class="btn sm sec" data-ref="zCsv">⬇ CSV-Export</button>
            </div>
          </div>
        </div>
        <details class="card" data-ref="zPDet"><summary>⚖ Personio-Abgleich <span class="hint" data-ref="zPInfo"></span></summary>
          <div class="row" style="align-items:center;margin-bottom:6px">
            <button class="btn" data-ref="zPGet" title="Öffnet kurz ein Personio-Fenster (eigene Anmeldung), liest den Stundenzettel für den gewählten Zeitraum und schließt es wieder">⟳ Aus Personio holen</button>
            <span class="hint" style="flex:1">für den Zeitraum oben (von – bis, höchstens bis heute). Personio muss im Browser angemeldet sein; Pop-ups für MultiData erlauben.</span>
          </div>
          <div class="drop" data-ref="zDrop">oder die Personio-CSV („Stundenzettel exportieren“) hierher ziehen bzw. <u>auswählen</u><input type="file" accept=".csv,text/csv" data-ref="zFile" style="display:none"></div>
          <div class="row" style="margin-top:6px;align-items:center">
            <span class="hint" style="flex:1">Fehlzeiten werden auf das interne Zeiten-Ticket des jeweiligen Monats gebucht (⚙ Einstellungen). Gerundet wird pro Tag ab ${CFG.personioRoundMin} Restminuten auf die nächste Viertelstunde. Der Abgleich gilt nur, wenn nur „Ich“ gewählt ist.</span>
            <button class="btn sm sec" data-ref="zPClear">Personio-Daten entfernen</button>
          </div>
        </details>
        <div class="row" style="align-items:center;margin-top:4px"><span class="hint">Restzeit-Ticket:</span><span data-ref="zIntern" class="hint" style="flex:1"></span></div>
        <div class="msg" data-ref="zMsg"></div>
        <div data-ref="zView"></div>
      </section>

      <!-- INBOX -->
      <section data-tab="inbox">
        <div class="row" style="align-items:center">
          <div class="dd" data-dd="itypes">
            <button type="button" class="btn sm sec ddb">Typen: <b data-ref="ddTypes">alle</b> <span class="car">▾</span></button>
            <div class="ddm"><div class="ddh">Ereignisse anzeigen</div><div class="chips list check" data-ref="iTypes"></div></div>
          </div>
          <div class="c s" style="flex-basis:200px"><select data-ref="iCust"><option value="">Alle Kunden</option></select></div>
          <div class="c s" style="flex-basis:150px"><select data-ref="iRange"><option value="1">Heute</option><option value="7" selected>Letzte 7 Tage</option><option value="14">Letzte 14 Tage</option><option value="30">Letzte 30 Tage</option></select></div>
          <label class="chk" style="margin:0"><input type="checkbox" data-ref="iUnread" checked> nur ungelesene</label>
          <button class="btn sm sec" data-ref="iSort" title="Sortierung nach Datum umkehren">↓ Neueste zuerst</button>
          <span class="hint" data-ref="iLast" style="flex:1;text-align:right"></span>
          <button class="btn sm sec" data-ref="iRefresh" title="Aktualisieren">↻</button>
          <button class="btn sm sec" data-ref="iAllRead">✓ Alle gelesen</button>
        </div>
        <div class="msg" data-ref="iMsg"></div>
        <div data-ref="iList"></div>
      </section>

      <!-- ENTWÜRFE -->
      <section data-tab="drafts">
        <div class="hint">Angefangene Kommentare, Mails und neue Tickets werden automatisch gespeichert (nur in diesem Browser; Dateianhänge nicht).</div>
        <div data-ref="dView"></div>
      </section>

      <!-- EINSTELLUNGEN -->
      <section data-tab="settings">
        <details class="card set" data-set="look"><summary>Darstellung</summary>
        <div class="row" style="margin-bottom:6px"><div class="c s" style="flex-basis:260px"><label class="l" style="margin-top:0">Start-Ansicht</label><select data-ref="stStart">
          <option value="dash">🏠 Übersicht</option><option value="search">🔎 Suche</option><option value="inbox">📥 Inbox</option><option value="times">⏱ Zeiten</option></select></div></div>
        <div class="row"><div class="c s" style="flex-basis:260px"><select data-ref="stTheme"><option value="auto">Automatisch (wie Windows/Browser)</option><option value="light">Hell</option><option value="dark">Dunkel</option></select></div></div>
        <div class="tfoot" style="justify-content:flex-start"><span class="hint">Meldungen und Leisten lassen sich am Griff ⠿ verschieben.</span>
          <button type="button" class="btn sm sec" data-ref="stPosReset">Meldungen an den Standardplatz</button></div>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stFixC"> Schlecht lesbaren Text in Beschreibung und Mails automatisch anpassen (z. B. weiße Schrift auf weißem Grund)</label>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stFavBar"> Favorisierte Suchvorlagen (★) als Leiste über der Suche anzeigen</label>
        <div class="hint" style="margin:2px 0 0 22px">Vorlagen favorisieren: in der Suche unter ☆ Vorlagen auf den Stern klicken. Ein Klick in der Leiste wendet die Vorlage an und sucht sofort.</div>
        </details>
        <details class="card set" data-set="notify"><summary>Benachrichtigungen</summary>
        <div class="row"><div class="c s" style="flex-basis:260px"><label class="l" style="margin-top:0">Keine „✎ Änderung“-Meldung bei Status</label>
          <input type="text" data-ref="stMute" placeholder="z. B. ZP, WS"></div></div>
        <div class="hint">Status-Kürzel, durch Komma getrennt. Wechselt eines deiner Tickets in so einen Status, erscheint dazu nichts in Inbox und Ticket-Updates. Standard: ZP.</div>
        <label class="l">🔊 Ton</label>
        <label class="chk" style="display:flex"><input type="checkbox" data-ref="stSndNew"> Bei neuem Ticket (wie im Widget „Neue Tickets“ gefiltert)</label>
        <label class="chk" style="display:flex"><input type="checkbox" data-ref="stSndAsg"> Wenn mir ein Ticket zugewiesen wird</label>
        <div class="row" style="margin-top:4px;align-items:flex-end">
          <div class="c s" style="flex-basis:140px"><label class="l">Klang</label><select data-ref="stSndTone"><option value="gong">Gong</option><option value="ping">Ping</option><option value="dreiklang">Dreiklang</option><option value="glocke">Glocke</option></select></div>
          <div class="c s" style="flex-basis:160px"><label class="l">Lautstärke <span class="hint" data-ref="stSndVolTxt"></span></label><input type="range" min="5" max="100" step="5" data-ref="stSndVol" style="width:100%"></div>
          <div class="c s" style="flex-basis:260px"><label class="l">Lautsprecher</label><select data-ref="stSndSink"><option value="">Standard-Lautsprecher</option></select></div>
          <div class="c s" style="flex:0 0 auto;display:flex;gap:6px"><button type="button" class="btn sec" data-ref="stSndDev" title="Liste der Lautsprecher mit Namen laden">↻ Geräte</button><button type="button" class="btn sec" data-ref="stSndTest">▶ Test</button></div>
        </div>
        <div class="hint" data-ref="stSndHint">Ein Ton pro Ticket, auch bei mehreren offenen Tabs. Neue Tickets werden alle paar Minuten geprüft (Einstellung im Widget), Zuweisungen alle ${CFG.inboxIntervalMin} Minuten. Der Browser spielt Töne erst ab, wenn man einmal auf die MultiData-Seite geklickt hat. Für die Namen der Lautsprecher fragt der Browser einmal nach dem Mikrofon – es wird nichts aufgenommen. Die Lautsprecher-Wahl geht in Chrome und Edge, sonst gilt der Standard-Lautsprecher.</div>
        </details>
        <details class="card set" data-set="phone"><summary>Telefon &amp; Kontakt</summary>
        <div class="hint">Telefonnummern in der Ticket-Kachel „Übersicht &amp; Kontakt“ lassen sich direkt anrufen oder kopieren. Welche Felder angezeigt werden, wählt man dort unter „⚙ Felder“.</div>
        <div class="row" style="margin-top:4px">
          <div class="c s" style="flex-basis:260px"><label class="l">Anrufen über</label><select data-ref="stCallMode"><option value="teams">Microsoft Teams (Link)</option><option value="tel">Standard-Telefon-App (tel:)</option></select></div>
          <div class="c s" style="flex-basis:140px"><label class="l">Ländervorwahl</label><input type="text" data-ref="stPhoneCc" placeholder="+49"></div>
        </div>
        <div class="hint" style="margin-top:4px">Teams braucht eine Telefonie-Lizenz für Anrufe ins Telefonnetz. Ohne Lizenz die Nummer mit 📋 kopieren. Ist Teams als Standard-App für Telefonlinks eingerichtet, funktioniert auch „tel:“.</div>
        </details>
        <details class="card set" data-set="alert"><summary>📱 AleRt – Handy-Meldung bei neuen Tickets</summary>
        <div class="hint">Meldet neue Tickets, die zu diesem Filter passen, an die AleRt-App auf diesem PC – die gibt sie ans Handy weiter. Gesendet wird <b>nur die Anzahl</b> („Neues Ticket“): keine Ticketnummer, kein Betreff, kein Kunde. Eigener Filter, unabhängig von „Neue Tickets“ in der Übersicht – z. B. nur ein Kunde für den Wochenenddienst.</div>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="alOn"> Handy-Meldung einschalten</label>
        <label class="l">Queues <span class="hint">(leer = alle)</span></label><div data-ref="alQueues"></div>
        <label class="l">Kunden <span class="hint">(leer = alle · mind. 2 Zeichen tippen)</span></label><div data-ref="alCusts"></div>
        <label class="l">Status <span class="hint">(leer = alle)</span></label><div class="chips" data-ref="alStatus"></div>
        <div class="row" style="margin-top:6px;align-items:flex-end">
          <div class="c s" style="flex-basis:120px"><label class="l">Prüfen alle</label><select data-ref="alEvery"><option value="1">1 Min.</option><option value="2">2 Min.</option><option value="5">5 Min.</option><option value="10">10 Min.</option></select></div>
          <div class="c s" style="flex-basis:220px"><label class="l">AleRt-Adresse</label><input type="text" data-ref="alUrl" placeholder="http://127.0.0.1:8090"></div>
          <button type="button" class="btn sm sec" data-ref="alTest" style="margin-bottom:2px">Test senden</button>
        </div>
        <div class="hint" data-ref="alMsg" style="margin-top:6px"></div>
        <div class="hint" style="margin-top:4px">Gemeldet wird nur, was nach dem Einschalten bzw. nach einer Filteränderung neu dazukommt. Es reicht ein offener Werkbank-Tab (bei mehreren meldet nur einer). Chrome/Edge fragt beim ersten Senden evtl., ob die Seite auf Geräte im lokalen Netzwerk zugreifen darf → zulassen.</div>
        </details>
        <details class="card set" data-set="remind"><summary>Erinnerungen (Outlook-Kalender)</summary>
        <div class="hint">Der Knopf ⏰ im Ticket-Kopf legt einen Termin mit Ticketnummer, Betreff, Kunde und Links zum Ticket an. Outlook öffnet den Termin vorausgefüllt – dort nur noch „Speichern“.</div>
        <div class="row" style="margin-top:4px">
          <div class="c" style="flex-basis:300px"><label class="l">Kalender</label><select data-ref="stRemTarget">
            <option value="work">Outlook im Web – Arbeitskonto (outlook.office.com)</option><option value="private">Outlook.com – privates Konto</option>
            <option value="ics">.ics-Datei – öffnet in Outlook am Desktop</option></select></div>
          <div class="c s" style="flex-basis:140px"><label class="l">Standard-Dauer</label><select data-ref="stRemMin"><option value="15">15 Min.</option><option value="30">30 Min.</option><option value="60">1 Std.</option></select></div>
          <div class="c s" style="flex-basis:200px"><label class="l">In der Übersicht zeigen ab</label><select data-ref="stRemLead"><option value="0">zum Zeitpunkt</option><option value="15">15 Min. vorher</option><option value="30">30 Min. vorher</option><option value="60">1 Std. vorher</option></select></div>
        </div>
        <div class="hint" style="margin-top:4px">.ics: Damit sich die Datei direkt in Outlook öffnet, im Browser bei der heruntergeladenen Datei „Dateien dieses Typs immer öffnen“ wählen.</div>
        </details>
        <details class="card set" data-set="ai"><summary>KI: Text korrigieren &amp; übersetzen (Gemini / Browser / Copilot)</summary>
        <div class="row" style="margin-top:2px">
          <div class="c" style="flex-basis:340px"><label class="l" style="margin-top:0">✨ arbeitet mit</label><select data-ref="stAiEngine">
            <option value="gemini">Gemini – direkt im Feld ersetzen (schnell)</option><option value="browser">Browser-KI – lokal im Browser, direkt im Feld (Test)</option>
            <option value="copilot">Copilot – kopieren, im Chat senden, Antwort einfügen</option></select></div>
        </div>
        <div data-ref="stBaiBox" class="gembox">
        <div class="hint">Nutzt die KI, die in Chrome bzw. Edge eingebaut ist: läuft <b>auf diesem PC</b>, kostenlos, ohne Schlüssel, der Text verlässt den Rechner nicht. Beim ersten Mal lädt der Browser das Modell herunter.<br>
          Übersetzen klappt in aktuellem Chrome meist sofort. Korrigieren und Umformulieren gibt es je nach Browser erst in neueren Versionen oder über Test-Schalter (<code>chrome://flags</code> bzw. <code>edge://flags</code>: „Prompt API“, „Rewriter API“, „Proofreader API“). Die Qualität ist schwächer als bei Gemini.</div>
        <div class="tfoot" style="justify-content:flex-start"><button type="button" class="btn sm" data-ref="stBaiTest">Browser prüfen</button><span class="hint" data-ref="stBaiMsg"></span></div>
        </div>
        <div data-ref="stGemBox" class="gembox">
        <div class="hint">Ein Klick auf eine Vorlage im ✨-Menü (oder <b>Alt+1</b> … <b>Alt+9</b> im Textfeld) schickt die Markierung bzw. den eigenen Text an Gemini; nach 1–3 Sekunden steht das Ergebnis an derselben Stelle. <b>Strg+Z</b> macht es rückgängig.<br>
          Schlüssel kostenlos unter <a href="https://aistudio.google.com/apikey" target="_blank" rel="noopener">aistudio.google.com/apikey</a> erstellen (Google-Konto) und hier einfügen. Er bleibt nur in diesem Browser.<br>
          <b>Achtung Datenschutz:</b> Beim kostenlosen Zugang darf Google die gesendeten Texte zur Verbesserung seiner Dienste verwenden (auch von Menschen gelesen). Keine vertraulichen Kundendaten senden, wenn das nicht erlaubt ist.</div>
        <div class="row" style="margin-top:4px">
          <div class="c" style="flex-basis:300px"><label class="l">Gemini-API-Schlüssel</label><input type="password" data-ref="stGemKey" placeholder="AIza…" autocomplete="off" spellcheck="false"></div>
          <div class="c s" style="flex-basis:220px"><label class="l">Modell</label><input type="text" data-ref="stGemModel" list="mdqtGemModels" placeholder="gemini-flash-latest (Standard)">
            <datalist id="mdqtGemModels"><option value="gemini-flash-latest"><option value="gemini-flash-lite-latest"><option value="gemini-2.5-flash"><option value="gemini-2.5-flash-lite"></datalist></div>
        </div>
        <div class="tfoot" style="justify-content:flex-start"><button type="button" class="btn sm" data-ref="stGemTest">Verbindung testen</button><span class="hint" data-ref="stGemMsg"></span></div>
        </div>
        <h4>Copilot</h4>
        <div class="hint">Der Knopf ✨ im Editor kopiert den Text samt Anweisung und öffnet Copilot. Dort senden, die Antwort kopieren und mit „📋 Antwort einfügen“ übernehmen. Der Text geht dabei an Microsoft Copilot – nur nutzen, wenn das für Kundendaten erlaubt ist.</div>
        <div class="row" style="margin-top:4px">
          <div class="c" style="flex-basis:340px"><label class="l">Copilot-Adresse</label><input type="text" data-ref="stAiUrl" placeholder="https://m365.cloud.microsoft/chat"></div>
        </div>
        <div class="hint">Mit Arbeitskonto: <code>https://m365.cloud.microsoft/chat</code> · privat: <code>https://copilot.microsoft.com</code></div>
        <div class="row" style="margin-top:4px">
          <div class="c" style="flex-basis:340px"><label class="l">Copilot öffnen</label><select data-ref="stAiOpen">
            <option value="reuse">Immer derselbe Chat (Copilot-Tab bleibt offen)</option><option value="new">Jedes Mal ein neuer Chat in einem neuen Tab</option>
            <option value="none">Nicht öffnen – nur kopieren (in einen offenen Chat einfügen)</option></select></div>
        </div>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stAiBar"> Leiste „✨ Copilot … Antwort einfügen“ unten anzeigen <span class="hint">(sonst nur ✨ → „📋 Antwort einfügen“)</span></label>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stAiPrefill"> Text zusätzlich über die Adresse übergeben (falls Copilot ihn dann schon eingetragen hat)</label>
        <h4>Kurzbefehle (immer derselbe Chat oder ein eigener Agent)</h4>
        <div class="hint">Copilot lernt die Vorlagen einmal; danach kopiert die Werkbank nur noch den Kurzbefehl (z. B. <code>#K</code>) und den Text.<br>
          <b>Eigener Agent</b> (M365 Copilot → Agent erstellen): „Für Agent kopieren“, als <i>Anweisungen</i> des Agents einfügen und die Adresse des Agents oben als Copilot-Adresse eintragen – dann kennt jeder neue Chat die Kurzbefehle.<br>
          <b>Ein offener Chat:</b> „Für Chat kopieren“, im Chat einfügen und senden (Antwort „Bereit“), oben „Nicht öffnen – nur kopieren“ wählen.<br>
          Nach Änderungen an den Vorlagen den Einrichtungstext erneut senden bzw. im Agent aktualisieren.</div>
        <label class="chk" style="display:flex;margin-top:6px"><input type="checkbox" data-ref="stAiShort"> Kurzbefehle verwenden (der Chat bzw. Agent ist eingerichtet)</label>
        <div class="tfoot"><button type="button" class="btn sm" data-ref="stAiSetupAgent" title="Als Anweisungen eines Copilot-Agents">📋 Für Agent kopieren</button>
          <button type="button" class="btn sm sec" data-ref="stAiSetup" title="Als erste Nachricht in einem Copilot-Chat">📋 Für Chat kopieren</button><span class="hint" data-ref="stAiSetupMsg"></span></div>
        <h4>Vorlagen im ✨-Menü</h4>
        <div class="hint">Name (erscheint im Menü), Kurzbefehl und Anweisung an Copilot. Der Text wird hinten angehängt – oder dort eingesetzt, wo <code>{text}</code> steht. Ohne Kurzbefehl gilt #1, #2 … Änderungen werden sofort gespeichert.</div>
        <div data-ref="stAiList"></div>
        <div class="tfoot"><button type="button" class="btn sm sec" data-ref="stAiAdd">＋ Vorlage hinzufügen</button>
          <button type="button" class="btn sm sec" data-ref="stAiReset">Standard-Vorlagen wiederherstellen</button></div>
        </details>
        <details class="card set" data-set="dict"><summary>Diktieren (Spracheingabe)</summary>
        <div class="hint">Der Knopf 🎤 an Kommentar, Beschreibung, Betreff, Signatur und Textbausteinen startet das Diktat; ein zweiter Klick oder Esc beendet es. Der Text landet an der Einfügemarke.
          Es wird die Spracherkennung des Browsers genutzt (Chrome oder Edge). <b>Dabei schickt der Browser die Sprachaufnahme an seinen Anbieter</b> (Chrome: Google, Edge: Microsoft) – bitte keine vertraulichen Daten diktieren, wenn das nicht erlaubt ist.</div>
        <div class="row" style="margin-top:6px;align-items:center">
          <div class="c s" style="flex-basis:200px"><label class="l">Sprache</label><select data-ref="stDictLang"><option value="de-DE">Deutsch (Deutschland)</option><option value="de-AT">Deutsch (Österreich)</option><option value="de-CH">Deutsch (Schweiz)</option><option value="en-US">Englisch (USA)</option><option value="en-GB">Englisch (UK)</option></select></div>
        </div>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stDictCmd"> Sprachbefehle: „Punkt“, „Komma“, „Doppelpunkt“, „Fragezeichen“, „Ausrufezeichen“, „neue Zeile“, „neuer Absatz“</label>
        <label class="chk" style="display:flex;margin-top:4px"><input type="checkbox" data-ref="stDictShow"> Mikrofon-Knopf 🎤 anzeigen</label>
        </details>
        <details class="card set" data-set="sig"><summary>Signatur &amp; Textbausteine</summary>
        <div class="hint">Wird bei „Als Mail senden“ automatisch angehängt (abschaltbar) und steht im Editor unter „✍ Signatur“ bereit. Einfügen aus Outlook inkl. Logo per Strg+V möglich.</div>
        <div class="rte" contenteditable="true" spellcheck="true" lang="de" data-ref="stSig" style="margin-top:6px;font-family:Arial;font-size:10pt"></div>
        <label class="chk"><input type="checkbox" data-ref="stAuto"> Signatur bei neuen Mails automatisch anhängen</label>
        <h4>Eigene Textbausteine</h4>
        <div data-ref="stBlocks"></div>
        <button class="btn sm sec" data-ref="stAdd" style="margin-top:6px">＋ Baustein hinzufügen</button>
        <label class="chk" style="display:flex;margin-top:10px"><input type="checkbox" data-ref="stMd"> Textbausteine aus MultiData zusätzlich anbieten</label>
        <div style="margin-top:12px"><button class="btn" data-ref="stSave">Einstellungen speichern</button></div>
        <div class="msg" data-ref="stMsg"></div>

        </details>
        <details class="card set" data-set="topics"><summary>Themen (Betreff-Stichwörter)</summary>
        <div class="hint">Tickets, deren Betreff eines der Stichwörter enthält, gehören zum Thema – z. B. „Wartung“: <i>Wartungswoche; Wartung; Patchday</i>. Groß-/Kleinschreibung egal. In der Suche: Filter „Thema“ und Ansicht „Gruppieren nach Thema“. Passt ein Betreff zu mehreren Themen, zählt das obere. Änderungen werden sofort gespeichert.</div>
        <div data-ref="stTopics" style="margin-top:6px"></div>
        <button class="btn sm sec" data-ref="stTopicAdd" style="margin-top:6px">＋ Thema hinzufügen</button>
        </details>
        <details class="card set" data-set="intern"><summary>Internes Zeiten-Ticket</summary>
        <div class="hint">Monatliches internes Ticket für übrige Zeit (z. B. „Zeiten LE NOV 26“). Im Zeiten-Tab lässt sich der Rest eines Tages als Kommentar ohne Text darauf buchen – immer auf das Ticket des jeweiligen Monats.</div>
        <div class="row" style="margin-top:4px">
          <div class="c s" style="flex-basis:90px"><label class="l">Kürzel</label><input type="text" data-ref="itK" placeholder="z. B. LE"></div>
          <div class="c" style="flex-basis:220px"><label class="l">Betreff-Muster <span class="hint">{K} Kürzel · {MON} Monat · {YY} Jahr</span></label><input type="text" data-ref="itPat"></div>
          <div class="c sug" style="flex-basis:260px"><label class="l">Firma für neue Tickets</label><input type="text" data-ref="itFirm" autocomplete="off" placeholder="Firma suchen (mind. 3 Zeichen) …"><div class="results" data-ref="itFirmRes" style="display:none"></div></div>
        </div>
        <div class="row" style="margin-top:6px;align-items:flex-end">
          <div class="c s" style="flex-basis:150px"><label class="l" data-ref="itCurL">Ticket aktueller Monat</label><input type="text" data-ref="itCur" placeholder="Ticket-Nr."></div>
          <button class="btn sm sec" data-ref="itFind" title="Ticket mit passendem Betreff suchen">🔍 Suchen</button>
          <button class="btn sm" data-ref="itNew">＋ Neues Ticket anlegen</button>
          <span class="hint" data-ref="itInfo" style="flex:1"></span>
        </div>
        <div class="hint" style="margin-top:4px">Neues Ticket: Firma wie oben, Priorität „Niedrig“, Status „Warten intern“, keine Benachrichtigungen, Bearbeiter = ich. Das Ticket des Vormonats wird dabei per QuickClose geschlossen.</div>
        <div class="msg" data-ref="itMsg"></div>

        </details>
        <details class="card set" data-set="personio"><summary>Personio</summary>
        <div class="row" style="align-items:flex-end">
          <div class="c" style="flex-basis:340px"><label class="l">Personio-Adresse <span class="hint">für „⟳ Aus Personio holen“ im Zeiten-Tab</span></label><input type="text" data-ref="stPUrl" placeholder="${CFG.personioUrl}"></div>
        </div>
        <div class="msg" data-ref="stPMsg"></div>

        </details>
        <details class="card set" data-set="team"><summary>Team-Konfiguration (Abrechenbarkeit)</summary>
        <div class="hint">Steuert nur den Vorschlag für die Checkbox „abrechenbar“ und die Gruppierung im Zeiten-Tab. Änderungen werden sofort gespeichert.</div>
        <div style="margin-top:8px"><b>Nicht abrechenbar</b> <span class="hint">– Kunden mit Servicevertrag/Pauschale</span></div>
        <div data-ref="stNb"></div>
        <div style="margin-top:8px"><b>Intern</b> <span class="hint">– eigene Firmen; nie abrechenbar, im Zeiten-Tab als „Intern“</span></div>
        <div data-ref="stIn"></div>
        <label class="chk" style="display:flex;margin-top:8px"><input type="checkbox" data-ref="stOthers"> Alle anderen Kunden standardmäßig abrechenbar</label>
        <div class="row" style="margin-top:8px;align-items:center">
          <button class="btn sm sec" data-ref="stExport">⤓ Exportieren</button>
          <button class="btn sm sec" data-ref="stImport">⤒ Importieren …</button>
          <label class="chk" style="margin:0"><input type="checkbox" data-ref="stExpTpl"> Suchvorlagen und Themen mit exportieren</label>
          <input type="file" data-ref="stImportFile" accept=".json,application/json" style="display:none">
        </div>
        <div class="hint" style="margin-top:8px">Die exportierte Team-Datei (JSON) enthält die Kundenlisten und kann an Kolleg:innen weitergegeben werden.</div>
        <div class="msg" data-ref="stTeamMsg"></div>
        </details>
        <details class="card set" data-set="office"><summary>Office-Dateien (Word, Excel, PowerPoint, Visio)</summary>
        <div class="hint">„🖥 In Office öffnen“ lädt die Originaldatei herunter, der Browser öffnet sie im installierten Office. Damit das ohne weiteren Klick passiert, einmal je Dateityp „Dateien dieses Typs immer öffnen“ wählen – die Werkbank zeigt dazu beim ersten Öffnen eine kurze Anleitung. Änderungen werden nicht nach MultiData zurückgeschrieben.</div>
        <div class="row" style="margin-top:6px;align-items:center"><span class="hint" data-ref="oStatus" style="flex:1"></span>
          <button class="btn sm sec" data-ref="oReset">Hinweise wieder anzeigen</button></div>

        </details>
        <details class="card set" data-set="data"><summary>Lokale Daten</summary>
        <div class="hint">Signatur, Bausteine, Entwürfe, Filter, Personio-Zeiten, Posteingang und Protokoll liegen nur in diesem Browser (localStorage) – nichts davon wird in MultiData oder anderswo gespeichert.</div>
        <button class="btn sm warn" data-ref="stWipe" style="margin-top:6px">Alle Werkbank-Daten in diesem Browser löschen</button>
        </details>
      </section>

      <!-- PROTOKOLL -->
      <section data-tab="log">
        <div class="row" style="align-items:center"><span class="hint" style="flex:1">Alle Änderungen, die über die Werkbank gemacht wurden (nur in diesem Browser gespeichert). Ticketnummern sind anklickbar (Mittelklick: neuer Tab).</span>
          <div class="c s" style="flex-basis:220px"><input type="text" data-ref="logFilter" placeholder="Filtern (Text oder Ticket-Nr.) …"></div>
          <button class="btn sm sec" data-ref="logClear">Protokoll leeren</button></div>
        <div data-ref="logView"></div>
      </section>
    </div>`;
  document.body.appendChild(panel);

  const $ = (ref, root = panel) => root.querySelector(`[data-ref="${ref}"]`);
  const el = (tag, attrs = {}, html = '') => { const e = document.createElement(tag); Object.assign(e, attrs); if (html) e.innerHTML = html; return e; };
  // Pop-up-Meldungen unten im Panel: bleiben sichtbar, egal wie weit man im Ticket gescrollt hat.
  // Klick schließt; gleiche Meldung erneut → Zeit wird verlängert statt doppelt angezeigt.
  const toastBox = el('div', { className: 'toasts' });
  panel.appendChild(toastBox);
  // --- Meldungen und Leisten frei verschiebbar: am Griff ⠿ ziehen, Doppelklick = Standardplatz ---
  // Position je Bereich als Anteil der Fenstergröße (bleibt beim Ändern der Größe passend)
  const POS_KEY = 'mdqt.notifyPos';
  function applyPos(node, name) {
    const p = store.get(POS_KEY, {})[name];
    if (!p) { Object.assign(node.style, { left: '', top: '', bottom: '', transform: '' }); node.classList.remove('moved'); return; }
    const pw = panel.clientWidth, ph = panel.clientHeight, w = node.offsetWidth || 320, h = node.offsetHeight || 40;
    Object.assign(node.style, { left: Math.max(0, Math.min(pw - w, p.x * pw)) + 'px', top: Math.max(0, Math.min(ph - h, p.y * ph)) + 'px', bottom: 'auto', transform: 'none' });
    node.classList.add('moved');
  }
  function gripFor(node, name, onDrag = null) {
    const g = el('span', { className: 'grip', textContent: '⠿', title: 'Ziehen: Meldungen verschieben · Doppelklick: zurück an den Standardplatz' });
    g.addEventListener('click', e => e.stopPropagation());
    g.addEventListener('dblclick', e => { e.stopPropagation(); const all = store.get(POS_KEY, {}); delete all[name]; store.set(POS_KEY, all); applyPos(node, name); });
    g.addEventListener('mousedown', e => {
      e.preventDefault(); e.stopPropagation();
      if (onDrag) onDrag(true);
      const pr = panel.getBoundingClientRect(), nr = node.getBoundingClientRect(), dx = e.clientX - nr.left, dy = e.clientY - nr.top;
      const move = ev => {
        const x = Math.max(0, Math.min(pr.width - nr.width, ev.clientX - pr.left - dx)), y = Math.max(0, Math.min(pr.height - nr.height, ev.clientY - pr.top - dy));
        Object.assign(node.style, { left: x + 'px', top: y + 'px', bottom: 'auto', transform: 'none' }); node.classList.add('moved');
      };
      const up = () => {
        document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); document.body.style.userSelect = '';
        const r = node.getBoundingClientRect();
        store.set(POS_KEY, { ...store.get(POS_KEY, {}), [name]: { x: (r.left - pr.left) / pr.width, y: (r.top - pr.top) / pr.height } });
        if (onDrag) onDrag(false);
      };
      document.body.style.userSelect = 'none';
      document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
    });
    return g;
  }
  let toastDragging = false;
  function toast(text, kind = 'err', ms = kind === 'err' ? 9000 : 6000) {
    const t = String(text || '').replace(/^\s*[✖⚠]\s*/, '').trim();
    if (!t) return;
    let n = [...toastBox.children].find(x => x.dataset.t === t);
    if (!n) {
      n = el('div', { className: 'toast ' + kind, role: 'alert', title: 'Klicken zum Schließen' });
      n.dataset.t = t;
      // Griff verschiebt den ganzen Meldungsbereich; während des Ziehens verschwindet keine Meldung
      n.append(gripFor(toastBox, 'toasts', d => { toastDragging = d; if (!d) [...toastBox.children].forEach(x => x._restart && x._restart()); }),
        el('span', { textContent: (kind === 'err' ? '✖ ' : kind === 'ok' ? '✔ ' : '⚠ ') + t }), el('b', { textContent: '×' }));
      n.addEventListener('click', () => n.remove());
      toastBox.appendChild(n);
      while (toastBox.children.length > 3) toastBox.firstChild.remove();
    }
    n._restart = () => { clearTimeout(n._timer); n._timer = setTimeout(() => { if (toastDragging) n._restart(); else n.remove(); }, ms); };
    n._restart();
    applyPos(toastBox, 'toasts');
    return n;
  }
  const msg = (ref, text, kind = '') => {
    const m = $(ref); m.textContent = text; m.className = 'msg ' + kind;
    if (kind === 'err') toast(text, 'err');
  };
  const ui = { tab: 'search', ticket: null, comments: [], firm: null, editing: new Set(), sort: { key: 'SID', desc: true }, lastResult: null };

  // Zweistufige Bestätigung (statt Browser-Dialog, der MultiData blockieren würde)
  // label kann eine Funktion sein (z. B. Zusammenfassung „Mail an …“); wirft sie, wird der Fehler gemeldet und nicht scharf geschaltet.
  function confirmBtn(btn, label, fn, onError, ms = 4000) {
    let armed = false, timer, orig;
    btn.addEventListener('click', async ev => {
      ev.stopPropagation();
      if (!armed) {
        let l;
        try { l = typeof label === 'function' ? label() : label; } catch (e) { if (onError) onError(e); return; }
        orig = btn.textContent; armed = true; btn.textContent = l;
        timer = setTimeout(() => { armed = false; btn.textContent = orig; }, ms);
        return;
      }
      clearTimeout(timer); armed = false; btn.textContent = orig; btn.disabled = true;
      try { await fn(); } finally { btn.disabled = false; }
    });
  }
  // Auf-/Zugeklappt-Zustände dauerhaft speichern. Gespeichert wird nur, was der Nutzer selbst umschaltet
  // (programmatisches Öffnen, z. B. bei „Antworten“, ändert die gespeicherte Vorliebe nicht).
  const SECTIONS = CFG.store.sections;
  const secGet = (name, def) => { const v = store.get(SECTIONS, {})[name]; return v === undefined ? def : v; };
  const secSet = (name, v) => { const s = store.get(SECTIONS, {}); s[name] = v; store.set(SECTIONS, s); };
  function persistDetails(det, name, def) {
    det.open = secGet(name, def);
    det.querySelector('summary').addEventListener('click', () => setTimeout(() => secSet(name, det.open), 0));
    return det;
  }
  // Einmalige Anleitung je Dateityp: „Dateien dieses Typs immer öffnen“ im Browser einstellen
  function showOfficeHint(card, ext) {
    card.querySelector('.ohint')?.remove();
    const box = el('div', { className: 'warnbox ohint' });
    box.innerHTML = `<b>Einmalig einrichten:</b> Damit sich .${esc(ext)}-Dateien künftig direkt in Office öffnen, ohne Klick auf den Download: <span></span>
      <div class="row" style="margin-top:6px;gap:6px"><button class="btn sm" data-o="done">Erledigt</button><button class="btn sm sec" data-o="all">Nicht mehr anzeigen</button></div>`;
    box.querySelector('span').textContent = officeHowTo(ext);
    box.querySelector('[data-o=done]').addEventListener('click', () => { const a = officeAck(); if (!a.ext.includes(ext)) a.ext.push(ext); store.set(OFFICE_ACK, a); box.remove(); });
    box.querySelector('[data-o=all]').addEventListener('click', () => { store.set(OFFICE_ACK, { ...officeAck(), all: true }); box.remove(); });
    card.open = true; card.appendChild(box);
    box.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }
  // Kommentare: globaler Standard (alle auf/zu) + einzelne Abweichungen je Kommentar
  const COMMENTS = CFG.store.comments;
  const commentCollapsed = sid => { const c = store.get(COMMENTS, { all: false, ov: {} }); return c.ov[sid] ?? c.all; };
  function setCommentCollapsed(sid, v) {
    const c = store.get(COMMENTS, { all: false, ov: {} });
    if (v === c.all) delete c.ov[sid]; else c.ov[sid] = v;
    const keys = Object.keys(c.ov); if (keys.length > 3000) keys.slice(0, keys.length - 3000).forEach(k => delete c.ov[k]);
    store.set(COMMENTS, c);
  }
  const setAllComments = v => store.set(COMMENTS, { all: v, ov: {} });

  async function busy(btn, fn) { btn.disabled = true; try { return await fn(); } finally { btn.disabled = false; } }

  // Vorschlagsliste unter einem Eingabefeld. source(q) → [{ value, label }].
  // token=true: mehrere Werte mit „;“ – ergänzt wird immer der letzte Eintrag (für Mail-Empfänger).
  function attachSuggest(input, box, source, { onPick = null, token = false, max = 40, delay = 150 } = {}) {
    let items = [], idx = -1, timer;
    // Ohne eigene Eingabe (Feld zeigt nur den gewählten Wert) → alle Vorschläge zeigen
    // token-Modus: ist der letzte Eintrag schon eine vollständige Adresse, wird ein weiterer Empfänger vorgeschlagen (nicht ersetzt)
    const lastTok = () => input.value.split(';').pop().trim();
    const complete = () => token && validMail(lastTok());
    const current = () => token ? (complete() ? '' : lastTok()) : (input.dataset.typed ? input.value.trim() : '');
    const hide = () => { box.style.display = 'none'; idx = -1; };
    const mark = () => [...box.children].forEach((d, i) => d.style.background = i === idx ? 'var(--mq-accent-soft)' : '');
    async function show() {
      let list = [];
      try { list = (await source(current().toLowerCase())).slice(0, max); } catch { list = []; }
      items = list; idx = -1; box.innerHTML = '';
      if (!list.length || document.activeElement !== input) { hide(); return; }
      list.forEach((it, i) => { const d = el('div'); d.textContent = it.label; d.addEventListener('mousedown', e => { e.preventDefault(); pick(i); }); box.appendChild(d); });
      box.style.display = '';
    }
    function pick(i) {
      const it = items[i]; if (!it) return;
      if (token) {
        const parts = input.value.split(';');
        if (complete()) parts.push(it.value); else parts[parts.length - 1] = it.value;
        input.value = parts.map(s => s.trim()).filter(Boolean).join('; ') + '; ';
        input.focus(); show();
      } else { hide(); delete input.dataset.typed; if (onPick) onPick(it); }
    }
    input.addEventListener('input', () => { input.dataset.typed = '1'; clearTimeout(timer); timer = setTimeout(show, delay); });
    input.addEventListener('focus', show);
    input.addEventListener('blur', () => setTimeout(() => { hide(); delete input.dataset.typed; }, 150));
    input.addEventListener('keydown', e => {
      if (box.style.display === 'none') return;
      if (e.key === 'ArrowDown') { idx = Math.min(items.length - 1, idx + 1); mark(); e.preventDefault(); }
      else if (e.key === 'ArrowUp') { idx = Math.max(0, idx - 1); mark(); e.preventDefault(); }
      else if (e.key === 'Enter' && idx >= 0) { pick(idx); e.preventDefault(); e.stopPropagation(); }
      else if (e.key === 'Escape') hide();
    });
  }
  // Feld, das einen gewählten Wert hält (Bearbeiter, Firma): Tippen sucht, Verlassen ohne Auswahl zeigt wieder den gewählten Wert
  function pickField(input, box, source, { label, onPick, delay } = {}) {
    attachSuggest(input, box, source, { delay, onPick: async it => { await onPick(it); input.value = label(); } });
    input.value = label();
    input.addEventListener('focus', () => input.select());
    input.addEventListener('blur', () => setTimeout(() => { if (document.activeElement !== input) input.value = label(); }, 200));
  }
  const userSource = (extra = []) => async q => {
    const users = await loadUsers();
    const hit = users.filter(u => !q || u.id.toLowerCase().includes(q) || u.name.toLowerCase().includes(q))
      .map(u => ({ value: u.id, label: `${u.name} (${u.id})${u.abt ? ' · ' + u.abt : ''}` }));
    return [...extra.filter(x => !q || x.label.toLowerCase().includes(q)), ...hit];
  };

  // --- Tabs / Öffnen ---
  const TAB_NAMES = { dash: 'Übersicht', inbox: 'Inbox', search: 'Suche', ticket: 'Ticket', times: 'Zeiten', new: 'Neues Ticket', drafts: 'Entwürfe', log: 'Protokoll', settings: 'Einstellungen' };
  function showTab(tab) {
    ui.tab = tab;
    panel.querySelectorAll('.hdr .tab, section').forEach(x => x.classList.toggle('active', x.dataset.tab === tab));
    if (tab === 'log') renderLog();
    if (tab === 'new') { renderRecent(); restoreNewDraft(); fillNewSelects(); }
    if (tab === 'inbox') renderInbox();
    if (tab === 'drafts') renderDrafts();
    if (tab === 'settings') renderSettings();
    if (tab === 'times') {
      // Beim ersten Öffnen automatisch die aktuelle Woche laden
      if (!ui.timesAuto) { ui.timesAuto = true; ui.timesStale = false; setWeek(weekStart(todayStr())); }
      else { renderTimes(); renderInternInfo(); if (ui.timesStale && tm.data) { ui.timesStale = false; runTimes(); } }
    }
    if (tab === 'search' && ui.searchStale) { ui.searchStale = false; runSearch(true); }
    if (tab === 'search' && ui.facetsStale) scheduleFacets();
    if (tab === 'dash') dashShow();
    if (ui.ltEdit && ui.ltEdit !== tab) ltEditEnd();
    $('ltBtn').style.display = ltPages()[tab] ? '' : 'none';
    if (ltPages()[tab]) ltApply(tab);
    setRoute(); updateTitle();
  }
  panel.querySelectorAll('.hdr .tab').forEach(b => b.addEventListener('click', () => showTab(b.dataset.tab)));
  function toggle() {
    if (panel.classList.contains('app')) return; // im App-Modus immer offen
    panel.classList.toggle('open');
    if (panel.classList.contains('open') && !ui.initDone) init();
    else if (panel.classList.contains('open') && ui.tab === 'search' && ui.facetsStale) scheduleFacets();
  }
  fab.addEventListener('click', toggle);
  $('close').addEventListener('click', toggle);
  document.addEventListener('keydown', e => { if (e.altKey && (e.key === 'q' || e.key === 'Q')) { e.preventDefault(); toggle(); } });

  // --- Fenster verschieben (Kopfzeile ziehen) und Größe ändern (Ränder/Ecken) – Position & Größe werden gespeichert ---
  function applyGeom(g) {
    if (!g) return;
    const w = Math.max(480, Math.min(g.w, window.innerWidth)), h = Math.max(320, Math.min(g.h, window.innerHeight));
    const x = Math.max(100 - w, Math.min(g.x ?? (window.innerWidth - w - 12), window.innerWidth - 100));
    const y = Math.max(0, Math.min(g.y ?? 56, window.innerHeight - 40));
    Object.assign(panel.style, { width: w + 'px', height: h + 'px', left: x + 'px', top: y + 'px', right: 'auto', bottom: 'auto' });
  }
  const saveGeom = () => { const r = panel.getBoundingClientRect(); store.set(CFG.store.size, { x: Math.round(r.left), y: Math.round(r.top), w: Math.round(r.width), h: Math.round(r.height) }); };
  applyGeom(store.get(CFG.store.size, null));
  window.addEventListener('resize', () => { if (store.get(CFG.store.size, null)) applyGeom(store.get(CFG.store.size, null)); });
  function dragWith(e, fn) {
    if (panel.classList.contains('full') || panel.classList.contains('app')) return;
    e.preventDefault();
    const r = panel.getBoundingClientRect(), x0 = e.clientX, y0 = e.clientY;
    const move = ev => applyGeom(fn(r, ev.clientX - x0, ev.clientY - y0));
    const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); document.body.style.userSelect = ''; saveGeom(); };
    document.body.style.userSelect = 'none';
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  }
  panel.querySelectorAll('[data-rz]').forEach(hd => hd.addEventListener('mousedown', e => {
    const m = hd.dataset.rz;
    dragWith(e, (r, dx, dy) => ({
      x: m.includes('l') ? r.left + dx : r.left, y: r.top,
      w: m.includes('l') ? r.width - dx : m.includes('r') ? r.width + dx : r.width,
      h: m.includes('b') ? r.height + dy : r.height,
    }));
  }));
  // Verschieben über die Kopfzeile (nicht über Tabs/Knöpfe); Doppelklick = Vollbild
  const hdr = panel.querySelector('.hdr');
  hdr.style.cursor = 'move';
  hdr.addEventListener('mousedown', e => {
    if (e.target.closest('button')) return;
    dragWith(e, (r, dx, dy) => ({ x: r.left + dx, y: r.top + dy, w: r.width, h: r.height }));
  });
  hdr.addEventListener('dblclick', e => { if (!e.target.closest('button')) panel.classList.toggle('full'); });
  $('full').addEventListener('click', () => panel.classList.toggle('full'));

  // --- App-Modus und mehrere Tabs ---
  // Adresse …/mdweb/rwi/HOME/0#werkbank[/ticket/123 | /search | /times …] öffnet die Werkbank als eigene Seite.
  // Modus und Ansicht werden pro Tab gemerkt (bleibt bei F5, auch wenn MultiData die Adresse umschreibt).
  const parseRoute = h => { const m = String(h || '').match(/^#werkbank(?:\/([a-z]+)(?:\/(\d+))?)?/); return m ? { tab: m[1] || null, sid: m[2] || null } : null; };
  const urlRoute = parseRoute(START_HASH);
  if (urlRoute) { tabStore.set('app', true); tabStore.set('route', urlRoute); }
  const appMode = tabStore.get('app', false) || new URLSearchParams(location.search).has('werkbank');
  const appUrl = r => location.origin + '/mdweb/rwi/HOME/0' + CFG.appHash + (r && r.tab ? '/' + r.tab + (r.sid ? '/' + r.sid : '') : '');
  // Links in der Werkbank sind echte Links auf die Werkbank-Adresse:
  //   Linksklick       → onLeft (meist: im aktuellen Tab öffnen)
  //   Mittelklick, Strg/⌘+Klick → Browser öffnet einen neuen Werkbank-Tab im Hintergrund (kein Tab-Wechsel)
  function wbLink(a, route, onLeft) {
    a.href = appUrl(route); a.dataset.wb = '1';
    a.addEventListener('click', e => {
      if (e.ctrlKey || e.metaKey || e.shiftKey) { e.stopPropagation(); return; }
      e.preventDefault();
      if (onLeft) { e.stopPropagation(); onLeft(e); }
    });
    return a;
  }
  // Ganze Tabellenzeile als Link: Zelleninhalte werden in Links verpackt, damit auch der Mittelklick überall greift
  function wbRow(tr, route, onLeft) {
    for (const td of tr.children) {
      const a = el('a', { className: 'rl' });
      while (td.firstChild) a.appendChild(td.firstChild);
      td.classList.add('l'); td.appendChild(a); wbLink(a, route, null);
    }
    tr.addEventListener('click', e => { if (!(e.ctrlKey || e.metaKey || e.shiftKey)) onLeft(e); });
  }
  const ticketRoute = sid => ({ tab: 'ticket', sid: String(sid) });
  // „In MultiData öffnen“: neuer Tab mit MultiData, dort wird das Ticket über die MultiData-Navigation geöffnet
  const mdTicketUrl = sid => location.origin + '/mdweb/rwi/HOME/0#mdopen/' + Number(sid);
  // Originale MultiData-Adresse eines Tickets (zum Weitergeben): …/mdweb/rwi/MDERRDA/%7B%22SID%22:808626%7D
  const mdShareUrl = sid => location.origin + '/mdweb/rwi/MDERRDA/' + encodeURIComponent(JSON.stringify({ SID: Number(sid) })).replace(/%3A/gi, ':');
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); return; } catch { /* Fallback unten */ }
    const ta = Object.assign(document.createElement('textarea'), { value: text }); ta.style.cssText = 'position:fixed;left:-9999px;top:0';
    document.body.appendChild(ta); ta.select();
    const ok = document.execCommand('copy'); ta.remove();
    if (!ok) throw new Error('Zwischenablage nicht verfügbar');
  }
  const mdOpen = (START_HASH.match(/^#mdopen\/(\d+)/) || [])[1];
  if (mdOpen) {
    try { history.replaceState(history.state, '', location.pathname + location.search); } catch { /* ignore */ }
    const t0 = Date.now();
    (function waitNav() {
      if (typeof window.navWI === 'function') return setTimeout(() => window.navWI('MDERRDA', JSON.stringify({ SID: Number(mdOpen) })), 300);
      if (Date.now() - t0 > 30000) { location.href = `/mdweb/rwi/MDERRDA/${encodeURIComponent(JSON.stringify({ SID: Number(mdOpen) }))}`; return; }
      setTimeout(waitNav, 250);
    })();
  }
  // Neuen Werkbank-Tab öffnen (Vordergrund). Filter werden über das sessionStorage mitgegeben, das der Browser beim Öffnen kopiert.
  function openInNewTab(route, { filters = null } = {}) {
    const keep = { app: tabStore.get('app', false), route: tabStore.get('route', null), filters: tabStore.get('filters', null) };
    tabStore.set('app', true); tabStore.set('route', route); if (filters) tabStore.set('filters', filters);
    window.open(appUrl(route), '_blank');
    tabStore.set('app', keep.app); tabStore.set('route', keep.route);
    if (filters) keep.filters ? tabStore.set('filters', keep.filters) : tabStore.del('filters');
  }
  const currentRoute = () => ({ tab: ui.tab, sid: ui.tab === 'ticket' && ui.ticket ? String(ui.ticket.SID) : null });
  function setRoute() {
    if (!appMode) return;
    const r = currentRoute(); tabStore.set('route', r);
    try { history.replaceState(history.state, '', appUrl(r)); } catch { /* ignore */ }
  }

  // ================= LAYOUT: Kacheln frei anordnen (Übersicht, Inbox, Suche, Ticket) =================
  // Je Seite ein Raster (Spalten, Zeilenhöhe, Abstand). Jede Kachel hat Position und Größe in Rasterzellen; „auto“ = Höhe wächst
  // mit dem Inhalt, sonst feste Höhe mit eigenem Scrollen; „full“ = ganze Breite und so hoch wie der sichtbare Bereich.
  // Ohne gespeichertes Layout bleibt alles wie gewohnt. Im Bearbeiten-Modus liegen über jeder Kachel Griff und Größen-Ecke.
  function ltPages() {
    const sec = p => panel.querySelector(`section[data-tab=${p}]`), tv = () => $('tView');
    return {
      dash: { dflt: () => ({ mode: 'cols', ncols: 3, widths: [1, 2.2, 1], gap: 12, columns: [['rem', 'upd'], ['mine'], ['new']], sizes: {} }),
        anchor: () => sec('dash').querySelector('.dgrid'), tiles: () => [['rem', $('rmTile'), '⏰ Erinnerungen'], ['upd', $('uTile'), '🔔 Ticket-Updates'],
        ['mine', sec('dash').querySelector('.dmain'), '🏠 Meine Tickets'], ['new', sec('dash').querySelector('.dside'), '🆕 Neue Tickets']] },
      inbox: { anchor: () => sec('inbox').querySelector('.lt-anchor'), tiles: () => [['filter', sec('inbox').querySelector('[data-lt=filter]'), '⚙ Filter'], ['list', sec('inbox').querySelector('[data-lt=list]'), '📥 Liste']] },
      search: { anchor: () => sec('search').querySelector('.lt-anchor'), tiles: () => [['filter', sec('search').querySelector('[data-lt=filter]'), '⚙ Filter'], ['results', sec('search').querySelector('[data-lt=results]'), '📋 Ergebnisse']] },
      ticket: { anchor: () => tv().querySelector('[data-ref=tGrid]'), tiles: () => [['data', tv().querySelector('.t-data'), '🎫 Ticketdaten'], ['over', tv().querySelector('.t-over'), '📇 Übersicht & Kontakt'],
        ['desc', tv().querySelector('.t-desc'), '📄 Beschreibung'], ['att', tv().querySelector('.t-att'), '📎 Anhänge'], ['add', tv().querySelector('.t-add'), '✍ Kommentar, Zeit oder Mail'],
        ['com', tv().querySelector('.tcom'), '💬 Kommentare / Verlauf']] },
    };
  }
  const LT_NAMES = { dash: 'Übersicht', inbox: 'Inbox', search: 'Suche', ticket: 'Ticket' };
  const ltKey = p => 'mdqt.layout.' + p;
  const ltGet = p => store.get(ltKey(p), null) || (ltPages()[p] && ltPages()[p].dflt ? ltPages()[p].dflt() : null);
  const ltSet = (p, v) => store.set(ltKey(p), v);
  const ltHit = (a, b) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
  // Überlappungen auflösen: die bewegte Kachel bleibt, andere rutschen nur so weit nach unten wie nötig (sonst bleibt alles, wo es ist)
  function ltResolve(tiles, moved = null) {
    const out = {}, placed = [];
    if (moved && tiles[moved]) { out[moved] = tiles[moved]; placed.push(tiles[moved]); }
    const ids = Object.keys(tiles).filter(k => k !== moved).sort((a, b) => tiles[a].y - tiles[b].y || tiles[a].x - tiles[b].x);
    for (const k of ids) {
      const t = { ...tiles[k] }; let o;
      while ((o = placed.find(q => ltHit(q, t)))) t.y = o.y + o.h;
      placed.push(t); out[k] = t;
    }
    return out;
  }
  const ltBottom = tiles => Math.max(0, ...Object.values(tiles).map(t => t.y + t.h));
  const ltViewH = () => Math.max(240, panel.querySelector('.body').clientHeight - 24);
  const ltFullRows = lay => Math.ceil((ltViewH() + lay.gap) / (lay.rowH + lay.gap));
  // Startlayout aus der aktuellen Anordnung messen (sieht danach genauso aus wie vorher)
  function ltMeasure(p, cols = 12, rowH = 20, gap = 12) {
    const list = ltPages()[p].tiles().filter(([, e]) => e);
    const vis = list.filter(([, e]) => e.getClientRects().length && e.getBoundingClientRect().height > 0), rs = vis.map(([, e]) => e.getBoundingClientRect());
    const tiles = {};
    if (rs.length) {
      const L = Math.min(...rs.map(r => r.left)), T = Math.min(...rs.map(r => r.top)), W = Math.max(...rs.map(r => r.right)) - L, cw = (W - (cols - 1) * gap) / cols;
      vis.forEach(([id], i) => {
        const r = rs[i], x = Math.min(cols - 1, Math.max(0, Math.round((r.left - L) / (cw + gap))));
        tiles[id] = { x, y: Math.max(0, Math.round((r.top - T) / (rowH + gap))), w: Math.max(1, Math.min(cols - x, Math.round((r.width + gap) / (cw + gap)))),
          h: Math.max(2, Math.round((r.height + gap) / (rowH + gap))), auto: true };
      });
    }
    for (const [id] of list) if (!tiles[id]) tiles[id] = { x: 0, y: ltBottom(tiles), w: cols, h: 4, auto: true };
    return { cols, rowH, gap, tiles: ltResolve(tiles) };
  }
  function ltRestore(e) {
    if (e.__ltPh) { e.__ltPh.replaceWith(e); e.__ltPh = null; }
    e.__ltCell = null;
    e.classList.remove('lt', 'lt-fixed'); for (const k of ['gridColumn', 'gridRow', 'height', 'minHeight']) e.style[k] = '';
  }
  function ltApply(p) {
    const def = ltPages()[p]; if (!def) return;
    const anchor = def.anchor(); if (!anchor) return;
    const lay = ltGet(p), list = def.tiles().filter(([, e]) => e);
    const prev = anchor.previousElementSibling, host = prev && (prev.classList.contains('lgrid') || prev.classList.contains('lcols')) ? prev : null;
    if (!lay) {
      for (const [, e] of list) ltRestore(e);
      if (host) host.remove();
      anchor.classList.remove('lt-hidden');
      return;
    }
    if (lay.mode === 'cols') return ltApplyCols(p, anchor, lay, list, host);
    let grid = host && host.classList.contains('lgrid') ? host : null;
    if (!grid) { grid = el('div', { className: 'lgrid' }); anchor.before(grid); }
    anchor.classList.add('lt-hidden');
    const { cols, gap, rowH: rh } = lay, viewH = ltViewH(), edit = ui.ltEdit === p;
    grid.style.setProperty('--lt-cols', cols); grid.style.setProperty('--lt-gap', gap + 'px'); grid.style.setProperty('--lt-rowh', rh + 'px');
    let changed = false;
    for (const [id] of list) if (!lay.tiles[id]) { lay.tiles[id] = { x: 0, y: ltBottom(lay.tiles), w: cols, h: 6, auto: true }; changed = true; }
    if (changed) ltSet(p, lay);
    for (const [id, e, name] of list) {
      const L = lay.tiles[id], full = !!L.full, h = full ? ltFullRows(lay) : L.h;
      if (e.parentNode !== grid) { if (!e.__ltPh) { e.__ltPh = document.createComment('lt:' + id); e.before(e.__ltPh); } grid.appendChild(e); }
      e.classList.add('lt'); e.dataset.lt = id;
      const col = full ? '1 / -1' : `${Math.min(L.x, cols - 1) + 1} / span ${Math.max(1, Math.min(L.w, cols - Math.min(L.x, cols - 1)))}`, row = `${L.y + 1} / span ${h}`;
      e.style.gridColumn = col; e.style.gridRow = row;
      const px = full ? viewH : h * rh + (h - 1) * gap, fixed = full || !L.auto;
      e.style.height = fixed ? px + 'px' : ''; e.style.minHeight = fixed ? '' : px + 'px';
      e.classList.toggle('lt-fixed', fixed);
      // Bearbeiten: eigene Ebene im selben Rasterfeld (funktioniert auch bei eingeklappten oder ausgeblendeten Kacheln)
      let o = grid.querySelector(`:scope > .lto[data-for="${id}"]`);
      if (!edit) { if (o) o.remove(); continue; }
      if (!o) o = ltOverlay(p, id, name, grid);
      o.style.gridColumn = col; o.style.gridRow = row;
      o.querySelector('.ltn').textContent = '✥ ' + name + (e.getClientRects().length ? '' : ' (gerade ausgeblendet)');
      o.querySelector('.ltsz').textContent = full ? 'ganze Seite' : `${L.w} × ${L.h}`;
      o.querySelector('[data-a=auto]').textContent = L.auto ? '↕ Höhe: an Inhalt' : '↕ Höhe: fest';
      o.querySelector('[data-a=auto]').style.display = full ? 'none' : '';
      o.querySelector('[data-a=full]').textContent = full ? '⤡ Zurück' : '⛶ Ganze Seite';
    }
    grid.querySelectorAll(':scope > .lto').forEach(o => { if (!list.some(([id]) => id === o.dataset.for)) o.remove(); });
    if (host && host !== grid) host.remove(); // vorher Spalten-Layout
    grid.classList.toggle('ltedit', edit);
    if (edit) grid.style.setProperty('--lt-cw', ((grid.clientWidth - (cols - 1) * gap) / cols) + 'px');
  }

  // --- Spalten-Layout: n Spalten (Breite ziehbar), Kacheln untereinander; Höhe an Inhalt, fest oder „Spalte füllen“ ---
  function ltColsNorm(lay, list) {
    const ids = list.map(([id]) => id), n = lay.ncols;
    let cols = (lay.columns || []).slice(0, n).map(c => (c || []).filter(id => ids.includes(id)));
    while (cols.length < n) cols.push([]);
    for (const extra of (lay.columns || []).slice(n)) cols[n - 1].push(...(extra || []).filter(id => ids.includes(id)));
    const seen = new Set(); cols = cols.map(c => c.filter(id => !seen.has(id) && seen.add(id)));
    for (const id of ids) if (!seen.has(id)) cols[n - 1].push(id);
    let w = (lay.widths || []).slice(0, n).map(x => Number(x) > 0 ? Number(x) : 1); while (w.length < n) w.push(1);
    return { cols, w };
  }
  function ltApplyCols(p, anchor, lay, list, host) {
    const edit = ui.ltEdit === p, n = lay.ncols, viewH = ltViewH(), { cols, w } = ltColsNorm(lay, list), sizes = lay.sizes || {};
    let box = host && host.classList.contains('lcols') ? host : null;
    if (!box) { box = el('div', { className: 'lcols' }); anchor.before(box); }
    anchor.classList.add('lt-hidden');
    box.style.setProperty('--lt-gap', (lay.gap ?? 12) + 'px');
    // Spalten anlegen bzw. anpassen (vorhandene Zellen bleiben erhalten → kein Fokusverlust beim Tippen)
    let colEls = [...box.querySelectorAll(':scope > .lcol')];
    while (colEls.length < n) { const c = el('div', { className: 'lcol' }); box.appendChild(c); colEls.push(c); }
    const byId = Object.fromEntries(list.map(([id, e, name]) => [id, { e, name }]));
    cols.forEach((ids, ci) => {
      const col = colEls[ci];
      col.dataset.c = ci; col.style.flex = `${w[ci]} 1 0px`;
      ids.forEach((id, idx) => {
        const { e, name } = byId[id];
        let cell = e.__ltCell;
        if (!cell) { cell = el('div', { className: 'lcell' }); cell.dataset.for = id; e.__ltCell = cell; }
        if (e.parentNode !== cell) { if (!e.__ltPh) { e.__ltPh = document.createComment('lt:' + id); e.before(e.__ltPh); } cell.appendChild(e); }
        if (col.children[idx] !== cell) col.insertBefore(cell, col.children[idx] || null);
        e.classList.add('lt'); e.dataset.lt = id; for (const k of ['gridColumn', 'gridRow', 'minHeight']) e.style[k] = '';
        const S = sizes[id] || {}, fill = !!S.fill, fixed = !fill && S.h > 0;
        cell.style.flex = fill ? '1 1 0px' : ''; cell.style.height = fixed ? S.h + 'px' : ''; cell.style.minHeight = fill ? '120px' : '';
        e.style.height = fill || fixed ? '100%' : '';
        e.classList.toggle('lt-fixed', fill || fixed);
        let o = cell.querySelector(':scope > .lto');
        if (!edit) { if (o) o.remove(); return; }
        if (!o) o = ltOverlayCols(p, id, cell);
        o.querySelector('.ltn').textContent = '✥ ' + name + (e.getClientRects().length ? '' : ' (gerade ausgeblendet)');
        o.querySelector('.ltsz').textContent = fill ? 'füllt die Spalte' : fixed ? `${S.h} px` : 'Höhe an Inhalt';
        o.querySelector('[data-a=auto]').textContent = fixed || fill ? '↕ an Inhalt' : '↕ feste Höhe';
        o.querySelector('[data-a=fill]').textContent = fill ? '⤒ nicht füllen' : '⤓ Spalte füllen';
      });
      // Zellen, die nicht mehr in diese Spalte gehören, wandern beim Durchlauf der anderen Spalten mit; leere Reste entfernen
      [...col.children].forEach(c => { if (c.classList.contains('lcell') && !ids.includes(c.dataset.for) && !c.firstElementChild) c.remove(); });
      col.style.height = ids.some(id => (sizes[id] || {}).fill) ? viewH + 'px' : '';
      col.style.display = !edit && !ids.length ? 'none' : ''; // leere Spalte nimmt außerhalb des Bearbeitens keinen Platz weg
    });
    colEls.slice(n).forEach(c => c.remove());
    // Spaltenbreite ziehen (nur im Bearbeiten-Modus)
    box.querySelectorAll(':scope > .lsplit').forEach(x => x.remove());
    if (edit) colEls.slice(0, n - 1).forEach((c, i) => { const sp = el('div', { className: 'lsplit', title: 'Ziehen: Spaltenbreite ändern' }); sp.addEventListener('pointerdown', ev => ltSplitDrag(ev, p, i)); c.after(sp); });
    if (host && host !== box) host.remove(); // vorher Raster-Layout
    box.classList.toggle('ltedit', edit);
  }
  function ltColsMod(p, fn) { const lay = ltGet(p); lay.sizes = lay.sizes || {}; fn(lay); ltSet(p, lay); ltApply(p); }
  function ltOverlayCols(p, id, cell) {
    const o = el('div', { className: 'lto' });
    o.innerHTML = `<div class="ltoh" title="Ziehen: in eine andere Spalte oder an eine andere Stelle verschieben"><span class="ltn"></span><span style="flex:1"></span><span class="ltsz"></span>
      <button type="button" data-a="auto"></button><button type="button" data-a="fill" title="Kachel nimmt die ganze restliche Höhe der Spalte ein"></button></div>
      <div class="ltorh" title="Ziehen: Höhe ändern · Doppelklick: Höhe an Inhalt"></div>`;
    o.querySelector('.ltoh').addEventListener('pointerdown', ev => { if (!ev.target.closest('button')) ltColsMove(ev, p, id); });
    o.querySelector('.ltorh').addEventListener('pointerdown', ev => ltColsSize(ev, p, id, cell));
    o.querySelector('.ltorh').addEventListener('dblclick', () => ltColsMod(p, lay => { delete lay.sizes[id]; }));
    o.querySelector('[data-a=auto]').addEventListener('click', () => ltColsMod(p, lay => {
      const S = lay.sizes[id] || {};
      lay.sizes[id] = S.fill || S.h > 0 ? {} : { h: Math.max(80, Math.round(cell.offsetHeight)) };
    }));
    o.querySelector('[data-a=fill]').addEventListener('click', () => ltColsMod(p, lay => { const S = lay.sizes[id] || {}; lay.sizes[id] = S.fill ? {} : { fill: true }; }));
    cell.appendChild(o);
    return o;
  }
  // Kachel in eine Spalte/an eine Stelle ziehen: Linie zeigt, wo sie landet
  function ltColsMove(ev, p, id) {
    ev.preventDefault();
    const anchor = ltPages()[p].anchor(), box = anchor && anchor.previousElementSibling; if (!box) return;
    const cell = box.querySelector(`.lcell[data-for="${id}"]`), tgt = ev.currentTarget, ind = el('div', { className: 'lcins' });
    try { tgt.setPointerCapture(ev.pointerId); } catch { /* ältere Browser */ }
    cell.classList.add('lc-drag'); box.classList.add('ltdrag');
    let target = null;
    const move = e => {
      const cols = [...box.querySelectorAll(':scope > .lcol')];
      let ci = cols.findIndex(c => { const r = c.getBoundingClientRect(); return e.clientX >= r.left && e.clientX <= r.right; });
      if (ci < 0) ci = e.clientX < cols[0].getBoundingClientRect().left ? 0 : cols.length - 1;
      const col = cols[ci], cells = [...col.children].filter(c => c.classList.contains('lcell') && c !== cell);
      let idx = cells.findIndex(c => { const r = c.getBoundingClientRect(); return e.clientY < r.top + r.height / 2; });
      if (idx < 0) idx = cells.length;
      col.insertBefore(ind, cells[idx] || null);
      target = { ci, before: cells[idx] ? cells[idx].dataset.for : null };
    };
    const up = () => {
      tgt.removeEventListener('pointermove', move); tgt.removeEventListener('pointerup', up); tgt.removeEventListener('pointercancel', up);
      ind.remove(); cell.classList.remove('lc-drag'); box.classList.remove('ltdrag');
      if (!target) return;
      ltColsMod(p, lay => {
        const { cols } = ltColsNorm(lay, ltPages()[p].tiles().filter(([, e]) => e));
        for (const c of cols) { const i = c.indexOf(id); if (i >= 0) c.splice(i, 1); }
        const dest = cols[target.ci], at = target.before ? dest.indexOf(target.before) : -1;
        at >= 0 ? dest.splice(at, 0, id) : dest.push(id);
        lay.columns = cols;
      });
    };
    tgt.addEventListener('pointermove', move); tgt.addEventListener('pointerup', up); tgt.addEventListener('pointercancel', up);
  }
  // Höhe an der Unterkante ziehen (feste Höhe in px)
  function ltColsSize(ev, p, id, cell) {
    ev.preventDefault();
    const tgt = ev.currentTarget, sy = ev.clientY, h0 = cell.offsetHeight;
    try { tgt.setPointerCapture(ev.pointerId); } catch { /* ältere Browser */ }
    let h = h0;
    const move = e => { h = Math.max(60, Math.round(h0 + e.clientY - sy)); cell.style.flex = ''; cell.style.height = h + 'px'; const t = cell.firstElementChild; if (t) { t.style.height = '100%'; t.classList.add('lt-fixed'); } };
    const up = () => { tgt.removeEventListener('pointermove', move); tgt.removeEventListener('pointerup', up); tgt.removeEventListener('pointercancel', up); if (h !== h0) ltColsMod(p, lay => { lay.sizes[id] = { h }; }); };
    tgt.addEventListener('pointermove', move); tgt.addEventListener('pointerup', up); tgt.addEventListener('pointercancel', up);
  }
  // Spaltenbreite: Trenner zwischen Spalte i und i+1 ziehen
  function ltSplitDrag(ev, p, i) {
    ev.preventDefault();
    const tgt = ev.currentTarget, box = tgt.parentNode, cols = [...box.querySelectorAll(':scope > .lcol')], a = cols[i], b = cols[i + 1];
    const lay = ltGet(p), { w } = ltColsNorm(lay, ltPages()[p].tiles().filter(([, e]) => e)), wa = a.offsetWidth, wb = b.offsetWidth, tot = w[i] + w[i + 1], sx = ev.clientX;
    try { tgt.setPointerCapture(ev.pointerId); } catch { /* ältere Browser */ }
    box.classList.add('ltdrag');
    const move = e => {
      const na = Math.max(160, Math.min(wa + wb - 160, wa + e.clientX - sx));
      w[i] = +(tot * na / (wa + wb)).toFixed(3); w[i + 1] = +(tot - w[i]).toFixed(3);
      a.style.flex = `${w[i]} 1 0px`; b.style.flex = `${w[i + 1]} 1 0px`;
    };
    const up = () => { tgt.removeEventListener('pointermove', move); tgt.removeEventListener('pointerup', up); tgt.removeEventListener('pointercancel', up); box.classList.remove('ltdrag'); ltColsMod(p, L => { L.widths = w; }); };
    tgt.addEventListener('pointermove', move); tgt.addEventListener('pointerup', up); tgt.addEventListener('pointercancel', up);
  }
  // Art wechseln: Raster ↔ Spalten (Anordnung wird übernommen)
  function ltToCols(p, n = 3) {
    const lay = ltGet(p), list = ltPages()[p].tiles().filter(([, e]) => e), cols = Array.from({ length: n }, () => []);
    if (lay && lay.mode !== 'cols' && lay.tiles) {
      Object.entries(lay.tiles).sort((a, b) => a[1].y - b[1].y || a[1].x - b[1].x)
        .forEach(([id, t]) => cols[Math.min(n - 1, Math.floor((t.x + t.w / 2) / lay.cols * n))].push(id));
    } else list.forEach(([id], i) => cols[Math.min(n - 1, i % n)].push(id));
    return { mode: 'cols', ncols: n, widths: Array(n).fill(1), gap: (lay && lay.gap) || 12, columns: cols, sizes: {} };
  }
  function ltMod(p, id, fn) {
    const lay = ltGet(p); if (!lay || !lay.tiles[id]) return;
    fn(lay.tiles[id], lay); lay.tiles = ltResolve(lay.tiles, id); ltSet(p, lay); ltApply(p);
  }
  function ltOverlay(p, id, name, grid) {
    const o = el('div', { className: 'lto' }); o.dataset.for = id;
    o.innerHTML = `<div class="ltoh" title="Ziehen zum Verschieben"><span class="ltn"></span><span style="flex:1"></span><span class="ltsz"></span>
      <button type="button" data-a="auto" title="Höhe fest (Inhalt scrollt in der Kachel) oder an den Inhalt angepasst"></button>
      <button type="button" data-a="full" title="Kachel über die ganze Breite und so hoch wie das Fenster"></button></div>
      <div class="ltor" title="Ziehen: Größe ändern"></div>`;
    o.querySelector('.ltoh').addEventListener('pointerdown', ev => { if (!ev.target.closest('button')) ltDrag(ev, p, id, 'move'); });
    o.querySelector('.ltor').addEventListener('pointerdown', ev => ltDrag(ev, p, id, 'size'));
    o.querySelector('[data-a=auto]').addEventListener('click', () => ltMod(p, id, L => {
      if (L.auto) { const e = grid.querySelector(`:scope > [data-lt="${id}"]`), lay = ltGet(p); if (e && e.offsetHeight) L.h = Math.max(2, Math.round((e.offsetHeight + lay.gap) / (lay.rowH + lay.gap))); }
      L.auto = !L.auto;
    }));
    o.querySelector('[data-a=full]').addEventListener('click', () => ltMod(p, id, (L, lay) => {
      if (L.full) {
        const prev = L.prev || {}, others = prev.others || {};
        Object.assign(L, { x: prev.x ?? 0, w: prev.w ?? lay.cols, h: prev.h ?? 6, auto: prev.auto ?? true }); delete L.prev; L.full = false;
        // andere Kacheln, die nur wegen „ganze Seite“ nach unten gerutscht sind, wieder an ihren alten Platz
        for (const [k, o] of Object.entries(others)) { const t = lay.tiles[k]; if (t && t !== L && t.x === o.x && t.w === o.w) t.y = o.y; }
      } else {
        const others = Object.fromEntries(Object.entries(lay.tiles).filter(([, t]) => t !== L).map(([k, t]) => [k, { x: t.x, y: t.y, w: t.w }]));
        L.prev = { x: L.x, w: L.w, h: L.h, auto: L.auto, others }; L.full = true; L.x = 0; L.w = lay.cols; L.h = ltFullRows(lay);
      }
    }));
    grid.appendChild(o);
    return o;
  }
  // Ziehen (verschieben) bzw. an der Ecke ziehen (Größe): rastet in Zellen ein, andere Kacheln weichen nach unten aus
  function ltDrag(ev, p, id, mode) {
    ev.preventDefault();
    const lay = ltGet(p), anchor = ltPages()[p].anchor(), grid = anchor && anchor.previousElementSibling;
    if (!lay || !grid) return;
    const start = JSON.parse(JSON.stringify(lay.tiles)), t0 = start[id];
    if (t0.full) { t0.full = false; delete t0.prev; }
    const tile = grid.querySelector(`:scope > [data-lt="${id}"]`);
    if (mode === 'size' && t0.auto && tile && tile.offsetHeight) t0.h = Math.max(2, Math.round((tile.offsetHeight + lay.gap) / (lay.rowH + lay.gap)));
    const cw = (grid.clientWidth - (lay.cols - 1) * lay.gap) / lay.cols, sx = ev.clientX, sy = ev.clientY, tgt = ev.currentTarget;
    try { tgt.setPointerCapture(ev.pointerId); } catch { /* ältere Browser */ }
    grid.classList.add('ltdrag');
    let last = '';
    const move = e => {
      const dx = Math.round((e.clientX - sx) / (cw + lay.gap)), dy = Math.round((e.clientY - sy) / (lay.rowH + lay.gap)), n = { ...t0 };
      if (mode === 'move') { n.x = Math.max(0, Math.min(lay.cols - n.w, t0.x + dx)); n.y = Math.max(0, t0.y + dy); }
      else { n.w = Math.max(1, Math.min(lay.cols - n.x, t0.w + dx)); n.h = Math.max(2, t0.h + dy); if (dy) n.auto = false; }
      const k = JSON.stringify(n); if (k === last) return; last = k;
      lay.tiles = ltResolve({ ...start, [id]: n }, id); ltSet(p, lay); ltApply(p);
    };
    const up = () => { tgt.removeEventListener('pointermove', move); tgt.removeEventListener('pointerup', up); tgt.removeEventListener('pointercancel', up); grid.classList.remove('ltdrag'); };
    tgt.addEventListener('pointermove', move); tgt.addEventListener('pointerup', up); tgt.addEventListener('pointercancel', up);
  }
  function ltEditStart(p) {
    if (!ltPages()[p]) return;
    if (!ltPages()[p].anchor()) { toast(p === 'ticket' ? 'Erst ein Ticket öffnen – dann lassen sich die Kacheln anordnen.' : 'Diese Seite ist noch nicht geladen.', 'warn'); return; }
    if (ui.ltEdit && ui.ltEdit !== p) ltEditEnd();
    if (!ltGet(p)) ltSet(p, ltMeasure(p));
    ui.ltEdit = p;
    const sec = panel.querySelector(`section[data-tab=${p}]`), lay = ltGet(p);
    const bar = el('div', { className: 'ltbar' });
    const colsMode = lay.mode === 'cols';
    bar.innerHTML = `<b>▦ Kacheln anordnen – ${LT_NAMES[p]}</b>
      <label>Art <select data-a="mode"><option value="cols">Spalten</option><option value="grid">Raster frei</option></select></label>
      <span class="hint">${colsMode ? 'Kopf ✥ ziehen = in Spalte/Stelle verschieben · Unterkante ziehen = Höhe · ┃ zwischen Spalten ziehen = Breite' : 'Kopf ✥ ziehen = verschieben · Ecke ◢ ziehen = Größe'}</span><span style="flex:1"></span>
      ${colsMode ? `<label>Spalten <select data-a="ncols">${[1, 2, 3, 4].map(n => `<option value="${n}">${n}</option>`).join('')}</select></label>
        <button type="button" class="btn sm sec" data-a="even" title="Alle Spalten gleich breit">⇔ gleich breit</button>`
      : `<label>Spalten <select data-a="cols">${[4, 6, 8, 12, 16, 24].map(n => `<option value="${n}">${n}</option>`).join('')}</select></label>
      <label>Raster <select data-a="rowh"><option value="10">fein</option><option value="20">mittel</option><option value="40">grob</option></select></label>`}
      <label>Abstand <select data-a="gap">${[4, 8, 12, 16, 24].map(n => `<option value="${n}">${n} px</option>`).join('')}</select></label>
      <button type="button" class="btn sm sec" data-a="reset" title="Gespeichertes Layout dieser Seite löschen">↺ Standard</button><button type="button" class="btn sm" data-a="done">✓ Fertig</button>`;
    const S = a => bar.querySelector(`[data-a=${a}]`);
    S('mode').value = colsMode ? 'cols' : 'grid';
    S('mode').addEventListener('change', () => {
      const next = S('mode').value === 'cols' ? ltToCols(p) : (ltApply(p), ltMeasure(p));
      ltEditEnd(); ltSet(p, next); ltEditStart(p);
    });
    if (colsMode) {
      S('ncols').value = String(lay.ncols); S('gap').value = String(lay.gap ?? 12);
      S('ncols').addEventListener('change', () => ltColsMod(p, L => {
        const n = Number(S('ncols').value), { cols, w } = ltColsNorm(L, ltPages()[p].tiles().filter(([, e]) => e));
        while (cols.length > n) { const last = cols.pop(); cols[n - 1].push(...last); }
        while (cols.length < n) { cols.push([]); w.push(1); }
        L.ncols = n; L.columns = cols; L.widths = w.slice(0, n);
      }));
      S('even').addEventListener('click', () => ltColsMod(p, L => { L.widths = Array(L.ncols).fill(1); }));
      S('gap').addEventListener('change', () => ltColsMod(p, L => { L.gap = Number(S('gap').value); }));
    } else {
    S('cols').value = String(lay.cols); S('rowh').value = String(lay.rowH); S('gap').value = String(lay.gap);
    if (S('rowh').value !== String(lay.rowH)) { S('rowh').appendChild(el('option', { value: String(lay.rowH), textContent: lay.rowH + ' px' })); S('rowh').value = String(lay.rowH); }
    S('cols').addEventListener('change', () => {
      const L = ltGet(p), n = Number(S('cols').value), o = L.cols;
      for (const t of Object.values(L.tiles)) { t.x = Math.min(n - 1, Math.round(t.x * n / o)); t.w = t.full ? n : Math.max(1, Math.min(n - t.x, Math.round(t.w * n / o))); if (t.prev) { t.prev.x = Math.min(n - 1, Math.round(t.prev.x * n / o)); t.prev.w = Math.max(1, Math.min(n - t.prev.x, Math.round(t.prev.w * n / o))); } }
      L.cols = n; L.tiles = ltResolve(L.tiles); ltSet(p, L); ltApply(p);
    });
    const rescaleRows = (L, rh, g) => {
      const f = (L.rowH + L.gap) / (rh + g);
      for (const t of Object.values(L.tiles)) { t.y = Math.round(t.y * f); t.h = Math.max(2, Math.round(t.h * f)); if (t.prev) t.prev.h = Math.max(2, Math.round(t.prev.h * f)); }
      L.rowH = rh; L.gap = g; L.tiles = ltResolve(L.tiles); ltSet(p, L); ltApply(p);
    };
    S('rowh').addEventListener('change', () => { const L = ltGet(p); rescaleRows(L, Number(S('rowh').value), L.gap); });
    S('gap').addEventListener('change', () => { const L = ltGet(p); rescaleRows(L, L.rowH, Number(S('gap').value)); });
    }
    confirmBtn(S('reset'), 'Wirklich?', async () => { ltEditEnd(); ltSet(p, null); ltApply(p); toast(`Layout „${LT_NAMES[p]}“ zurückgesetzt${ltPages()[p].dflt ? ' (3 Spalten)' : ''}.`, 'ok', 3000); });
    S('done').addEventListener('click', ltEditEnd);
    sec.prepend(bar);
    $('ltBtn').classList.add('on');
    ltApply(p);
  }
  function ltEditEnd() {
    const p = ui.ltEdit; if (!p) return;
    ui.ltEdit = null;
    const sec = panel.querySelector(`section[data-tab=${p}]`), bar = sec && sec.querySelector(':scope > .ltbar');
    if (bar) bar.remove();
    $('ltBtn').classList.remove('on');
    ltApply(p);
  }
  // Suche und Inbox: Filter und Liste als zwei Kacheln (ohne Layout sieht alles aus wie bisher)
  for (const [p, listRef, listId] of [['search', 'sResults', 'results'], ['inbox', 'iList', 'list']]) {
    const sec = panel.querySelector(`section[data-tab=${p}]`), list = $(listRef), kids = [...sec.children].filter(k => k !== list);
    const fw = el('div', { className: 'ltw' }); fw.dataset.lt = 'filter';
    const lw = el('div', { className: 'ltw' }); lw.dataset.lt = listId;
    sec.prepend(el('div', { className: 'lt-anchor' }));
    sec.append(fw, lw); fw.append(...kids); lw.append(list);
  }
  $('ltBtn').addEventListener('click', () => { if (ui.ltEdit === ui.tab) ltEditEnd(); else ltEditStart(ui.tab); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && ui.ltEdit && !panel.querySelector('.dd.open')) ltEditEnd(); });
  // Fenstergröße geändert: „ganze Seite“ und Raster neu berechnen
  if ('ResizeObserver' in window) {
    let rq = 0;
    new ResizeObserver(() => { cancelAnimationFrame(rq); rq = requestAnimationFrame(() => { if (ltPages()[ui.tab] && ltGet(ui.tab)) ltApply(ui.tab); }); }).observe(panel.querySelector('.body'));
  }

  // Tab-Titel im App-Modus: „#123 Betreff – Werkbank“, „Suche – Werkbank“, mit Anzahl ungelesener Inbox-Einträge
  function updateTitle() {
    if (!appMode) return;
    const unread = Object.values(inboxState().items).filter(i => !i.read).length;
    const what = ui.tab === 'ticket' && ui.ticket ? `#${ui.ticket.SID} ${ui.ticket.TITEL || ''}` : TAB_NAMES[ui.tab] || 'Werkbank';
    ui.title = `${unread ? `(${unread}) ` : ''}${what} – Werkbank`;
    if (document.title !== ui.title) document.title = ui.title;
  }
  $('app').title = appMode ? 'Aktuelle Ansicht in neuem Tab öffnen' : 'Werkbank als eigene Seite in neuem Tab öffnen';
  wbLink($('app'), currentRoute(), () => openInNewTab(currentRoute(), { filters: getFilterState() }));
  $('app').addEventListener('mousedown', () => { $('app').href = appUrl(currentRoute()); }); // Mittelklick: aktuelle Ansicht
  if (appMode) {
    panel.classList.add('app', 'open'); fab.style.display = 'none';
    // MultiData setzt den Seitentitel selbst neu – wir halten ihn auf dem Werkbank-Titel
    let tFix = 0, tWin = 0;
    new MutationObserver(() => {
      if (!ui.title || document.title === ui.title) return;
      const now = Date.now(); if (now - tWin > 1000) { tWin = now; tFix = 0; }
      if (++tFix > 10) return; // MultiData setzt den Titel gerade ständig neu → nicht dagegen ankämpfen (sonst friert die Seite ein)
      document.title = ui.title;
    }).observe(document.querySelector('title') || document.head, { childList: true, subtree: true, characterData: true });
    setTimeout(() => init(), 0);
  }

  const startTab = () => { const v = settings().startTab || 'dash'; return TAB_NAMES[v] ? v : 'dash'; };
  async function init() {
    ui.initDone = true;
    if (appMode) { const r0 = tabStore.get('route', null) || {}; if (TAB_NAMES[r0.tab]) ui.tab = r0.tab; }
    loadUsers().catch(() => null); kontaktarten(); me().catch(() => null); // parallel vorladen, nicht darauf warten
    applyFilterState(tabStore.get('filters', null) || store.get(CFG.store.filters, null) || defaultFilterState());
    renderTemplates();
    if (appMode) {
      // gemerkte Ansicht dieses Tabs wiederherstellen
      const r = tabStore.get('route', null) || {};
      if (r.tab === 'ticket' && r.sid) openTicket(r.sid); else showTab(TAB_NAMES[r.tab] ? r.tab : startTab());
      return;
    }
    showTab(startTab());
    // Overlay über MultiData: mit dem dort geöffneten Ticket starten
    const t = await currentPageTicket().catch(() => null);
    if (t) openTicket(t.SID, false);
  }

  // --- Aufklappmenüs (Filter in Suche, Zeiten, Inbox) ---
  // Inhalt bleibt im DOM (gleiche data-refs wie vorher), das Menü blendet ihn nur ein/aus.
  function closeDds(except = null) { panel.querySelectorAll('.dd.open').forEach(d => { if (d !== except) d.classList.remove('open'); }); }
  panel.addEventListener('click', e => {
    const b = e.target.closest('.dd > .ddb');
    if (b) { e.stopPropagation(); const d = b.parentElement; closeDds(d); d.classList.toggle('open'); return; }
    // Menüeinträge (.mi) schließen das Menü – außer sie zeigen ihr Ergebnis selbst an (data-keep)
    const mi = e.target.closest('.ddm .mi');
    if (mi && !mi.hasAttribute('data-keep')) closeDds();
  });
  document.addEventListener('mousedown', e => { if (!e.target.closest || !e.target.closest('#mdqt-panel .dd')) closeDds(); }, true);
  panel.addEventListener('mousedown', e => { if (e.target.closest('.tb .ddb')) e.preventDefault(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && panel.querySelector('.dd.open')) { e.stopPropagation(); closeDds(); } }, true);
  // Kurztext im Menüknopf aktuell halten (z. B. „Status: offene“); set = Filter weicht von „alle“ ab → Knopf hervorheben
  function ddSummary(ref, fn, watch) {
    const upd = () => { const [text, set] = fn(); $(ref).textContent = text; $(ref).closest('.ddb').classList.toggle('set', !!set); };
    const mo = new MutationObserver(upd);
    for (const w of watch) {
      const n = $(w);
      mo.observe(n, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
      n.addEventListener('input', upd); n.addEventListener('change', upd);
    }
    return upd;
  }

  // ================= SUCHE =================
  function renderStatusChips() {
    const box = $('sStatus'); box.innerHTML = '';
    for (const [id, name, color] of CFG.statuses) {
      const c = el('button', { className: 'chip' + (ui.selStatus.has(id) ? ' sel' : '') }, `<span class="dot" style="background:${color}"></span>${esc(name)}`);
      c.addEventListener('click', () => { ui.selStatus.has(id) ? ui.selStatus.delete(id) : ui.selStatus.add(id); renderStatusChips(); scheduleFacets(); });
      box.appendChild(c);
    }
  }
  $('sOpen').addEventListener('click', () => { ui.selStatus = new Set(CFG.statuses.filter(s => s[0] !== 'Z').map(s => s[0])); renderStatusChips(); scheduleFacets(); });
  $('sAll').addEventListener('click', () => { ui.selStatus = new Set(); renderStatusChips(); scheduleFacets(); });

  // Schnell-Zeiträume; in Vorlagen wird nur der Schlüssel gespeichert (z. B. „Dieser Monat“ bleibt relativ)
  const RANGES = [['heute', 'Heute'], ['7tage', '7 Tage'], ['monat', 'Dieser Monat'], ['vormonat', 'Letzter Monat']];
  function rangeDates(key) {
    const t = todayStr(), d = new Date(), first = (y, m) => `${y}-${pad(m + 1)}-01`;
    const lastOf = (y, m) => addDays(first(m === 11 ? y + 1 : y, (m + 1) % 12), -1);
    const pm = d.getMonth() === 0 ? 11 : d.getMonth() - 1, py = d.getMonth() === 0 ? d.getFullYear() - 1 : d.getFullYear();
    return { heute: [t, t], '7tage': [addDays(t, -6), t], monat: [first(d.getFullYear(), d.getMonth()), lastOf(d.getFullYear(), d.getMonth())], vormonat: [first(py, pm), lastOf(py, pm)] }[key] || ['', ''];
  }
  function renderRanges() {
    const box = $('sRanges'); box.innerHTML = '';
    for (const [key, n] of [...RANGES, ['', 'Leeren']]) {
      const c = el('button', { className: 'chip' + (key && ui.rangeKey === key ? ' sel' : ''), textContent: n });
      c.addEventListener('click', () => {
        const [a, b] = rangeDates(key);
        $('sFrom').value = a; $('sTo').value = b; ui.rangeKey = key || null;
        if (a && $('sDateMode').value === 'none') $('sDateMode').value = 'booked';
        if (!a) $('sDateMode').value = 'none';
        renderRanges(); scheduleFacets();
      });
      box.appendChild(c);
    }
  }
  ['sFrom', 'sTo'].forEach(r => $(r).addEventListener('input', () => { ui.rangeKey = null; renderRanges(); }));

  // Mehrfachauswahl mit Suche: Auswahl als „Pillen“, Eingabefeld mit Vorschlagsliste
  function multiPick(container, { placeholder = '', source, onChange = null, pillLabel = null }) {
    let vals = []; // [{ value, label }]
    container.className = 'mp';
    container.innerHTML = `<input type="text" autocomplete="off" placeholder="${esc(placeholder)}"><div class="results" style="display:none"></div>`;
    const input = container.querySelector('input'), box = container.querySelector('.results');
    const render = () => {
      container.querySelectorAll('.pill').forEach(p => p.remove());
      for (const v of vals) {
        const p = el('span', { className: 'pill', title: v.label }); p.appendChild(el('span', { textContent: v.label }));
        const x = el('b', { textContent: '×', title: 'entfernen' }); x.addEventListener('click', e => { e.stopPropagation(); api_.remove(v.value); });
        p.appendChild(x); container.insertBefore(p, input);
      }
      input.placeholder = vals.length ? '' : placeholder;
    };
    const api_ = {
      get: () => vals.map(v => v.value), items: () => [...vals],
      has: v => vals.some(x => String(x.value) === String(v)),
      set(list) { vals = list.filter(Boolean); render(); },
      add(v) { if (!api_.has(v.value)) { vals.push(v); render(); onChange && onChange(); } },
      remove(value) { vals = vals.filter(x => String(x.value) !== String(value)); render(); onChange && onChange(); },
      toggle(v) { api_.has(v.value) ? api_.remove(v.value) : api_.add(v); },
    };
    container.addEventListener('click', () => input.focus());
    attachSuggest(input, box, async q => (await source(q)).filter(it => !api_.has(it.value)), { onPick: it => { api_.add(pillLabel ? { value: it.value, label: pillLabel(it) } : it); input.value = ''; setTimeout(() => input.focus(), 0); } });
    input.addEventListener('keydown', e => { if (e.key === 'Backspace' && !input.value && vals.length) api_.remove(vals[vals.length - 1].value); });
    return api_;
  }

  // Bearbeiter: „Ich“ = __ME__
  const userPick = multiPick($('sUsers'), {
    placeholder: 'alle Bearbeiter – Name tippen …',
    source: async q => [...(!q || 'ich'.includes(q) ? [{ value: '__ME__', label: '👤 Ich' }] : []),
      ...(!q || /^(o|oh|ohn|ohne|l|le|lee|leer|k|ke|kei|kein|n|ni|nic|nich|nicht)/.test(q) ? [{ value: NONE, label: '∅ ohne Bearbeiter' }] : []), ...(await userSource()(q))],
    onChange: () => scheduleFacets(),
  });
  const userItem = id => id === '__ME__' ? { value: '__ME__', label: '👤 Ich' } : id === NONE ? { value: NONE, label: '∅ ohne Bearbeiter' } : { value: id, label: userLabel(id) };

  // Kunden: Vorschläge aus der Übersicht (aktuelle Filter) + Suche über alle Tickets
  ui.custNames = {};
  const custLabel = (id, name) => `${(name || ui.custNames[id] || id).replace(/^\d+\s*-\s*/, '')}`;
  const custPick = multiPick($('sCusts'), {
    placeholder: 'alle Kunden – Name oder Nr. tippen …',
    source: async q => {
      const fac = (ui.facets || []).filter(c => !q || c.name.toLowerCase().includes(q) || String(c.id).includes(q));
      let more = [];
      if (q && q.length >= 2) more = (await searchCustomersByTickets(q).catch(() => [])).filter(c => !fac.some(f => f.id === c.id));
      for (const c of [...fac, ...more]) ui.custNames[c.id] = c.name;
      return [...fac.map(c => ({ value: c.id, label: `${custLabel(c.id, c.name)} (${c.n})` })), ...more.map(c => ({ value: c.id, label: `${custLabel(c.id, c.name)} · ${c.n} Tickets gesamt` }))];
    },
    onChange: () => { renderFacets(); },
    pillLabel: it => custLabel(it.value),
  });

  // Queues (Ticketeingang, Team 1, Intern …)
  const queuePick = multiPick($('sQueues'), {
    placeholder: 'alle Queues …',
    source: async q => [...(!q || /^(o|oh|ohn|ohne|l|le|lee|leer|k|ke|kei|kein)/.test(q) ? [{ value: NONE, label: '∅ ohne Queue' }] : []),
      ...(await loadQueues()).filter(x => !q || x.name.toLowerCase().includes(q)).map(x => ({ value: String(x.id), label: x.name }))],
    onChange: () => scheduleFacets(),
  });

  // Übersicht der Kunden, die in den aktuellen Filtern (Bearbeiter, Queues, Status, Zeitraum, Freitext) vorkommen
  let facetTimer, facetSeq = 0;
  // Nur wenn die Suche sichtbar ist (die Übersicht wertet bis zu 5000 Tickets aus) – sonst beim nächsten Öffnen der Suche
  function scheduleFacets() {
    clearTimeout(facetTimer);
    if (ui.tab !== 'search' || !panel.classList.contains('open')) { ui.facetsStale = true; return; }
    ui.facetsStale = false; facetTimer = setTimeout(loadFacets, 600);
  }
  async function loadFacets() {
    if (ui.tab !== 'search') { ui.facetsStale = true; return; }
    const seq = ++facetSeq;
    $('sFacetHint').textContent = '(lädt …)';
    try {
      const { list, truncated } = await customerFacets(readFilters(false));
      if (seq !== facetSeq) return;
      ui.facets = list;
      for (const c of list) ui.custNames[c.id] = c.name;
      $('sFacetHint').textContent = `(${list.length} Kunden${truncated ? ', nur die neuesten 5000 Tickets ausgewertet' : ''} – Klick wählt aus/ab)`;
      renderFacets();
    } catch (e) { if (seq === facetSeq) $('sFacetHint').textContent = '(Fehler: ' + e.message + ')'; }
  }
  // Sortierung der Kundenübersicht (Anzahl/Name, auf-/absteigend) – gilt für alle Tabs
  const facetSort = () => store.get(CFG.store.facetSort, 'n-desc');
  $('sFacetSort').value = facetSort();
  $('sFacetSort').addEventListener('change', () => { store.set(CFG.store.facetSort, $('sFacetSort').value); renderFacets(); });
  function sortedFacets() {
    const [k, dir] = facetSort().split('-'), m = dir === 'asc' ? 1 : -1;
    const nm = c => custLabel(c.id, c.name).toLowerCase();
    return [...(ui.facets || [])].sort((a, b) => k === 'name' ? m * nm(a).localeCompare(nm(b), 'de') : (m * (a.n - b.n) || nm(a).localeCompare(nm(b), 'de')));
  }
  // Auf zwei Zeilen kürzen; „+N weitere“ klappt den Rest auf
  ui.facetsOpen = false;
  function clampFacets() {
    const box = $('sFacets'), chips = [...box.querySelectorAll('.chip:not(.more)')];
    box.querySelector('.chip.more')?.remove();
    chips.forEach(c => { c.style.display = ''; });
    if (box.closest('.ddm')) return; // im Aufklappmenü scrollt die Liste
    if (!chips.length || !box.offsetWidth) return;
    const tops = [...new Set(chips.map(c => c.offsetTop))].sort((a, b) => a - b);
    if (tops.length <= 2) return;
    const more = el('button', { className: 'chip more' });
    if (ui.facetsOpen) {
      more.textContent = '▴ weniger'; box.appendChild(more);
    } else {
      const limit = tops[1];
      const hidden = chips.filter(c => c.offsetTop > limit);
      hidden.forEach(c => { c.style.display = 'none'; });
      box.appendChild(more);
      const visible = chips.filter(c => c.style.display !== 'none');
      more.textContent = `+${hidden.length} weitere ▾`;
      while (more.offsetTop > limit && visible.length) {
        const c = visible.pop(); c.style.display = 'none'; hidden.push(c); more.textContent = `+${hidden.length} weitere ▾`;
      }
    }
    more.addEventListener('click', () => { ui.facetsOpen = !ui.facetsOpen; clampFacets(); });
  }
  if ('ResizeObserver' in window) { let w = 0; new ResizeObserver(() => { const nw = $('sFacets').offsetWidth; if (nw !== w) { w = nw; clampFacets(); } }).observe($('sFacets')); }
  function renderFacets() {
    const box = $('sFacets'); box.innerHTML = '';
    for (const c of sortedFacets()) {
      const b = el('button', { className: 'chip' + (custPick.has(c.id) ? ' sel' : ''), title: c.name });
      b.textContent = custLabel(c.id, c.name); b.appendChild(el('span', { className: 'n', textContent: c.n }));
      b.addEventListener('click', () => custPick.toggle({ value: c.id, label: custLabel(c.id, c.name) }));
      box.appendChild(b);
    }
    // gewählte Kunden, die im aktuellen Filter nicht vorkommen, trotzdem anzeigen
    for (const v of custPick.items().filter(v => !(ui.facets || []).some(c => String(c.id) === String(v.value)))) {
      const b = el('button', { className: 'chip sel', title: 'gewählt, im aktuellen Filter ohne Treffer' }); b.textContent = v.label; b.appendChild(el('span', { className: 'n', textContent: 0 }));
      b.addEventListener('click', () => custPick.remove(v.value)); box.appendChild(b);
    }
    if (!box.children.length) box.innerHTML = '<span class="hint">Keine Kunden in den aktuellen Filtern.</span>';
    // gewählte Kunden immer sichtbar halten (vorne), Rest in gewählter Reihenfolge
    [...box.querySelectorAll('.chip.sel')].reverse().forEach(b => box.prepend(b));
    clampFacets();
  }
  ['sDateMode', 'sFrom', 'sTo'].forEach(r => $(r).addEventListener('change', scheduleFacets));
  $('sText').addEventListener('input', scheduleFacets);

  // --- Themen: eigene Stichwörter im Betreff (z. B. „Wartung“: Wartungswoche, Wartung) zum Filtern und Gruppieren ---
  const NO_TOPIC = '__none__';
  const DEFAULT_TOPICS = [{ id: 'wartung', name: 'Wartung', words: ['Wartungswoche', 'Wartung'], color: '#0d9488', icon: '🔧' }];
  // Etikett eines Themas mit eigener Farbe und eigenem Symbol (Standard: Petrol, 🏷)
  const TOPIC_DEFAULT_COLOR = '#0d9488';
  const topicIcon = t => (t && t.icon) || '🏷';
  const topicTag = t => `<span class="tag topic" style="--tc:${/^#[0-9a-f]{6}$/i.test(t.color || '') ? t.color : TOPIC_DEFAULT_COLOR}" title="Thema">${esc(topicIcon(t))} ${esc(t.name)}</span>`;
  const topicsRaw = () => store.get(CFG.store.topics, null) ?? DEFAULT_TOPICS;
  const topics = () => topicsRaw().filter(t => t && t.name && (t.words || []).length);
  const topicHit = (title, t) => { const s = String(title || '').toLowerCase(); return t.words.some(w => s.includes(String(w).toLowerCase())); };
  const topicOf = title => topics().find(t => topicHit(title, t)) || null;
  const splitWords = v => String(v || '').split(/[;,\n]/).map(x => x.trim()).filter(Boolean);
  ui.selTopics = new Set(); ui.selPrios = new Set();
  function renderTopicChips() {
    const box = $('sTopics'); box.innerHTML = '';
    const known = new Set([NO_TOPIC, ...topics().map(t => t.id)]);
    for (const id of [...ui.selTopics]) if (!known.has(id)) ui.selTopics.delete(id); // gelöschte Themen
    for (const t of [...topics(), { id: NO_TOPIC, name: 'Ohne Thema' }]) {
      const c = el('button', { type: 'button', className: 'chip' + (ui.selTopics.has(t.id) ? ' sel' : ''), title: t.words ? 'Stichwörter: ' + t.words.join(' · ') : 'Betreff passt zu keinem Thema' });
      c.textContent = (t.id === NO_TOPIC ? '∅ ' : topicIcon(t) + ' ') + t.name;
      c.addEventListener('click', () => { ui.selTopics.has(t.id) ? ui.selTopics.delete(t.id) : ui.selTopics.add(t.id); renderTopicChips(); scheduleFacets(); });
      box.appendChild(c);
    }
    if (!topics().length) box.prepend(el('div', { className: 'hint', textContent: 'Noch keine Themen – unten anlegen.' }));
  }
  function renderPrioChips() {
    const box = $('sPrios'); box.innerHTML = '';
    for (const [id, name, color] of CFG.priorities) {
      const c = el('button', { type: 'button', className: 'chip' + (ui.selPrios.has(id) ? ' sel' : '') }, `<span class="flag" style="background:${color}"></span>${esc(name)}`);
      c.addEventListener('click', () => { ui.selPrios.has(id) ? ui.selPrios.delete(id) : ui.selPrios.add(id); renderPrioChips(); scheduleFacets(); });
      box.appendChild(c);
    }
  }
  $('sTopicAll').addEventListener('click', () => { ui.selTopics.clear(); renderTopicChips(); scheduleFacets(); });
  $('sPrioAll').addEventListener('click', () => { ui.selPrios.clear(); renderPrioChips(); scheduleFacets(); });
  $('sTopicEdit').addEventListener('click', () => { showTab('settings'); const d = panel.querySelector('details[data-set=topics]'); d.open = true; d.scrollIntoView({ block: 'start' }); });
  $('sNotText').addEventListener('keydown', e => { if (e.key === 'Enter') { closeDds(); runSearch(); } });
  // Sortierung: Auswahl im Menü „Ansicht“ = Klick auf den Spaltenkopf
  const SORT_KEYS = [['SID', 'ID'], ['TITEL', 'Betreff'], ['MATCHCODE', 'Kunde'], ['STATUS', 'Status'], ['PRIORITY', 'Priorität'], ['ANLAGE_DATUM', 'Angelegt'],
    ['BEARBEITER_USER_ID', 'Bearbeiter'], ['SUM_STD', 'Std.'], ['MEMO_SUM_ABRSTD', 'abr.'], ['_BSTD', 'Std. im Zeitraum'], ['_BABR', 'abr. im Zeitraum']];
  $('sSortKey').innerHTML = SORT_KEYS.map(([k, n]) => `<option value="${k}">${n}</option>`).join('');
  const syncSortUi = () => { $('sSortKey').value = ui.sort.key; $('sSortDir').textContent = ui.sort.desc ? '↓ absteigend' : '↑ aufsteigend'; };
  $('sSortKey').addEventListener('change', () => { ui.sort = { key: $('sSortKey').value, desc: ['SID', 'ANLAGE_DATUM', 'SUM_STD', 'MEMO_SUM_ABRSTD', '_BSTD', '_BABR'].includes($('sSortKey').value) }; syncSortUi(); readFilters(); renderResults(); });
  $('sSortDir').addEventListener('click', () => { ui.sort = { ...ui.sort, desc: !ui.sort.desc }; syncSortUi(); readFilters(); renderResults(); });
  $('sGroupBy').addEventListener('change', () => { readFilters(); renderResults(); });

  // Filterzustand der Suche. Gilt pro Browser-Tab (sessionStorage); der zuletzt benutzte ist Vorgabe für neue Tabs.
  const OPEN_STATUSES = CFG.statuses.filter(s => s[0] !== 'Z').map(s => s[0]);
  const defaultFilterState = () => ({ users: [userItem('__ME__')], custs: [], queues: [], statuses: OPEN_STATUSES, dateMode: 'none', from: '', to: '', range: null, text: '', group: true,
    topics: [], prios: [], notText: '', sort: { key: 'SID', desc: true } });
  function getFilterState() {
    return { users: userPick.items(), custs: custPick.items(), queues: queuePick.items(), statuses: [...ui.selStatus], dateMode: $('sDateMode').value,
      from: $('sFrom').value, to: $('sTo').value, range: ui.rangeKey || null, text: $('sText').value.trim(),
      group: $('sGroupBy').value !== 'none', groupBy: $('sGroupBy').value, topics: [...ui.selTopics], prios: [...ui.selPrios], notText: $('sNotText').value.trim(), sort: { ...ui.sort } };
  }
  function applyFilterState(fs) {
    fs = { ...defaultFilterState(), ...fs };
    userPick.set((fs.users || []).map(u => typeof u === 'string' ? userItem(u) : u));       // ältere Version: nur IDs
    custPick.set((fs.custs || []).map(c => { ui.custNames[c.value] ||= c.label; return c; }));
    queuePick.set(fs.queues || []);
    ui.selStatus = new Set(fs.statuses || OPEN_STATUSES);
    $('sText').value = fs.text || ''; $('sDateMode').value = fs.dateMode || 'none';
    ui.rangeKey = fs.range || null;
    const [a, b] = fs.range ? rangeDates(fs.range) : [fs.from || '', fs.to || ''];
    $('sFrom').value = a; $('sTo').value = b;
    $('sGroupBy').value = fs.groupBy || (fs.group === false ? 'none' : 'prio'); // ältere Vorlagen: nur „nach Priorität ja/nein“
    ui.selTopics = new Set(fs.topics || []); ui.selPrios = new Set((fs.prios || []).map(Number));
    $('sNotText').value = fs.notText || '';
    ui.sort = fs.sort && fs.sort.key ? { key: fs.sort.key, desc: !!fs.sort.desc } : { key: 'SID', desc: true };
    syncSortUi(); renderTopicChips(); renderPrioChips();
    renderStatusChips(); renderRanges(); renderFacets(); scheduleFacets();
  }
  function readFilters(save = true) {
    const fs = getFilterState();
    const f = { users: userPick.get(), kndIds: custPick.get(), queues: queuePick.get(), statuses: fs.statuses, dateMode: fs.dateMode, from: fs.from, to: fs.to, text: fs.text,
      prios: fs.prios, selTopics: fs.topics, notWords: splitWords(fs.notText).map(w => w.toLowerCase()) };
    // Thema: nur ausgewählte Themen (ohne „Ohne Thema“) gehen als Betreff-Filter an MultiData, der Rest wird im Browser gefiltert
    const selT = topics().filter(t => ui.selTopics.has(t.id));
    if (selT.length && !ui.selTopics.has(NO_TOPIC)) f.titleAny = [...new Set(selT.flatMap(t => t.words))];
    if (f.dateMode !== 'none' && !f.from && !f.to) f.dateMode = 'none';
    if (save) { tabStore.set('filters', fs); store.set(CFG.store.filters, fs); }
    return f;
  }

  ddSummary('ddStatus', () => {
    const sel = ui.selStatus || new Set();
    if (!sel.size || sel.size === CFG.statuses.length) return ['alle', false];
    if (sel.size === OPEN_STATUSES.length && OPEN_STATUSES.every(x => sel.has(x))) return ['offene', false];
    if (sel.size === 1) return [statusInfo([...sel][0])[1], true];
    return [`${sel.size} gewählt`, true];
  }, ['sStatus'])();
  ddSummary('ddRange', () => {
    const mode = $('sDateMode').value, a = $('sFrom').value, b = $('sTo').value;
    if (mode === 'none' || (!a && !b)) return ['beliebig', false];
    const r = RANGES.find(x => x[0] === ui.rangeKey);
    const span = r ? r[1] : a === b ? fmtDate(a) : `${fmtDate(a) || '…'} – ${fmtDate(b) || '…'}`;
    return [`${span} (${mode === 'created' ? 'Anlage' : 'gebucht'})`, true];
  }, ['sDateMode', 'sFrom', 'sTo', 'sRanges'])();
  ddSummary('ddTopic', () => {
    const sel = [...ui.selTopics];
    if (!sel.length) return ['alle', false];
    if (sel.length === 1) return [sel[0] === NO_TOPIC ? 'ohne Thema' : (topics().find(t => t.id === sel[0]) || {}).name || '?', true];
    return [`${sel.length} gewählt`, true];
  }, ['sTopics'])();
  ddSummary('ddMore', () => {
    const not = splitWords($('sNotText').value), parts = [];
    if (ui.selPrios.size) parts.push(ui.selPrios.size === 1 ? prioInfo([...ui.selPrios][0])[1] : `${ui.selPrios.size} Prio.`);
    if (not.length) parts.push('ohne „' + not.join('“, „') + '“');
    return [parts.length ? '· ' + parts.join(' · ') : '', parts.length > 0];
  }, ['sPrios', 'sNotText'])();
  ddSummary('ddView', () => {
    const g = $('sGroupBy'), k = SORT_KEYS.find(x => x[0] === ui.sort.key);
    return [`${g.value === 'none' ? '' : g.options[g.selectedIndex].text.replace(/ \(.*\)$/, '') + ' · '}${k ? k[1] : ui.sort.key} ${ui.sort.desc ? '↓' : '↑'}`, false];
  }, ['sGroupBy', 'sSortKey', 'sSortDir'])();
  ddSummary('ddFacets', () => [ui.facets ? `(${ui.facets.length})` : '', false], ['sFacets'])();
  $('sTpl').addEventListener('click', e => { if (e.target.closest('.chip') && e.target.tagName !== 'B') closeDds(); });

  // Suchvorlagen (für alle Tabs dieses Browsers; über ⚙ exportierbar)
  const templates = () => store.get(CFG.store.templates, null) ?? [
    { id: 'my-open', name: 'Meine offenen Tickets', fs: { users: [userItem('__ME__')], statuses: OPEN_STATUSES } },
    { id: 'all-open', name: 'Alle offenen Tickets', fs: { users: [], statuses: OPEN_STATUSES } },
  ];
  // Vorlage anwenden: gilt vollständig (fehlende Felder = alle) und sucht sofort
  function applyTemplate(tp) {
    ui.activeTpl = tp.id;
    applyFilterState({ users: [], custs: [], queues: [], ...tp.fs }); runSearch();
    renderFavBar();
  }
  function renderTemplates() {
    const box = $('sTpl'); box.innerHTML = '';
    for (const tp of templates()) {
      const c = el('button', { className: 'chip', title: 'Vorlage anwenden und suchen' });
      const star = el('i', { className: 'star' + (tp.fav ? ' on' : ''), textContent: tp.fav ? '★' : '☆', title: tp.fav ? 'Aus der Favoritenleiste entfernen' : 'Als Favorit in die Leiste über der Suche' });
      c.append(star, el('span', { textContent: tp.name }));
      const x = el('b', { textContent: ' ×', title: 'Vorlage löschen' }); x.style.marginLeft = '4px';
      c.appendChild(x);
      c.addEventListener('click', e => {
        if (e.target === x) return;
        if (e.target === star) { // Favorit umschalten, Menü bleibt offen
          e.stopPropagation();
          store.set(CFG.store.templates, templates().map(t => t.id === tp.id ? { ...t, fav: !t.fav } : t));
          renderTemplates(); return;
        }
        applyTemplate(tp);
      });
      confirmBtn(x, ' Löschen?', async () => { store.set(CFG.store.templates, templates().filter(t => t.id !== tp.id)); renderTemplates(); });
      box.appendChild(c);
    }
    renderFavBar();
  }
  // Favoritenleiste über der Suche: favorisierte Vorlagen als Knöpfe zum schnellen Wechseln (abschaltbar unter ⚙ → Darstellung)
  function renderFavBar() {
    const bar = $('sFavBar'), favs = templates().filter(t => t.fav);
    bar.innerHTML = '';
    bar.style.display = settings().favBar !== false && favs.length ? '' : 'none';
    for (const tp of favs) {
      const b = el('button', { type: 'button', className: 'fchip' + (ui.activeTpl === tp.id ? ' on' : ''), title: 'Vorlage „' + tp.name + '“ anwenden und suchen' });
      b.textContent = tp.name;
      b.addEventListener('click', () => applyTemplate(tp));
      bar.appendChild(b);
    }
  }
  $('sTplAdd').addEventListener('click', () => { $('sTplNew').style.display = ''; $('sTplName').focus(); });
  const saveTemplate = () => {
    const name = $('sTplName').value.trim(); if (!name) return;
    const old = templates().find(t => t.name === name);
    store.set(CFG.store.templates, [...templates().filter(t => t.name !== name), { id: old ? old.id : 't' + Date.now(), name, fs: getFilterState(), ...(old && old.fav ? { fav: true } : {}) }]);
    $('sTplName').value = ''; $('sTplNew').style.display = 'none'; renderTemplates();
    msg('sMsg', `✔ Vorlage „${name}“ gespeichert.`, 'ok');
  };
  $('sTplOk').addEventListener('click', saveTemplate);
  $('sTplName').addEventListener('keydown', e => { if (e.key === 'Enter') saveTemplate(); if (e.key === 'Escape') $('sTplNew').style.display = 'none'; });
  // silent = automatische Aktualisierung (andere Tabs/MultiData haben etwas geändert): Scrollposition bleibt
  async function runSearch(silent = false) {
    if (!silent) msg('sMsg', 'Suche …');
    const body = panel.querySelector('.body'), top = body.scrollTop;
    try {
      const f = readFilters(!silent);
      const res = await searchTickets(f);
      // Filter, die MultiData nicht kann: „Betreff enthält nicht“, „Ohne Thema“
      const n0 = res.rows.length, truncated = (res.total ?? n0) > n0;
      const known = topics(), selT = known.filter(t => (f.selTopics || []).includes(t.id)), selNone = (f.selTopics || []).includes(NO_TOPIC);
      res.rows = res.rows.filter(r => {
        const t = String(r.TITEL || '').toLowerCase();
        if (f.notWords.some(w => t.includes(w))) return false;
        if (selT.length || selNone) return selT.some(x => topicHit(r.TITEL, x)) || (selNone && !known.some(x => topicHit(r.TITEL, x)));
        return true;
      });
      ui.lastResult = res; ui.lastSearchAt = Date.now();
      renderResults();
      if (silent) body.scrollTop = top;
      const shown = res.rows.length, total = res.total ?? shown, cut = n0 - shown;
      msg('sMsg', (cut ? `${shown} Ticket(s) nach Betreff-Filter${truncated ? ` (geprüft wurden die neuesten ${n0} von ${total})` : ''}`
        : `${total} Ticket(s)${total > shown ? ` – angezeigt werden die neuesten ${shown}` : ''}`) +
        `.${silent ? ` · automatisch aktualisiert ${new Date().toLocaleTimeString('de-DE').slice(0, 5)}` : ''}`, 'ok');
    } catch (e) { msg('sMsg', '✖ ' + e.message, 'err'); }
  }
  $('sGo').addEventListener('click', () => busy($('sGo'), () => runSearch()));
  $('sText').addEventListener('keydown', e => { if (e.key === 'Enter') runSearch(); });

  function renderResults() {
    const res = ui.lastResult; if (!res) return;
    const bh = res.bookedHours, qc = $('sQc').checked;
    const cols = [['PRIORITY', 'Prio'], ['SID', 'ID'], ['TITEL', 'Betreff'], ['MATCHCODE', 'Kunde'], ['STATUS', 'Status'], ['ANLAGE_DATUM', 'Angelegt'],
      ['BEARBEITER_USER_ID', 'Bearbeiter'], ['SUM_STD', 'Std.'], ['MEMO_SUM_ABRSTD', 'abr.']];
    if (bh) cols.push(['_BSTD', 'Std. im Zeitraum'], ['_BABR', 'abr. im Zeitraum']);
    const rows = res.rows.map(r => ({ ...r, _BSTD: bh?.[r.SID]?.std ?? null, _BABR: bh?.[r.SID]?.abr ?? null }));
    const { key, desc } = ui.sort;
    const gb = $('sGroupBy').value, group = gb !== 'none';
    const stIdx = id => { const i = CFG.statuses.findIndex(x => x[0] === id); return i < 0 ? 99 : i; };
    const custName = r => (r.MATCHCODE || '').replace(/^\d+\s*-\s*/, '');
    const tops = topics();
    for (const r of rows) r._TOPIC = tops.find(t => topicHit(r.TITEL, t)) || null;
    // Gruppe: Schlüssel, Rang (Reihenfolge), Anzeige
    const G = {
      prio: { key: r => r.PRIORITY ?? null, rank: k => k ?? 99, html: k => prioHtml(k), text: k => prioInfo(k)[1] },
      topic: { key: r => r._TOPIC ? r._TOPIC.id : NO_TOPIC, rank: k => { const i = tops.findIndex(t => t.id === k); return i < 0 ? 1e6 : i; },
        html: k => k === NO_TOPIC ? '<span class="hint">∅ Ohne Thema</span>' : (t => t ? topicTag(t) : esc(k))(tops.find(t => t.id === k)), text: k => k === NO_TOPIC ? 'ohne Thema' : (tops.find(t => t.id === k) || {}).name || k },
      status: { key: r => r.STATUS, rank: stIdx, html: k => `<span class="dot" style="background:${statusInfo(k)[2]}"></span>${esc(statusInfo(k)[1])}`, text: k => statusInfo(k)[1] },
      cust: { key: r => custName(r), rank: k => k ? k.toLowerCase() : '\uffff', html: k => esc(k || '– ohne Kunde –'), text: k => k || 'ohne Kunde' },
      user: { key: r => r.BEARBEITER_USER_ID || '', rank: k => k ? userLabel(k).toLowerCase() : '\uffff', html: k => k ? esc(userLabel(k)) : '<span class="hint">∅ ohne Bearbeiter</span>', text: k => k ? userLabel(k) : 'ohne Bearbeiter' },
    }[gb];
    const cmp = (x, y) => {
      if (x == null || x === '') return y == null || y === '' ? 0 : -1;
      if (y == null || y === '') return 1;
      return typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), 'de', { numeric: true, sensitivity: 'base' });
    };
    const sortVal = r => key === 'MATCHCODE' ? custName(r) : key === 'STATUS' ? stIdx(r.STATUS) : r[key];
    rows.sort((a, b) => {
      if (group) { const c = cmp(G.rank(G.key(a)), G.rank(G.key(b))); if (c) return c; } // Gruppen in fester Reihenfolge
      return cmp(sortVal(a), sortVal(b)) * (desc ? -1 : 1) || (b.SID - a.SID);
    });
    syncSortUi();

    const tbl = el('table');
    const thr = el('tr');
    for (const [k, n] of cols) {
      const th = el('th', { textContent: n + (key === k ? (desc ? ' ↓' : ' ↑') : '') });
      th.addEventListener('click', () => { ui.sort = { key: k, desc: key === k ? !desc : false }; readFilters(); renderResults(); });
      thr.appendChild(th);
    }
    if (qc) thr.appendChild(el('th'));
    tbl.appendChild(el('thead')).appendChild(thr);
    const tb = el('tbody'); tbl.appendChild(tb);
    const sum = { std: 0, abr: 0, b: 0, ba: 0 };
    const sumRow = (label, s_, n, cls = '') => {
      const tf = el('tr', { className: cls });
      tf.innerHTML = `<td></td><td></td><td><b>${esc(label)} (${n})</b></td><td></td><td></td><td></td><td></td><td class="n"><b>${fmtH(s_.std)}</b></td><td class="n"><b>${fmtH(s_.abr)}</b></td>` +
        (bh ? `<td class="n"><b>${fmtH(s_.b)}</b></td><td class="n"><b>${fmtH(s_.ba)}</b></td>` : '') + (qc ? '<td></td>' : '');
      tb.appendChild(tf);
    };
    // Gruppen vorab bilden (Anzahl und Stunden stehen im Gruppenkopf; eingeklappte Gruppen zeigen nur den Kopf)
    const groups = [];
    for (const r of rows) {
      const k = group ? G.key(r) : '';
      let g = groups[groups.length - 1];
      if (!g || g.k !== k) groups.push(g = { k, rows: [], s: { std: 0, abr: 0, b: 0, ba: 0 } });
      g.rows.push(r); g.s.std += r.SUM_STD || 0; g.s.abr += r.MEMO_SUM_ABRSTD || 0; g.s.b += r._BSTD || 0; g.s.ba += r._BABR || 0;
    }
    ui.collapsedGroups ||= new Set();
    for (const g of groups) {
      const gid = gb + ':' + g.k, closed = group && ui.collapsedGroups.has(gid);
      if (group) {
        const gh = el('tr', { className: 'ghead' + (closed ? ' closed' : ''), title: 'Klick: Gruppe ein-/ausklappen' });
        gh.innerHTML = `<td colspan="${cols.length + (qc ? 1 : 0)}"><span class="gtog">${closed ? '▸' : '▾'}</span>${G.html(g.k)} <span class="gcnt">${g.rows.length} Ticket(s) · ${fmtH(g.s.std)} h${g.s.abr ? ` · abr. ${fmtH(g.s.abr)}` : ''}</span></td>`;
        gh.addEventListener('click', () => { closed ? ui.collapsedGroups.delete(gid) : ui.collapsedGroups.add(gid); renderResults(); });
        tb.appendChild(gh);
      }
      for (const r of g.rows) {
        for (const t of [sum]) { t.std += r.SUM_STD || 0; t.abr += r.MEMO_SUM_ABRSTD || 0; t.b += r._BSTD || 0; t.ba += r._BABR || 0; }
        if (closed) continue;
        const [, sn, sc] = statusInfo(r.STATUS);
        const tr = el('tr', { className: 'r' });
        const ttag = r._TOPIC && gb !== 'topic' ? ' ' + topicTag(r._TOPIC) : '';
        tr.innerHTML = `<td style="white-space:nowrap">${prioHtml(r.PRIORITY)}</td><td class="n">${r.SID}</td><td>${esc(r.TITEL)}${ttag}${remMark(r.SID)}</td><td>${esc(custName(r))}</td>
          <td><span class="dot" style="background:${sc}"></span>${esc(sn)}</td><td>${fmtDate(r.ANLAGE_DATUM)}</td><td>${esc(r.BEARBEITER_USER_ID || '')}</td>
          <td class="n">${fmtH(r.SUM_STD)}</td><td class="n">${fmtH(r.MEMO_SUM_ABRSTD)}</td>` +
          (bh ? `<td class="n">${fmtH(r._BSTD)}</td><td class="n">${fmtH(r._BABR)}</td>` : '');
        tr.title = 'Klick: öffnen · Mittelklick oder Strg+Klick: in neuem Tab im Hintergrund';
        wbRow(tr, ticketRoute(r.SID), () => openTicket(r.SID));
        if (qc) tr.appendChild(qcCell(r, 'Suche'));
        tb.appendChild(tr);
      }
      if (group && !closed && groups.length > 1) sumRow('Summe ' + G.text(g.k), g.s, g.rows.length, 'gsum');
    }
    sumRow('Summe', sum, rows.length, 'tsum');
    const box = $('sResults'); box.innerHTML = ''; box.appendChild(tbl);
  }
  $('sQc').checked = store.get('mdqt.searchQc', false) === true;
  $('sQc').addEventListener('change', () => { store.set('mdqt.searchQc', $('sQc').checked); renderResults(); });
  $('sReset').addEventListener('click', () => { ui.activeTpl = null; applyFilterState(defaultFilterState()); readFilters(); renderFavBar(); msg('sMsg', 'Filter zurückgesetzt.'); });

  // ================= ÜBERSICHT (Hauptseite) =================
  // Links: eigene Ticketliste mit gespeicherten Filtern. Rechts: Widget „Neue Tickets“ mit eigenem Filter,
  // prüft regelmäßig, markiert Ungesehenes (Zähler am Tab) und erlaubt „✋ Nehmen“ (Bearbeiter = ich).
  const DASH_KEY = 'mdqt.dash', NEW_KEY = 'mdqt.dashNew', SEEN_KEY = 'mdqt.dashSeen';
  const dashCfg = () => ({ users: [userItem('__ME__')], custs: [], queues: [], statuses: OPEN_STATUSES, group: false, ...store.get(DASH_KEY, {}) });
  const newCfg = () => ({ users: [userItem(NONE)], custs: [], queues: [], statuses: ['N', 'NR'], every: 2, pop: true, notText: '', view: 'list', ...store.get(NEW_KEY, {}) });
  const custSrc = async q => q && q.length >= 2 ? (await searchCustomersByTickets(q).catch(() => [])).map(c => { ui.custNames[c.id] = c.name; return { value: c.id, label: custLabel(c.id, c.name) }; }) : [];
  const queueSrc = async q => [...(!q || /^(o|oh|ohn|ohne)/.test(q) ? [{ value: NONE, label: '∅ ohne Queue' }] : []),
    ...(await loadQueues()).filter(x => !q || x.name.toLowerCase().includes(q)).map(x => ({ value: String(x.id), label: x.name }))];
  const userSrc = async q => [...(!q || 'ich'.includes(q) ? [userItem('__ME__')] : []), ...(!q || /^(o|oh|ohn|ohne)/.test(q) ? [userItem(NONE)] : []), ...(await userSource()(q))];
  const dashSave = patch => { store.set(DASH_KEY, { ...dashCfg(), ...patch }); };
  const newSave = patch => { store.set(NEW_KEY, { ...newCfg(), ...patch }); };
  const dUsers = multiPick($('dUsers'), { placeholder: 'alle Bearbeiter …', source: userSrc, onChange: () => { dashSave({ users: dUsers.items() }); dashLoad(); } });
  const dCusts = multiPick($('dCusts'), { placeholder: 'alle Kunden …', source: custSrc, onChange: () => { dashSave({ custs: dCusts.items() }); dashLoad(); } });
  const dQueues = multiPick($('dQueues'), { placeholder: 'alle Queues …', source: queueSrc, onChange: () => { dashSave({ queues: dQueues.items() }); dashLoad(); } });
  const nwUsers = multiPick($('nwUsers'), { placeholder: 'alle Bearbeiter …', source: userSrc, onChange: () => { newSave({ users: nwUsers.items() }); newSum(); newLoad(); } });
  const nwCusts = multiPick($('nwCusts'), { placeholder: 'alle Kunden …', source: custSrc, onChange: () => { newSave({ custs: nwCusts.items() }); newSum(); newLoad(); } });
  const nwQueues = multiPick($('nwQueues'), { placeholder: 'alle Queues …', source: queueSrc, onChange: () => { newSave({ queues: nwQueues.items() }); newSum(); newLoad(); } });
  // Status-Auswahl als Liste mit Häkchen
  function statusChips(box, sel, onChange, list = true) {
    box.innerHTML = '';
    for (const [id, name, color] of CFG.statuses) {
      const c = el('button', { type: 'button', className: 'chip' + (sel.has(id) ? ' sel' : '') }, `<span class="dot" style="background:${color}"></span>${esc(name)}`);
      c.addEventListener('click', () => { sel.has(id) ? sel.delete(id) : sel.add(id); statusChips(box, sel, onChange, list); onChange(); });
      box.appendChild(c);
    }
  }
  const dSel = new Set(dashCfg().statuses), nwSel = new Set(newCfg().statuses);
  const dStatusChanged = () => { dashSave({ statuses: [...dSel] }); dashLoad(); };
  statusChips($('dStatus'), dSel, dStatusChanged);
  statusChips($('nwStatus'), nwSel, () => { newSave({ statuses: [...nwSel] }); newSum(); newLoad(); });
  $('dOpen').addEventListener('click', () => { dSel.clear(); OPEN_STATUSES.forEach(x => dSel.add(x)); statusChips($('dStatus'), dSel, dStatusChanged); dStatusChanged(); });
  $('dAll').addEventListener('click', () => { dSel.clear(); statusChips($('dStatus'), dSel, dStatusChanged); dStatusChanged(); });
  ddSummary('ddDStatus', () => {
    if (!dSel.size || dSel.size === CFG.statuses.length) return ['alle', false];
    if (dSel.size === OPEN_STATUSES.length && OPEN_STATUSES.every(x => dSel.has(x))) return ['offene', false];
    return [dSel.size === 1 ? statusInfo([...dSel][0])[1] : `${dSel.size} gewählt`, true];
  }, ['dStatus'])();
  $('dGroup').checked = !!dashCfg().group;
  $('dGroup').addEventListener('change', () => { dashSave({ group: $('dGroup').checked }); dashRender(); });
  $('dQc').checked = !!dashCfg().qc;
  $('dQc').addEventListener('change', () => { dashSave({ qc: $('dQc').checked }); dashRender(); });
  $('nwEvery').value = String(newCfg().every); $('nwPop').checked = newCfg().pop !== false;
  $('nwEvery').addEventListener('change', () => newSave({ every: Number($('nwEvery').value) }));
  $('nwPop').addEventListener('change', () => newSave({ pop: $('nwPop').checked }));
  // Wörter im Betreff ausblenden (im Browser gefiltert; wirkt sofort auf die geladene Liste)
  $('nwNot').value = newCfg().notText || '';
  let nwNotTimer = null;
  $('nwNot').addEventListener('input', () => { clearTimeout(nwNotTimer); nwNotTimer = setTimeout(() => { newSave({ notText: $('nwNot').value.trim() }); newSum(); newRender(); }, 300); });
  const nwHidden = r => { const words = splitWords(newCfg().notText).map(w => w.toLowerCase()), t = String(r.TITEL || '').toLowerCase(); return words.some(w => t.includes(w)); };
  // gespeicherte Filter einsetzen (nach dem Laden der Benutzernamen, damit die Pillen lesbar sind)
  function dashApplyCfg() {
    const d = dashCfg(), n = newCfg(), fix = list => (list || []).map(u => typeof u === 'string' ? userItem(u) : u);
    dUsers.set(fix(d.users)); dCusts.set(d.custs || []); dQueues.set(d.queues || []);
    nwUsers.set(fix(n.users)); nwCusts.set(n.custs || []); nwQueues.set(n.queues || []);
    newSum();
  }
  function newSum() {
    const n = newCfg(), part = (l, all) => l.length ? l.map(x => x.label).join(', ') : all;
    const not = splitWords(n.notText);
    $('nwSum').textContent = `${part(n.users, 'alle Bearbeiter')} · ${part(n.queues, 'alle Queues')}${n.custs.length ? ' · ' + part(n.custs) : ''} · ${n.statuses.length ? n.statuses.map(x => statusInfo(x)[1]).join(', ') : 'alle Status'}${not.length ? ' · ohne „' + not.join('“, „') + '“' : ''}`;
  }
  const filterOf = c => ({ users: c.users.map(u => u.value), kndIds: c.custs.map(x => String(x.value)), queues: c.queues.map(x => String(x.value)), statuses: c.statuses, dateMode: 'none', text: '' });
  const dash = { rows: null, at: 0, seq: 0, newRows: null, newAt: 0, newSeq: 0, known: null };
  async function dashLoad(silent = false) {
    const seq = ++dash.seq;
    if (!silent) msg('dMsg', 'Lade …');
    try {
      const res = await searchTickets(filterOf(dashCfg()));
      if (seq !== dash.seq) return;
      dash.rows = res.rows; dash.total = res.total; dash.at = Date.now();
      dashRender(); msg('dMsg', '');
    } catch (e) { if (seq === dash.seq) msg('dMsg', '✖ ' + e.message, 'err'); }
  }
  function dashRender() {
    const box = $('dList'); box.innerHTML = '';
    const rows = [...(dash.rows || [])];
    $('dCount').textContent = dash.rows ? String(dash.total ?? rows.length) : '–';
    $('dLast').textContent = dash.at ? 'aktualisiert ' + new Date(dash.at).toLocaleTimeString('de-DE').slice(0, 5) : '';
    if (!dash.rows) return;
    if (!rows.length) { box.innerHTML = '<div class="hint" style="margin-top:8px">Keine Tickets für diese Filter.</div>'; return; }
    const stIdx = id => { const i = CFG.statuses.findIndex(x => x[0] === id); return i < 0 ? 99 : i; };
    const group = $('dGroup').checked, gs = dashCfg().groupSort || {}, qc = $('dQc').checked;
    // Sortierung je Status-Gruppe (z. B. „Neu“ nach Anlagedatum, „In Arbeit“ nach Priorität); ohne Gruppen: Priorität
    const byPrio = (a, b) => (a.PRIORITY ?? 99) - (b.PRIORITY ?? 99);
    const txt = (x, y) => String(x || '').localeCompare(String(y || ''), 'de', { numeric: true, sensitivity: 'base' });
    const DSORTS = {
      prio: byPrio,
      new: (a, b) => txt(b.ANLAGE_DATUM, a.ANLAGE_DATUM),
      old: (a, b) => txt(a.ANLAGE_DATUM, b.ANLAGE_DATUM),
      mod: (a, b) => txt(b.DATE_MODIFIED, a.DATE_MODIFIED),
      title: (a, b) => txt(a.TITEL, b.TITEL),
      cust: (a, b) => txt(String(a.MATCHCODE || '').replace(/^\d+\s*-\s*/, ''), String(b.MATCHCODE || '').replace(/^\d+\s*-\s*/, '')),
      std: (a, b) => (b.SUM_STD || 0) - (a.SUM_STD || 0),
    };
    const sortOf = st => DSORTS[group ? gs[st] : 'prio'] || byPrio;
    rows.sort((a, b) => (group ? stIdx(a.STATUS) - stIdx(b.STATUS) : 0) || sortOf(a.STATUS)(a, b) || b.SID - a.SID);
    const tbl = el('table', { className: 'dtbl' });
    tbl.innerHTML = '<thead><tr><th>Prio</th><th>ID</th><th>Betreff</th><th>Kunde</th><th>Status</th><th>Bearbeiter</th><th>Angelegt</th><th class="n">Std.</th>' + (qc ? '<th></th>' : '') + '</tr></thead>';
    const tb = el('tbody'); tbl.appendChild(tb);
    let cur = null;
    for (const r of rows) {
      if (group && r.STATUS !== cur) {
        cur = r.STATUS;
        const n = rows.filter(x => x.STATUS === cur).length, [, sn, sc] = statusInfo(cur);
        const gh = el('tr', { className: 'ghead dgh' }); gh.innerHTML = `<td colspan="${qc ? 9 : 8}"><div class="dghi"><span><span class="dot" style="background:${sc}"></span>${esc(sn)} <span class="gcnt">${n}</span></span></div></td>`;
        const st = cur, sel = el('select', { className: 'dgsort', title: `„${sn}“ sortieren nach …` });
        for (const [v, l] of [['prio', '↕ Priorität'], ['new', '↕ Angelegt: neueste zuerst'], ['old', '↕ Angelegt: älteste zuerst'], ['mod', '↕ Zuletzt geändert'], ['title', '↕ Betreff A–Z'], ['cust', '↕ Kunde A–Z'], ['std', '↕ Stunden: meiste zuerst']])
          sel.appendChild(el('option', { value: v, textContent: l }));
        sel.value = DSORTS[gs[st]] ? gs[st] : 'prio';
        sel.addEventListener('change', () => { dashSave({ groupSort: { ...(dashCfg().groupSort || {}), [st]: sel.value } }); dashRender(); });
        gh.querySelector('.dghi').appendChild(sel);
        tb.appendChild(gh);
      }
      const [, sn, sc] = statusInfo(r.STATUS), tp = topicOf(r.TITEL);
      const tr = el('tr', { className: 'r' });
      tr.innerHTML = `<td style="white-space:nowrap">${prioHtml(r.PRIORITY)}</td><td class="n">${r.SID}</td><td>${esc(r.TITEL)}${tp ? ' ' + topicTag(tp) : ''}${remMark(r.SID)}</td>
        <td>${esc(String(r.MATCHCODE || '').replace(/^\d+\s*-\s*/, ''))}</td><td style="white-space:nowrap"><span class="dot" style="background:${sc}"></span>${esc(sn)}</td>
        <td>${esc(r.BEARBEITER_USER_ID || '–')}</td><td>${fmtDate(r.ANLAGE_DATUM)}</td><td class="n">${fmtH(r.SUM_STD)}</td>`;
      tr.title = 'Klick: öffnen · Mittelklick oder Strg+Klick: in neuem Tab';
      wbRow(tr, ticketRoute(r.SID), () => openTicket(r.SID));
      // Priorität und Status direkt in der Liste ändern (sofort gespeichert)
      quickSelect(tr.children[0], r, 'PRIORITY', CFG.priorities.map(([id, n, c]) => [String(id), n, c]), String(r.PRIORITY ?? ''), v => Number(v), 'Priorität');
      quickSelect(tr.children[4], r, 'STATUS', CFG.statuses, r.STATUS, v => v, 'Status');
      if (qc) tr.appendChild(qcCell(r, 'Übersicht'));
      tb.appendChild(tr);
    }
    box.appendChild(tbl);
  }
  // Auswahlfeld in einer Tabellenzelle: ändert ein Ticketfeld sofort (frischer Stand aus MultiData, geprüftes Speichern)
  // Feld in einer Tabellenzelle schnell ändern: zeigt normalen Text (Punkt + Name), erst ein Klick öffnet die Auswahl;
  // Änderung wird sofort gespeichert (frischer Stand aus MultiData, geprüftes Update)
  function quickSelect(td, r, field, options, current, cast, what) {
    td.classList.remove('l'); td.innerHTML = '';
    const opts = options.some(o => String(o[0]) === String(current)) ? options : [...options, [current, current || '–', '#999']];
    const label = v => { const o = opts.find(x => String(x[0]) === String(v)) || [v, v || '–', '#999']; return [o[1], o[2]]; };
    const show = el('button', { type: 'button', className: 'qshow', title: `${what} ändern – klicken` });
    const paintShow = v => { const [n, c] = label(v); show.innerHTML = `<span class="${field === 'PRIORITY' ? 'flag' : 'dot'}" style="background:${c}"></span>${esc(n)}<span class="qcar">▾</span>`; };
    paintShow(current);
    const sel = el('select', { className: 'qsel', title: `${what} ändern (wird sofort gespeichert)` });
    for (const [id, n] of opts) sel.appendChild(el('option', { value: String(id), textContent: n }));
    sel.value = String(current); sel.style.display = 'none';
    const close = () => { sel.style.display = 'none'; show.style.display = ''; };
    for (const ev of ['click', 'mousedown', 'auxclick']) { sel.addEventListener(ev, e => e.stopPropagation()); show.addEventListener(ev, e => e.stopPropagation()); } // Zeile nicht öffnen
    show.addEventListener('click', () => {
      show.style.display = 'none'; sel.style.display = ''; sel.focus();
      try { sel.showPicker(); } catch { /* ältere Browser: Liste per Klick/Tastatur öffnen */ }
    });
    sel.addEventListener('blur', () => { if (!sel.disabled) close(); });
    sel.addEventListener('keydown', e => { if (e.key === 'Escape') { sel.value = String(current); close(); } });
    sel.addEventListener('change', async () => {
      const v = sel.value; sel.disabled = true; paintShow(v);
      try {
        const t = await ticketBySid(r.SID);
        if (!t) throw new Error(`Ticket ${r.SID} nicht gefunden.`);
        await updateTicket(t, { [field]: cast(v) });
        r[field] = cast(v); current = v;
        toast(`#${r.SID}: ${what} „${label(v)[0]}“ gespeichert.`, 'ok', 3000);
        dashLoad(true);
      } catch (e) { toast(e.message); sel.value = String(current); paintShow(current); }
      finally { sel.disabled = false; close(); }
    });
    td.append(show, sel);
  }
  // --- Widget „Neue Tickets“ ---
  const ago = iso => {
    const m = Math.round((Date.now() - new Date(iso).getTime()) / 60000);
    return !isFinite(m) ? '' : m < 1 ? 'gerade eben' : m < 60 ? `vor ${m} Min.` : m < 1440 ? `vor ${Math.round(m / 60)} Std.` : `vor ${Math.round(m / 1440)} Tg.`;
  };
  async function newLoad() {
    const seq = ++dash.newSeq;
    try {
      const res = await searchTickets(filterOf(newCfg()), { take: 60, cols: [...TICKET_COLS, 'ERRQ_ID'] }); // mit Queue für Farben/Spalten
      if (seq !== dash.newSeq) return;
      const rows = res.rows.sort((a, b) => b.SID - a.SID);
      // neu seit der letzten Prüfung → Pop-up (nicht beim ersten Laden)
      const before = dash.known;
      dash.known = new Set(rows.map(r => r.SID));
      const fresh = before ? rows.filter(r => !before.has(r.SID) && !nwHidden(r)) : [];
      if (fresh.length) sndNotify('new', fresh.map(r => r.SID));
      if (fresh.length && newCfg().pop !== false && !(ui.tab === 'dash' && panel.classList.contains('open') && !document.hidden))
        toast(fresh.length === 1 ? `🆕 Neues Ticket #${fresh[0].SID} ${fresh[0].TITEL || ''}` : `🆕 ${fresh.length} neue Tickets`, 'ok', 8000);
      dash.newRows = rows; dash.newAt = Date.now();
      newRender();
    } catch (e) { if (seq === dash.newSeq) $('nwLast').textContent = '✖ ' + e.message; }
  }
  const seenSet = () => new Set(store.get(SEEN_KEY, []));
  // Queue-Farben: feste Reihenfolge der Queue-Liste, ruhige Töne; „ohne Queue“ grau
  const Q_COLORS = ['#0ea5e9', '#8b5cf6', '#f59e0b', '#10b981', '#ef4444', '#ec4899', '#6366f1', '#14b8a6', '#84cc16', '#f97316', '#06b6d4', '#a855f7'];
  const queueInfo = id => {
    const list = QUEUES || [], i = list.findIndex(q => String(q.id) === String(id));
    return id == null || id === '' ? { name: 'ohne Queue', color: '#94a3b8', idx: 1e6 } : { name: i < 0 ? 'Queue ' + id : list[i].name, color: Q_COLORS[(i < 0 ? Number(id) || 0 : i) % Q_COLORS.length], idx: i < 0 ? 1e5 : i };
  };
  const nwView = () => newCfg().view || 'list';
  $('nwView').value = nwView();
  $('nwView').addEventListener('change', () => { newSave({ view: $('nwView').value }); loadQueues().catch(() => null).then(newRender); });
  function newRender() {
    const view = nwView();
    panel.querySelector('section[data-tab=dash] .dgrid').classList.toggle('nwwide', view === 'cols');
    if (view !== 'list' && !QUEUES) loadQueues().then(() => newRender()).catch(() => null);
    const all = dash.newRows || [], rows = all.filter(r => !nwHidden(r)), hidden = all.length - rows.length, seen = seenSet();
    const box = $('nwList');
    box.innerHTML = '';
    $('nwCount').textContent = dash.newRows ? String(rows.length) : '–';
    $('nwLast').textContent = dash.newAt ? `geprüft ${new Date(dash.newAt).toLocaleTimeString('de-DE').slice(0, 5)} · alle ${newCfg().every} Min.${hidden ? ` · ${hidden} ausgeblendet` : ''}` : '';
    // Spalten je Queue: eine Spalte pro Queue (Reihenfolge wie in MultiData), sonst eine Liste
    let target = box;
    const cols = view === 'cols' ? el('div', { className: 'nwcols' }) : null;
    const colOf = {};
    if (cols) {
      box.appendChild(cols);
      const ids = [...new Set(rows.map(r => r.ERRQ_ID ?? ''))].sort((a, b) => queueInfo(a).idx - queueInfo(b).idx);
      for (const id of ids) {
        const qi = queueInfo(id), n = rows.filter(r => (r.ERRQ_ID ?? '') === id).length;
        const c = el('div', { className: 'nwcol' }); c.style.setProperty('--qc', qi.color);
        c.innerHTML = `<div class="nwch"><span class="qdot"></span><span class="qn"></span><span class="cnt">${n}</span></div>`;
        c.querySelector('.qn').textContent = qi.name;
        cols.appendChild(c); colOf[id] = c;
      }
    }
    for (const r of rows) {
      const it = el('div', { className: 'nwi' + (seen.has(r.SID) ? '' : ' fresh') + (view !== 'list' ? ' qc' : '') });
      if (view !== 'list') it.style.setProperty('--qc', queueInfo(r.ERRQ_ID).color);
      target = cols ? colOf[r.ERRQ_ID ?? ''] : box;
      it.innerHTML = `<a class="nwt"><span class="nwid">${prioHtml(r.PRIORITY).replace(/<\/span>.*/, '</span>')}#${r.SID}</span> <span class="nwtt"></span></a>
        <div class="nwm"><span class="nwc"></span><span class="hint">${esc(ago(r.ANLAGE_DATUM))}</span></div>
        <div class="nwb"><span class="dot" style="background:${statusInfo(r.STATUS)[2]}"></span><span class="hint">${esc(statusInfo(r.STATUS)[1])}${r.BEARBEITER_USER_ID ? ' · ' + esc(r.BEARBEITER_USER_ID) : ''}</span><span style="flex:1"></span>
          <button type="button" class="btn sm" data-a="take" title="Ticket übernehmen (Bearbeiter = ich)">✋ Nehmen</button></div>`;
      it.querySelector('.nwtt').textContent = r.TITEL || '';
      { const rm = remMark(r.SID); if (rm) it.querySelector('.nwtt').insertAdjacentHTML('afterend', rm); }
      it.querySelector('.nwc').textContent = String(r.MATCHCODE || '').replace(/^\d+\s*-\s*/, '');
      if (view === 'color') { const q = el('span', { className: 'qtag', textContent: queueInfo(r.ERRQ_ID).name }); it.querySelector('.nwb .hint').before(q); }
      wbLink(it.querySelector('.nwt'), ticketRoute(r.SID), () => { markSeen([r.SID]); openTicket(r.SID); });
      confirmBtn(it.querySelector('[data-a=take]'), 'Nehmen?', async () => {
        try {
          const [t, mid] = await Promise.all([ticketBySid(r.SID), me()]);
          if (!t) throw new Error(`Ticket ${r.SID} nicht gefunden.`);
          if (t.BEARBEITER_USER_ID && t.BEARBEITER_USER_ID !== mid) throw new Error(`#${r.SID} wurde inzwischen von ${t.BEARBEITER_USER_ID} übernommen.`);
          await updateTicket(t, { BEARBEITER_USER_ID: mid });
          markSeen([r.SID]); log('Ticket übernommen', `#${r.SID} ${r.TITEL || ''}`);
          toast(`#${r.SID} gehört jetzt dir.`, 'ok', 4000);
          newLoad(); dashLoad(true);
        } catch (e) { toast(e.message); }
      });
      target.appendChild(it);
    }
    if (dash.newRows && !rows.length) box.innerHTML = '<div class="hint" style="margin-top:6px">Keine neuen Tickets 🎉</div>';
    updateDashBadge();
  }
  function markSeen(sids) { const s = seenSet(); sids.forEach(x => s.add(x)); store.set(SEEN_KEY, [...s].slice(-500)); updateDashBadge(); }
  function updateDashBadge() {
    const seen = seenSet(), n = (dash.newRows || []).filter(r => !seen.has(r.SID) && !nwHidden(r)).length;
    $('bDash').textContent = (n + remDue().length) || '';
  }
  // --- Erinnerungen: ab „Vorlauf“ (Standard 30 Min.) vor dem Zeitpunkt ganz oben in der Übersicht ---
  const remLead = () => { const v = Number(settings().remLead ?? 30); return (isNaN(v) ? 30 : v) * 60e3; };
  const remAll = () => store.get(REM_KEY, []).sort((a, b) => a.at - b.at);
  const remDue = () => remAll().filter(x => x.at - remLead() <= Date.now() && !(x.until > Date.now()));
  const remSave = list => { store.set(REM_KEY, list); renderReminders(); updateDashBadge(); };
  const remWhen = at => {
    const m = Math.round((at - Date.now()) / 60000), hm = new Date(at).toLocaleTimeString('de-DE').slice(0, 5);
    const day = new Date(at).toDateString() === new Date().toDateString() ? '' : new Date(at).toLocaleDateString('de-DE', { weekday: 'short', day: '2-digit', month: '2-digit' }) + ' ';
    return { text: day + hm, rel: m > 0 ? `in ${m < 60 ? m + ' Min.' : Math.round(m / 60) + ' Std.'}` : m === 0 ? 'jetzt' : `seit ${-m < 60 ? -m + ' Min.' : Math.round(-m / 60) + ' Std.'} fällig`, late: m <= 0 };
  };
  // Zeichen „⏰ 14:30“ an Tickets mit Erinnerung (Meine Tickets, Neue Tickets, Suche); Tooltip mit Zeit und Notiz
  function remMark(sid) {
    const list = remAll().filter(x => Number(x.sid) === Number(sid));
    if (!list.length) return '';
    const w = remWhen(list[0].at), due = remDue().some(x => Number(x.sid) === Number(sid));
    const tip = list.map(x => { const v = remWhen(x.at); return `Erinnerung ${v.text} (${v.rel})${x.note ? ' – ' + x.note : ''}`; }).join('\n');
    return `<span class="remk${due ? ' due' : ''}" title="${esc(tip)}">⏰ ${esc(w.text)}${list.length > 1 ? ' +' + (list.length - 1) : ''}</span>`;
  }
  // Listen neu zeichnen, wenn sich Erinnerungen ändern (angelegt, erledigt, fällig geworden)
  let remSig = '';
  function remMarksRefresh() {
    const sig = JSON.stringify(remAll().map(x => [x.sid, x.at])) + '|' + remDue().map(x => x.id).join(',');
    if (sig === remSig) return;
    const first = !remSig; remSig = sig;
    if (first) return;
    if (dash.rows) dashRender();
    if (dash.newRows) newRender();
    if (ui.lastResult && typeof renderResults === 'function') renderResults();
  }
  function renderReminders() {
    remMarksRefresh();
    const all = remAll(), due = remDue(), dueIds = new Set(due.map(x => x.id)), plan = all.filter(x => !dueIds.has(x.id));
    $('rmTile').style.display = all.length ? '' : 'none';
    $('rmCount').textContent = due.length ? String(due.length) : '';
    const row = (x, isDue) => {
      const w = remWhen(x.at), r = el('div', { className: 'rmrow' + (isDue ? ' due' : '') + (w.late ? ' late' : '') });
      r.innerHTML = `<span class="rmt"><b></b><span></span></span><a class="ul"><b>#${esc(x.sid)}</b> <span></span></a><span class="rmn"></span><span style="flex:1"></span>`;
      r.querySelector('.rmt b').textContent = w.text; r.querySelector('.rmt span').textContent = !isDue && x.until > Date.now() ? `zurückgestellt bis ${new Date(x.until).toLocaleTimeString('de-DE').slice(0, 5)}` : w.rel;
      r.querySelector('.ul span').textContent = x.title; r.querySelector('.rmn').textContent = x.note || x.cust || '';
      wbLink(r.querySelector('.ul'), ticketRoute(x.sid), () => openTicket(x.sid));
      if (isDue) {
        const snooze = el('button', { type: 'button', className: 'btn sm sec', textContent: '+15 Min.', title: 'In 15 Minuten erneut erinnern' });
        snooze.addEventListener('click', () => remSave(store.get(REM_KEY, []).map(y => y.id === x.id ? { ...y, until: Date.now() + 15 * 60e3, notified: false } : y)));
        r.appendChild(snooze);
      }
      const done = el('button', { type: 'button', className: 'btn sm' + (isDue ? '' : ' sec'), textContent: isDue ? '✓ Erledigt' : '✕', title: isDue ? 'Erinnerung erledigt – entfernen' : 'Erinnerung löschen' });
      done.addEventListener('click', () => remSave(store.get(REM_KEY, []).filter(y => y.id !== x.id)));
      r.appendChild(done);
      return r;
    };
    const box = $('rmList'); box.innerHTML = '';
    for (const x of due) box.appendChild(row(x, true));
    if (!due.length) box.innerHTML = '<div class="hint" style="padding:2px">Gerade nichts fällig.</div>';
    const pb = $('rmPlanList'); pb.innerHTML = '';
    for (const x of plan) pb.appendChild(row(x, false));
    $('rmPlanCount').textContent = `(${plan.length})`;
    $('rmPlan').style.display = plan.length ? '' : 'none';
  }
  // fällig werdende Erinnerungen melden (einmal je Erinnerung, auch wenn ein anderer Reiter offen ist)
  function checkReminders() {
    const due = remDue().filter(x => !x.notified);
    if (due.length) {
      for (const x of due) { const w = remWhen(x.at); toast(`⏰ Erinnerung ${w.text} (${w.rel}): #${x.sid} ${x.title}${x.note ? ' – ' + x.note : ''}`, 'warn', 15000); }
      const ids = new Set(due.map(x => x.id));
      store.set(REM_KEY, store.get(REM_KEY, []).map(y => ids.has(y.id) ? { ...y, notified: true } : y));
    }
    renderReminders(); updateDashBadge();
  }
  persistDetails($('rmPlan'), 'dash.remPlan', false);
  // --- AleRt: Handy-Meldung bei neuen Tickets (eigener Filter, ⚙ → „📱 AleRt“) ---
  // Schickt NUR die Anzahl neuer Tickets an die AleRt-App auf diesem PC – keine Nummer, kein Betreff, kein Kunde.
  const AL_KEY = 'mdqt.aleRt', AL_KNOWN = 'mdqt.aleRtKnown';
  const alCfg = () => ({ on: false, queues: [], custs: [], statuses: ['N', 'NR'], every: 2, url: 'http://127.0.0.1:8090', ...store.get(AL_KEY, {}) });
  const alSave = patch => store.set(AL_KEY, { ...alCfg(), ...patch });
  const alKey = c => JSON.stringify([c.queues.map(x => String(x.value)).sort(), c.custs.map(x => String(x.value)).sort(), [...c.statuses].sort()]);
  const alNote = t => { $('alMsg').textContent = t; };
  // Läuft die Werkbank im Tickets-Tab von AleRt, direkt dorthin melden (keine Adresse nötig)
  const alInApp = () => !!(window.__aleRt && typeof window.__aleRt.ticket === 'function');
  async function alSend(count, test = false) {
    if (alInApp()) {
      const r = await window.__aleRt.ticket(count, test);
      if (r && r.ok === false && r.error) throw new Error(r.error);
      return;
    }
    const url = String(alCfg().url || 'http://127.0.0.1:8090').trim().replace(/\/+$/, '') + '/v1/ticket';
    const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ count, test }) });
    if (!r.ok) throw new Error(`AleRt antwortet mit HTTP ${r.status}`);
  }
  let alBusy = false, alLast = 0;
  async function alTick(force = false) {
    const c = alCfg();
    if (!c.on || !ui.initDone || alBusy) return;
    if (!force && Date.now() - alLast < (Number(c.every) || 2) * 60e3) return;
    alBusy = true; alLast = Date.now();
    try {
      const res = await searchTickets({ users: [], kndIds: c.custs.map(x => String(x.value)), queues: c.queues.map(x => String(x.value)),
        statuses: c.statuses, dateMode: 'none', text: '' }, { take: 100 });
      const sids = res.rows.map(r => r.SID), key = alKey(c), st = store.get(AL_KNOWN, null);
      const time = new Date().toLocaleTimeString('de-DE').slice(0, 5);
      // neuer/geänderter Filter: aktuellen Stand merken, nichts melden
      if (!st || st.key !== key) { store.set(AL_KNOWN, { key, sids: sids.slice(-1000) }); alNote(`✔ aktiv · ${sids.length} passende Tickets als bekannt gemerkt (${time})`); return; }
      const known = new Set(st.sids), fresh = sids.filter(s => !known.has(s));
      if (fresh.length) await alSend(fresh.length); // schlägt das fehl, bleiben sie „neu“ → nächster Versuch
      store.set(AL_KNOWN, { key, sids: [...new Set([...st.sids, ...sids])].slice(-1000) });
      alNote(`✔ geprüft ${time}${fresh.length ? ` · ${fresh.length} neue gemeldet` : ''}`);
    } catch (e) { alNote('✖ ' + e.message + (/fetch|network|Failed/i.test(e.message) ? ' – läuft AleRt?' : '')); }
    finally { alBusy = false; }
  }
  const alQueues = multiPick($('alQueues'), { placeholder: 'alle Queues …', source: queueSrc, onChange: () => { alSave({ queues: alQueues.items() }); alTick(true); } });
  const alCusts = multiPick($('alCusts'), { placeholder: 'alle Kunden …', source: custSrc, onChange: () => { alSave({ custs: alCusts.items() }); alTick(true); } });
  const alSel = new Set(alCfg().statuses);
  statusChips($('alStatus'), alSel, () => { alSave({ statuses: [...alSel] }); alTick(true); });
  { const c = alCfg(); alQueues.set(c.queues); alCusts.set(c.custs); $('alOn').checked = !!c.on; $('alEvery').value = String(c.every); $('alUrl').value = c.url;
    if (alInApp()) { $('alUrl').disabled = true; $('alUrl').value = ''; $('alUrl').placeholder = 'läuft in AleRt – nicht nötig'; } }
  $('alOn').addEventListener('change', () => { alSave({ on: $('alOn').checked }); if ($('alOn').checked) alTick(true); else alNote('aus'); });
  $('alEvery').addEventListener('change', () => alSave({ every: Number($('alEvery').value) || 2 }));
  $('alUrl').addEventListener('change', () => alSave({ url: $('alUrl').value.trim() || 'http://127.0.0.1:8090' }));
  $('alTest').addEventListener('click', ev => busy(ev.target, async () => {
    try { await alSend(1, true); alNote('✔ Test an AleRt gesendet – schau aufs Handy.'); }
    catch (e) { alNote('✖ AleRt nicht erreichbar (' + e.message + ') – läuft AleRt auf diesem PC?'); }
  }));
  // nur ein Werkbank-Tab prüft (sonst doppelte Meldungen)
  const alStart = () => setInterval(() => alTick(), 20e3);
  if (navigator.locks && navigator.locks.request) navigator.locks.request('mdqt-alert-leader', () => { alStart(); return new Promise(() => {}); });
  else alStart();
  // Übersicht sichtbar: Liste laden, ungesehene neue Tickets nach kurzer Zeit als gesehen markieren (Hervorhebung bleibt bis zum nächsten Laden)
  let seenTimer = null;
  // --- Ticket-Updates: Antworten, Kommentare, Änderungen … aus der Inbox (nur Nummer, Betreff, Art), mit ✕ entfernen ---
  const UPD_LABEL = { reply: '✉ Antwort', comment: '💬 Kommentar', change: '✎ Änderung', assign: '🆕 Zugewiesen', reopen: '🔁 Wieder neu', due: '⏰ Termin', md: '🔔 Nachricht' };
  // Kategorien (Typen), die in der Kachel ausgeblendet sind – gespeichert
  const UPD_HIDE = 'mdqt.updHide';
  const updHidden = () => new Set(store.get(UPD_HIDE, []));
  // sichtbare Einträge der letzten 14 Tage, neueste zuerst
  const updItems = () => {
    const since = addDays(todayStr(), -14), hide = updHidden();
    return Object.values(inboxState().items).filter(i => !i.dismissed && !hide.has(i.type) && (i.date || i.found || '').slice(0, 10) >= since)
      .sort((a, b) => String(b.date || b.found).localeCompare(String(a.date || a.found)));
  };
  function renderUpdTypes() {
    const box = $('uTypes'), hide = updHidden(); box.innerHTML = '';
    for (const [k, n] of Object.entries(UPD_LABEL)) {
      const c = el('button', { type: 'button', className: 'chip' + (hide.has(k) ? '' : ' sel'), textContent: n });
      c.addEventListener('click', () => { const h = updHidden(); h.has(k) ? h.delete(k) : h.add(k); store.set(UPD_HIDE, [...h]); renderUpdates(); });
      box.appendChild(c);
    }
  }
  ddSummary('ddUTypes', () => {
    const all = Object.keys(UPD_LABEL), shown = all.filter(k => !updHidden().has(k));
    return [shown.length === all.length ? 'alle' : shown.length === 0 ? 'keine' : shown.length === 1 ? UPD_LABEL[shown[0]] : `${shown.length} von ${all.length}`, shown.length !== all.length];
  }, ['uTypes'])();
  function renderUpdates() {
    renderUpdTypes();
    const box = $('uList'), items = updItems();
    // je Ticket eine Zeile: die neueste Änderung; ältere stecken in „+N“ und werden mit entfernt bzw. als gelesen markiert
    const groups = new Map();
    for (const i of items) { const k = i.sid ? 'sid:' + i.sid : i.key; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(i); }
    const list = [...groups.values()];
    $('uCount').textContent = String(list.length);
    $('uClear').style.display = list.length ? '' : 'none';
    box.innerHTML = '';
    for (const g of list.slice(0, 60)) {
      const i = g[0], unread = g.some(x => !x.read);
      // alle Einträge dieses Tickets (auch ausgeblendete Kategorien) gemeinsam gelesen/entfernt
      const keys = i.sid ? Object.values(inboxState().items).filter(x => x.sid === i.sid && !x.dismissed).map(x => x.key) : g.map(x => x.key);
      const r = el('div', { className: 'urow' + (unread ? ' unread' : '') });
      r.innerHTML = `<span class="ut ut-${esc(i.type)}">${esc(UPD_LABEL[i.type] || i.type)}</span><a class="ul"><b>${i.sid ? '#' + esc(i.sid) : ''}</b> <span></span></a>
        ${g.length > 1 ? `<span class="umore" title="${esc(g.slice(1).map(x => `${fmtDateTime(x.date || x.found)} – ${UPD_LABEL[x.type] || x.type}`).join('\n'))}">+${g.length - 1}</span>` : ''}
        <span class="hint" title="${esc(fmtDateTime(i.date || i.found))}">${esc(ago(i.date || i.found))}</span><button type="button" class="ux" title="Entfernen (angeschaut)">✕</button>`;
      r.querySelector('.ul span').textContent = i.title || '';
      const a = r.querySelector('.ul');
      if (i.sid) wbLink(a, ticketRoute(i.sid), () => { setInboxRead(keys, true); updateBadges(); renderUpdates(); openTicket(i.sid); });
      else a.addEventListener('click', () => { setInboxRead(keys, true); updateBadges(); renderUpdates(); });
      r.querySelector('.ux').addEventListener('click', e => { e.stopPropagation(); dismissInbox(keys); updateBadges(); renderUpdates(); });
      box.appendChild(r);
    }
    if (list.length > 60) box.appendChild(el('div', { className: 'hint', textContent: `… und ${list.length - 60} weitere – im Reiter 📥 Inbox.` }));
    if (!list.length) box.innerHTML = `<div class="hint" style="padding:4px 2px">Keine neuen Updates${updHidden().size ? ' in den gewählten Kategorien' : ''}.${inboxState().last ? '' : ' (Die Inbox wird beim ersten Mal geladen …)'}</div>`;
  }
  confirmBtn($('uClear'), 'Wirklich alle?', async () => {
    dismissInbox(updItems().map(i => i.key));
    updateBadges(); renderUpdates();
  });
  $('uClear').addEventListener('click', e => e.preventDefault()); // Klick im Kopf soll die Kachel nicht zuklappen
  persistDetails($('uTile'), 'dash.updates', true);
  function dashShow() {
    renderUpdates(); renderReminders();
    if (!dash.applied) { dash.applied = true; loadUsers().catch(() => null).then(dashApplyCfg); }
    if (!dash.rows || Date.now() - dash.at > 60e3) dashLoad(!!dash.rows);
    if (!dash.newRows || Date.now() - dash.newAt > 60e3) newLoad();
    clearTimeout(seenTimer);
    seenTimer = setTimeout(() => { if (ui.tab === 'dash' && dash.newRows) markSeen(dash.newRows.map(r => r.SID)); }, 4000);
  }
  $('dReload').addEventListener('click', ev => busy(ev.target, () => dashLoad()));
  $('nwReload').addEventListener('click', ev => busy(ev.target, () => newLoad()));
  persistDetails($('nwFilter'), 'dash.newFilter', false);
  // regelmäßig: Widget nach Intervall (auch wenn ein anderer Reiter offen ist), Liste nur, wenn die Übersicht sichtbar ist
  setInterval(() => {
    if (!ui.initDone) return;
    checkReminders();
    if (!dash.applied) { dash.applied = true; loadUsers().catch(() => null).then(dashApplyCfg); }
    if (Date.now() - dash.newAt > newCfg().every * 60e3 - 5000) newLoad();
    const typing = document.activeElement && document.activeElement.closest && document.activeElement.closest('section[data-tab=dash]');
    if (ui.tab === 'dash' && !document.hidden && panel.classList.contains('open') && !typing && Date.now() - dash.at > CFG.pollSearchSec * 1000) dashLoad(true);
  }, 20000);
  bus.on('tickets', () => { if (dash.rows && ui.tab === 'dash') setTimeout(() => dashLoad(true), 800); if (dash.newRows) setTimeout(newLoad, 900); });

  // ================= KONTAKT & TELEFON =================
  // Kontaktfelder aus dem Ticket (alle Felder) und der Firmenadresse. Telefonnummern: Anruf über Teams (bzw. tel:) oder kopieren.
  const PHONE_KEY = /(^|_)(TEL|PHONE|FON|MOBIL|HANDY|DURCHWAHL)/i; // „(^|_)“: nicht in TITEL, HOTEL …
  const FAX_KEY = /FAX/i;
  const CONTACT_KEY = /(^|_)(TEL|PHONE|FON|MOBIL|HANDY|FAX|DURCHWAHL|ANSPRECH|KONTAKT|CONTACT|ASP|E_?MAIL|ANREDE|VORNAME|ZUNAME|NACHNAME|STRASSE|STR|PLZ|ORT|ABTEILUNG|POSITION)/i;
  const CONTACT_SKIP = new Set([...TICKET_DETAIL_COLS, 'EMAIL_TO', 'EMAIL_CC', 'ROW_ID', 'ERRQ_ID', 'ERR_ID', 'ABT_ID']);
  const LABEL_WORDS = { ASP: 'Ansprechpartner', ANSPRECH: 'Ansprechpartner', TEL: 'Telefon', TELEFON: 'Telefon', MOBIL: 'Mobil', HANDY: 'Handy', FAX: 'Fax', PHONE: 'Telefon',
    STRASSE: 'Straße', STR: 'Straße', PLZ: 'PLZ', ORT: 'Ort', EMAIL: 'E-Mail', MAIL: 'E-Mail', NAME: 'Name', VORNAME: 'Vorname', ZUNAME: 'Nachname', NACHNAME: 'Nachname',
    ABTEILUNG: 'Abteilung', ANREDE: 'Anrede', DURCHWAHL: 'Durchwahl', KONTAKT: 'Kontakt', POSITION: 'Position', NR: 'Nr.' };
  const fieldLabel = k => {
    const last = String(k).split('__').pop().replace(/^(MEMO|FK)_/, '');
    const pre = /ASP|ANSPRECH|KONTAKT/i.test(k) && !/ASP|ANSPRECH|KONTAKT/i.test(last) ? 'Ansprechpartner · ' : '';
    return pre + last.split('_').filter(Boolean).map(w => LABEL_WORDS[w.toUpperCase()] || (w.charAt(0).toUpperCase() + w.slice(1).toLowerCase())).join(' ');
  };
  const showVal = v => v != null && typeof v !== 'object' && String(v).trim() !== '' && String(v).length <= 300;
  const isPhoneKey = k => PHONE_KEY.test(k) && !FAX_KEY.test(k) && !/(_ID|_SID)$/i.test(k);
  // Telefonnummer → internationales Format (+49 …) für Teams/tel:
  function e164(raw) {
    let n = String(raw || '').replace(/\(0\)/g, '').replace(/[^\d+]/g, '');
    const cc = String(settings().phoneCountry || '+49').replace(/[^\d+]/g, '') || '+49';
    if (n.startsWith('00')) n = '+' + n.slice(2);
    else if (n.startsWith('0')) n = cc + n.slice(1);
    else if (!n.startsWith('+') && n.length > 6) n = cc + n;
    return n.length >= 6 ? n : '';
  }
  const callUrl = num => settings().callMode === 'tel' ? 'tel:' + num : 'https://teams.microsoft.com/l/call/0/0?users=4:' + encodeURIComponent(num);
  // Firmenadresse über die Firmensuche des Dialogs „Ticket anlegen“ (Name muss eindeutig passen)
  const addrCache = {};
  async function firmAddress(t) {
    const name = String(t.MATCHCODE || '').replace(/^\d+\s*-\s*/, '').trim();
    if (name.length < 3) return null;
    if (name in addrCache) return addrCache[name];
    const rows = await searchAddresses(name.slice(0, 40)).catch(() => []);
    const same = rows.filter(r => normName(r.MATCH) === normName(name));
    return (addrCache[name] = same.length === 1 ? same[0] : rows.length === 1 ? rows[0] : null);
  }
  async function renderContact(box, t) {
    const sid = t.SID;
    let all = null, addr = null, err = null;
    try { [all, addr] = await Promise.all([ticketAllFields(sid), firmAddress(t)]); } catch (e) { err = e; }
    if (!box.isConnected || !ui.ticket || ui.ticket.SID !== sid) return;
    // Kandidaten: Ticketfelder (t:) und Firmenfelder (a:)
    const cand = [];
    for (const [src, row] of [['t', all], ['a', addr]]) if (row) for (const [k, v] of Object.entries(row)) {
      if (!showVal(v) || (src === 't' && CONTACT_SKIP.has(k)) || /^(ROW_ID|SID|KND_ID|MATCH)$/.test(k)) continue;
      cand.push({ id: src + ':' + k, src, k, v: String(v).trim(), auto: CONTACT_KEY.test(k) });
    }
    const chosen = settings().contactFields; // null = automatisch
    const shown = cand.filter(c => chosen ? chosen.includes(c.id) : c.auto);
    box.innerHTML = '';
    const row = (label, valueNode, extra = []) => { const r = el('div', { className: 'crow' }); r.append(el('span', { className: 'cl', textContent: label }), valueNode, ...extra); box.appendChild(r); return r; };
    const copyBtn = (text, title = 'Kopieren', hover = false) => {
      const b = el('button', { type: 'button', className: 'btn sm sec' + (hover ? ' cp' : ''), textContent: '📋', title });
      b.addEventListener('click', async () => { try { await copyText(text); b.textContent = '✔'; setTimeout(() => { b.textContent = '📋'; }, 1500); } catch (e) { toast('Kopieren nicht möglich: ' + e.message); } });
      return b;
    };
    const textNode = v => el('span', { className: 'cv', textContent: v });
    // E-Mail-Empfänger des Tickets
    if (t.EMAIL_TO) row('An', textNode(t.EMAIL_TO), [copyBtn(t.EMAIL_TO, 'Adresse kopieren', true)]);
    if (t.EMAIL_CC) row('Cc', textNode(t.EMAIL_CC), [copyBtn(t.EMAIL_CC, 'Adressen kopieren', true)]);
    // Firmenadresse (Straße, PLZ, Ort) in einer Zeile
    const disp = [...shown]; // Anzeige (Auswahl in „⚙ Felder“ bleibt feldweise)
    const part = re => disp.find(c => c.src === 'a' && re.test(c.k));
    const [aStr, aPlz, aOrt] = [part(/(^|_)STR/i), part(/(^|_)PLZ/i), part(/(^|_)ORT/i)];
    const adrParts = [aStr, aPlz, aOrt].filter(Boolean);
    if (adrParts.length >= 2) {
      const adr = [aStr && aStr.v, [aPlz && aPlz.v, aOrt && aOrt.v].filter(Boolean).join(' ')].filter(Boolean).join(', ');
      disp.splice(disp.indexOf(adrParts[0]), 0, { id: '_adr', src: 'a', k: 'ADRESSE', v: adr });
      for (const x of adrParts) disp.splice(disp.indexOf(x), 1);
    }
    for (const c of disp) {
      const label = (c.src === 'a' ? 'Firma · ' : '') + fieldLabel(c.k);
      const num = isPhoneKey(c.k) ? e164(c.v) : '';
      if (num) {
        const a = el('a', { className: 'cv ph', textContent: c.v, href: callUrl(num), target: '_blank', rel: 'noopener', title: (settings().callMode === 'tel' ? 'Anrufen (Standard-App)' : 'Mit Teams anrufen') + ': ' + num });
        const call = el('a', { className: 'btn sm', textContent: settings().callMode === 'tel' ? '📞 Anrufen' : '📞 Teams', href: callUrl(num), target: '_blank', rel: 'noopener', title: a.title });
        for (const x of [a, call]) x.addEventListener('click', () => log('Anruf gestartet', `#${t.SID}: ${num}`));
        row(label, a, [call, copyBtn(num, 'Nummer kopieren (' + num + ')')]).title = c.k;
      } else row(label, textNode(c.v), [copyBtn(c.v, 'Kopieren', true)]).title = c.k;
    }
    if (err) box.appendChild(el('div', { className: 'hint', textContent: 'Weitere Kontaktdaten nicht abrufbar: ' + err.message }));
    else if (!shown.length && !t.EMAIL_TO) box.appendChild(el('div', { className: 'hint', textContent: 'Keine Kontaktdaten gefunden – unter „⚙ Felder“ auswählen.' }));
    // Felder wählen: alle nicht leeren Felder von Ticket und Firma; Auswahl gilt für alle Tickets
    if (cand.length) {
      const det = el('details', { className: 'cfields' });
      det.innerHTML = `<summary>⚙ Felder (${cand.length})</summary><div class="hint">Angezeigte Felder wählen (gilt für alle Tickets). Ohne Auswahl erkennt die Werkbank Telefon- und Kontaktfelder automatisch.</div><div class="cflist"></div>
        <div class="tfoot"><button type="button" class="btn sm sec" data-a="auto">Automatisch</button></div>`;
      const list = det.querySelector('.cflist');
      for (const c of cand) {
        const l = el('label', { className: 'chk', title: c.k });
        const cb = el('input', { type: 'checkbox', checked: shown.includes(c) });
        cb.addEventListener('change', () => {
          const cur = new Set(settings().contactFields || shown.map(x => x.id));
          cb.checked ? cur.add(c.id) : cur.delete(c.id);
          saveSettings({ ...settings(), contactFields: [...cur] }); secSet('ticket.cfields', true); renderContact(box, t);
        });
        l.append(cb, el('span', { textContent: `${c.src === 'a' ? 'Firma · ' : ''}${fieldLabel(c.k)}: ` }), el('i', { textContent: c.v.length > 40 ? c.v.slice(0, 40) + '…' : c.v }));
        list.appendChild(l);
      }
      det.querySelector('[data-a=auto]').addEventListener('click', () => { const st = settings(); delete st.contactFields; saveSettings(st); renderContact(box, t); });
      det.open = secGet('ticket.cfields', false);
      det.addEventListener('toggle', () => secSet('ticket.cfields', det.open));
      box.appendChild(det);
    }
  }

  // ================= ERINNERUNG (Outlook-Kalender) =================
  // Termin mit Ticketbezug: Outlook im Web über den offiziellen Termin-Link (deeplink/compose) oder .ics-Datei für Outlook am Desktop
  const remPad = n => String(n).padStart(2, '0');
  const remLocal = d => `${d.getFullYear()}-${remPad(d.getMonth() + 1)}-${remPad(d.getDate())}T${remPad(d.getHours())}:${remPad(d.getMinutes())}`;
  const remOffset = d => { const o = -d.getTimezoneOffset(); return (o >= 0 ? '+' : '-') + remPad(Math.floor(Math.abs(o) / 60)) + ':' + remPad(Math.abs(o) % 60); };
  const remIsoOff = d => remLocal(d) + ':00' + remOffset(d);
  const remUtc = d => d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
  const remAt = (days, h, m = 0) => { const d = new Date(); d.setDate(d.getDate() + days); d.setHours(h, m, 0, 0); return d; };
  const nextWeekday = (wd, h) => { const d = new Date(); let add = (wd - d.getDay() + 7) % 7; if (add === 0) add = 7; return remAt(add, h); };
  const REM_QUICK = [
    ['In 1 Std.', () => { const d = new Date(Date.now() + 3600e3); d.setMinutes(Math.ceil(d.getMinutes() / 15) * 15, 0, 0); return d; }],
    ['Heute 16:00', () => remAt(0, 16)], ['Morgen 9:00', () => remAt(1, 9)], ['In 3 Tagen 9:00', () => remAt(3, 9)],
    ['Montag 9:00', () => nextWeekday(1, 9)], ['In 1 Woche', () => remAt(7, 9)],
  ];
  function reminderText(t, note) {
    const cust = String(t.MATCHCODE || '').replace(/^\d+\s*-\s*/, '');
    return { subject: `🔔 #${t.SID} ${t.TITEL || ''}`.trim(),
      body: [note ? note + '\n' : '', `Ticket #${t.SID}: ${t.TITEL || ''}`, cust ? `Kunde: ${cust}` : '', `Status: ${statusInfo(t.STATUS)[1]}`, '',
        `Werkbank: ${appUrl(ticketRoute(t.SID))}`, `MultiData: ${mdShareUrl(t.SID)}`].filter((x, i) => x !== '' || i === 4).join('\n') };
  }
  const REM_KEY = 'mdqt.reminders';
  function createReminder(t, start, minutes, note) {
    const end = new Date(start.getTime() + minutes * 60e3), { subject, body } = reminderText(t, note);
    const target = settings().remTarget || 'work';
    if (target === 'ics') {
      const icsEsc = x => String(x).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\n/g, '\\n');
      const ics = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//MultiData Werkbank//DE', 'METHOD:PUBLISH', 'BEGIN:VEVENT',
        `UID:mdqt-${t.SID}-${Date.now()}@werkbank`, `DTSTAMP:${remUtc(new Date())}`, `DTSTART:${remUtc(start)}`, `DTEND:${remUtc(end)}`,
        `SUMMARY:${icsEsc(subject)}`, `DESCRIPTION:${icsEsc(body)}`, `URL:${appUrl(ticketRoute(t.SID))}`, 'TRANSP:TRANSPARENT',
        'BEGIN:VALARM', 'ACTION:DISPLAY', `DESCRIPTION:${icsEsc(subject)}`, 'TRIGGER:-PT0M', 'END:VALARM', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
      download(`erinnerung-${t.SID}.ics`, ics, 'text/calendar;charset=utf-8');
    } else {
      const host = target === 'private' ? 'https://outlook.live.com' : 'https://outlook.office.com';
      const q = new URLSearchParams({ path: '/calendar/action/compose', rru: 'addevent', subject, body, startdt: remIsoOff(start), enddt: remIsoOff(end) });
      window.open(`${host}/calendar/deeplink/compose?${q.toString().replace(/\+/g, '%20')}`, '_blank', 'noopener');
    }
    log('Erinnerung angelegt', `#${t.SID} ${start.toLocaleString('de-DE', { dateStyle: 'short', timeStyle: 'short' })}${note ? ' – ' + note : ''}`);
    // auch in der Werkbank merken: erscheint vor dem Zeitpunkt ganz oben in der Übersicht
    store.set(REM_KEY, [...store.get(REM_KEY, []), { id: 'rm' + Date.now(), sid: t.SID, title: t.TITEL || '', cust: String(t.MATCHCODE || '').replace(/^\d+\s*-\s*/, ''), at: start.getTime(), note: note || '' }]);
    if (typeof renderReminders === 'function') renderReminders();
  }
  // Menü am Knopf „⏰“: Schnellwahl, eigener Zeitpunkt, Dauer, Notiz
  function reminderMenu(dd, t) {
    dd.innerHTML = `<button type="button" class="btn sec ddb" title="Erinnerung in den Outlook-Kalender eintragen">⏰ <span class="car">▾</span></button>
      <div class="ddm remm">
        <div class="ddh">Erinnerung in Outlook</div>
        <div class="row" style="gap:6px;flex-wrap:nowrap;align-items:flex-end">
          <div class="c"><label class="l" style="margin-top:0">Datum</label><input type="date" data-ref="rDate"></div>
          <div class="c s" style="flex-basis:124px"><label class="l" style="margin-top:0">Uhrzeit</label><input type="time" data-ref="rTime" step="300"></div>
          <div class="c s" style="flex-basis:90px"><label class="l" style="margin-top:0">Dauer</label><select data-ref="rDur">
            <option value="15">15 Min.</option><option value="30">30 Min.</option><option value="60">1 Std.</option></select></div></div>
        <div class="hint" style="margin-top:6px">Schnellwahl:</div>
        <div class="chips" data-ref="rQuick"></div>
        <label class="l">Notiz <span class="hint">(optional)</span></label><input type="text" data-ref="rNote" placeholder="z. B. Kunde zurückrufen">
        <div class="tfoot"><span class="hint" data-ref="rWhere" style="flex:1"></span><button type="button" class="btn" data-ref="rGo">📅 Im Kalender anlegen</button></div>
      </div>`;
    const dEl = $('rDate', dd), tEl = $('rTime', dd), dur = $('rDur', dd), qbox = $('rQuick', dd);
    const setAt = d => { const v = remLocal(d); dEl.value = v.slice(0, 10); tEl.value = v.slice(11, 16); };
    const getAt = () => dEl.value && tEl.value ? new Date(`${dEl.value}T${tEl.value}`) : null;
    for (const [label, fn] of REM_QUICK) {
      const c = el('button', { type: 'button', className: 'chip', textContent: label });
      c.addEventListener('click', () => { setAt(fn()); qbox.querySelectorAll('.chip').forEach(x => x.classList.toggle('sel', x === c)); });
      qbox.appendChild(c);
    }
    [dEl, tEl].forEach(x => x.addEventListener('input', () => qbox.querySelectorAll('.chip').forEach(c => c.classList.remove('sel'))));
    // beim Öffnen: Standardwerte (morgen 9:00, gespeicherte Dauer, Ziel)
    dd.querySelector('.ddb').addEventListener('click', () => {
      if (!dEl.value || !tEl.value) setAt(remAt(1, 9));
      dur.value = String(settings().remMinutes || 15);
      const tg = settings().remTarget || 'work';
      $('rWhere', dd).textContent = tg === 'ics' ? '→ .ics-Datei (Outlook Desktop)' : tg === 'private' ? '→ Outlook.com' : '→ Outlook im Web';
    });
    $('rNote', dd).addEventListener('keydown', e => { if (e.key === 'Enter') $('rGo', dd).click(); });
    $('rGo', dd).addEventListener('click', () => {
      const d = getAt();
      if (!d || isNaN(d)) { toast('Bitte Datum und Uhrzeit angeben.', 'warn'); return; }
      if (d < new Date(Date.now() - 60e3)) { toast('Der Zeitpunkt liegt in der Vergangenheit.', 'warn'); return; }
      createReminder(t, d, Number(dur.value) || 15, $('rNote', dd).value.trim());
      closeDds(); $('rNote', dd).value = ''; dEl.value = ''; tEl.value = ''; qbox.querySelectorAll('.chip').forEach(c => c.classList.remove('sel'));
      toast(`Erinnerung für ${d.toLocaleString('de-DE', { dateStyle: 'short', timeStyle: 'short' })} – im Outlook-Fenster noch „Speichern“ klicken.`, 'ok', 6000);
    });
  }

  // ================= TICKET =================
  async function openTicket(sid, switchTab = true) {
    if (switchTab) showTab('ticket');
    const seq = ui.openSeq = (ui.openSeq || 0) + 1;
    if (ui.editing.size && ui.ticket && String(ui.ticket.SID) !== String(sid)) msg('tMsg', 'Hinweis: ungespeicherte Kommentar-Änderungen wurden verworfen.');
    else msg('tMsg', 'Lade …');
    $('tBanner').style.display = 'none'; ui.ticketSig = null; $('tSid').value = sid;
    try {
      // Alles gleichzeitig anfragen statt nacheinander – spart beim Öffnen mehrere Runden zu MultiData
      const [t, comments, docs, children] = await Promise.all([ticketBySid(sid), loadComments(sid), loadDocs(sid).catch(() => []),
        loadChildren(sid).catch(() => []), kontaktarten(), loadUsers().catch(() => null)]);
      if (seq !== ui.openSeq) return; // inzwischen wurde ein anderes Ticket geöffnet
      if (!t) throw new Error(`Ticket ${sid} nicht gefunden.`);
      ui.ticket = t; ui.editing.clear();
      [ui.comments, ui.docs, ui.children] = [comments, docs, children];
      ui.ticketSig = sigOf(t, comments);
      histDetect(t);
      setRoute(); updateTitle();
      await renderTicket();
      if (seq === ui.openSeq) msg('tMsg', '');
    } catch (e) { if (seq === ui.openSeq) msg('tMsg', '✖ ' + e.message, 'err'); }
  }
  // Neu laden funktioniert auch, wenn das erste Laden fehlgeschlagen ist
  const reloadTicket = () => { const sid = ui.ticket ? ui.ticket.SID : $('tSid').value.trim(); return sid ? openTicket(sid, false) : Promise.resolve(); };
  $('tLoad').addEventListener('click', () => { const v = $('tSid').value.trim(); if (v) openTicket(v); });
  $('tSid').addEventListener('keydown', e => { if (e.key === 'Enter') $('tLoad').click(); });
  $('tPage').addEventListener('click', async () => {
    const t = await currentPageTicket().catch(() => null);
    t ? openTicket(t.SID) : msg('tMsg', 'In MultiData ist gerade kein Ticket geöffnet.', 'err');
  });
  $('tReload').addEventListener('click', reloadTicket);

  async function renderTicket() {
    const t = ui.ticket, view = $('tView');
    const ka = KONTAKTARTEN || await kontaktarten();
    view.innerHTML = '';

    // --- Kopf: alle Felder werden vorgemerkt (gelb markiert) und gemeinsam mit „Speichern“ übernommen ---
    const head = el('div', { className: 'tview' });
    head.innerHTML = `
      <div class="thero">
        <div class="hrow1">
          <span class="sid">#${t.SID}</span>
          <input type="text" data-ref="hTitle" spellcheck="true" lang="de" title="Betreff (Enter = speichern)">
          <button class="btn sec" data-ref="hLink" title="Adresse (Link) des Tickets in MultiData kopieren – Umschalt+Klick: „#Nr. Betreff“ + Link">🔗</button>
          <div class="dd r" data-dd="remind" data-ref="hRemind"></div>
          <button class="btn warn" data-ref="hQC" title="Ticket per QuickClose schließen (erzeugt den Abschlusstext)">QuickClose</button>
          <div class="dd r" data-dd="tmore">
            <button type="button" class="btn sec ddb" title="Öffnen, Teilen, Child-Tickets, Zusammenführen">⋯</button>
            <div class="ddm" style="min-width:220px">
              <a href="#" data-ref="hOpen" target="_blank" class="btn sm sec mi" title="Öffnet MultiData mit diesem Ticket in einem neuen Tab">↗ In MultiData öffnen</a>
              <a href="#" data-ref="hNewTab" class="btn sm sec mi" title="Dieses Ticket in einem weiteren Werkbank-Tab öffnen">⧉ In neuem Tab</a>
              <button class="btn sm sec mi" data-ref="hShare" data-keep title="MultiData-Link des Tickets kopieren (Umschalt+Klick: „#Nr. Betreff“ + Link)">🔗 Link kopieren</button>
              <div class="ddsep"></div>
              <button class="btn sm sec mi" data-ref="hKids" title="Child-Tickets anzeigen, zuordnen, erstellen">🌿 Child-Tickets</button>
              <button class="btn sm sec mi" data-ref="hMerge" title="Dieses Ticket in ein anderes zusammenführen">🔀 Zusammenführen</button>
            </div>
          </div>
        </div>
      </div>
      <div data-ref="hExtra"></div>
      <div class="tgrid" data-ref="tGrid">
        <div class="tcol" data-ref="tColL">
        <div class="tile t-data">
          <div class="tth">🎫 Ticketdaten</div>
          <div class="fgrid">
            <div><label class="l">Status</label><select data-ref="hStatus"></select></div>
            <div><label class="l">Priorität</label><select data-ref="hPrio"></select></div>
            <div><label class="l">Queue</label><select data-ref="hQueue"></select></div>
            <div class="sug"><label class="l">Bearbeiter</label><input type="text" data-ref="hUser" autocomplete="off" placeholder="Name oder Kürzel"><div class="results" data-ref="hUserRes" style="display:none"></div></div>
            <div class="sug wide"><label class="l">Firma</label><input type="text" data-ref="hFirm" autocomplete="off" placeholder="Firma suchen …"><div class="results" data-ref="hFirmRes" style="display:none"></div></div>
            <div><label class="l">Parent-Ticket</label><input type="text" data-ref="hParent" placeholder="Ticket-Nr."></div>
            <div style="align-self:end"><label class="chk" style="margin:0 0 7px" title="Gesetzt = zu diesem Ticket gehen keine Mails raus"><input type="checkbox" data-ref="hNoNotify"> Keine Benachrichtigungen</label></div>
          </div>
          <div class="hint" data-ref="hParentInfo"></div>
          <div class="warnbox" data-ref="hFirmWarn" style="display:none">Firmenwechsel: abrechenbare Stunden nach dem Speichern prüfen.</div>
          <div class="tfoot">
            <span style="flex:1"></span>
            <button class="btn sec" data-ref="hReset" style="display:none" title="Vorgemerkte Änderungen verwerfen">Verwerfen</button>
            <button class="btn" data-ref="hSave" title="Gelb markierte Änderungen übernehmen (Enter im Betreff)">Speichern</button>
          </div>
        </div>
        </div>
        <div class="tcol" data-ref="tColR">
        <div class="tile t-over">
          <div class="tth">📇 Übersicht & Kontakt</div>
          <div class="stats" data-ref="hSums"></div>
          <div class="contact" data-ref="hContact"><div class="hint">Kontaktdaten werden geladen …</div></div>
        </div>
        </div>
      </div>`;
    view.appendChild(head);
    const F = { title: $('hTitle', head), status: $('hStatus', head), prio: $('hPrio', head), queue: $('hQueue', head), user: $('hUser', head),
      firm: $('hFirm', head), parent: $('hParent', head), nn: $('hNoNotify', head) };
    const orig = { title: t.TITEL || '', status: t.STATUS, prio: String(t.PRIORITY ?? ''), queue: String(t.ERRQ_ID ?? ''), user: t.BEARBEITER_USER_ID || null,
      parent: String(t.MDERRDA_SID || ''), nn: t.SUPPRESS_NOTIFY == 1 };
    let newUser = orig.user, newFirm = null;
    F.title.value = orig.title;
    for (const [id, name] of (CFG.statuses.some(s => s[0] === t.STATUS) ? CFG.statuses : [...CFG.statuses, [t.STATUS, t.STATUS]])) F.status.appendChild(el('option', { value: id, textContent: name }));
    F.status.value = t.STATUS;
    for (const [v, n] of (CFG.priorities.some(x => x[0] === Number(t.PRIORITY)) || t.PRIORITY == null ? CFG.priorities : [...CFG.priorities, [t.PRIORITY, String(t.PRIORITY)]]))
      F.prio.appendChild(el('option', { value: v, textContent: n }));
    F.prio.value = orig.prio;
    const queueName = () => t.MDERRQ_FK__NAME_KB || String(t.ERRQ_ID ?? '–');
    loadQueues().then(qs => {
      if (!qs.some(q => String(q.id) === orig.queue)) qs = [...qs, { id: t.ERRQ_ID ?? '', name: queueName() }];
      for (const q of qs) F.queue.appendChild(el('option', { value: q.id, textContent: q.name }));
    }).catch(() => F.queue.appendChild(el('option', { value: t.ERRQ_ID ?? '', textContent: queueName() })))
      .finally(() => { F.queue.value = orig.queue; F.queue.dataset.ready = '1'; refreshDirty(); });
    // Bearbeiter und Firma: suchen, auswählen, mit „Speichern“ übernehmen
    // Bearbeiter: suchen, „Mir zuweisen“ oder entfernen (Ticket geht zurück in die Queue)
    pickField(F.user, $('hUserRes', head), userSource([{ value: '__ME__', label: '👤 Mir zuweisen' }, { value: NONE, label: '∅ Kein Bearbeiter – ohne, zurück in die Queue' }]), {
      label: () => newUser ? userLabel(newUser) : '',
      onPick: async it => { newUser = it.value === '__ME__' ? await me() : it.value === NONE ? null : it.value; setTimeout(refreshDirty, 0); },
    });
    F.user.placeholder = '∅ kein Bearbeiter – Name oder Kürzel …';
    const firmLabel = () => newFirm ? newFirm.MATCH : (t.MATCHCODE || String(t.KND_ID || ''));
    pickField(F.firm, $('hFirmRes', head), async () => {
      const q = F.firm.value.trim();
      return q.length < 3 ? [] : (await searchAddresses(q)).map(a => ({ value: a, label: (a.IMAGE_NR === 36 ? '🏢 ' : '👤 ') + a.MATCH }));
    }, { label: firmLabel, delay: 350, onPick: it => { newFirm = it.value; setTimeout(refreshDirty, 0); } });
    loadUsers().then(() => {
      if (document.activeElement !== F.user) F.user.value = newUser ? userLabel(newUser) : '';
      const cr = $('hCreator', head); if (cr && t.ANLAGE_USER_ID) cr.textContent = userLabel(t.ANLAGE_USER_ID); // MultiData-Feld „Ersteller“
    }).catch(() => null);
    // Parent
    F.parent.value = orig.parent;
    if (t.MDERRDA_SID) ticketBySid(t.MDERRDA_SID).then(p => {
      const info = $('hParentInfo', head); info.innerHTML = '';
      if (!p) { info.textContent = 'Parent nicht gefunden'; return; }
      const a = wbLink(el('a', { textContent: `↑ #${p.SID} ${p.TITEL}` }), ticketRoute(p.SID), () => openTicket(p.SID));
      info.appendChild(a); info.appendChild(document.createTextNode(` · ${statusInfo(p.STATUS)[1]}`));
    }).catch(() => null);
    F.nn.checked = orig.nn;
    function refreshDirty() {
      const d = {
        title: F.title.value.trim() !== orig.title, status: F.status.value !== orig.status, prio: F.prio.value !== orig.prio,
        queue: !!F.queue.dataset.ready && F.queue.value !== '' && F.queue.value !== orig.queue, user: (newUser || null) !== orig.user, firm: !!newFirm,
        parent: F.parent.value.trim() !== orig.parent, nn: F.nn.checked !== orig.nn,
      };
      for (const [k, v] of Object.entries(d)) (k === 'nn' ? F.nn.closest('label') : F[k]).classList.toggle('chg', v);
      const n = Object.values(d).filter(Boolean).length;
      $('hSave', head).textContent = n ? `Speichern (${n})` : 'Speichern';
      $('hReset', head).style.display = n ? '' : 'none';
      $('hFirmWarn', head).style.display = d.firm ? '' : 'none';
      F.prio.style.borderLeft = `6px solid ${prioInfo(F.prio.value)[2]}`;
      return n;
    }
    for (const k of ['title', 'parent']) {
      F[k].addEventListener('input', refreshDirty);
      F[k].addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); $('hSave', head).click(); } });
    }
    for (const k of ['status', 'prio', 'queue', 'nn']) F[k].addEventListener('change', refreshDirty);
    $('hReset', head).addEventListener('click', () => {
      F.title.value = orig.title; F.status.value = orig.status; F.prio.value = orig.prio; if (F.queue.dataset.ready) F.queue.value = orig.queue;
      newUser = orig.user; F.user.value = newUser ? userLabel(newUser) : ''; newFirm = null; F.firm.value = firmLabel();
      F.parent.value = orig.parent; F.nn.checked = orig.nn; refreshDirty();
    });
    refreshDirty();
    wbLink($('hNewTab', head), ticketRoute(t.SID), () => openInNewTab(ticketRoute(t.SID)));
    reminderMenu($('hRemind', head), t);
    const st = (label, val, cls = '') => `<div class="st${cls ? ' ' + cls : ''}"><span>${label}</span><b>${val}</b></div>`;
    $('hSums', head).innerHTML = st('Angelegt', esc(fmtDateTime(t.ANLAGE_DATUM)) || '–') + st('Ersteller', `<i data-ref="hCreator">${esc(t.ANLAGE_USER_ID || '–')}</i>`) +
      st('Stunden', fmtH(t.SUM_STD)) + st('abrechenbar', fmtH(t.MEMO_SUM_ABRSTD));
    renderContact($('hContact', head), t);
    $('hOpen', head).href = mdTicketUrl(t.SID); // immer neuer Tab (Linksklick: wechseln, Mittelklick: im Hintergrund)
    const copyLink = (ev, b, label) => (async () => {
      const url = mdShareUrl(t.SID), text = ev.shiftKey ? `#${t.SID} ${t.TITEL || ''}\n${url}` : url;
      try { await copyText(text); b.textContent = '✔' + (label.length > 2 ? ' Kopiert' : ''); setTimeout(() => { b.textContent = label; }, 1800); toast(`Link kopiert: ${text.replace('\n', ' · ')}`, 'ok', 3000); }
      catch (e) { msg('tMsg', '✖ Kopieren nicht möglich: ' + e.message + ' – Link: ' + url, 'err'); }
    })();
    $('hShare', head).addEventListener('click', ev => copyLink(ev, $('hShare', head), '🔗 Link kopieren'));
    $('hLink', head).addEventListener('click', ev => copyLink(ev, $('hLink', head), '🔗'));
    $('hSave', head).addEventListener('click', ev => busy(ev.target, async () => {
      const done = [];
      try {
        const ch = {};
        const title = F.title.value.trim();
        if (!title) throw new Error('Betreff darf nicht leer sein.');
        if (title !== orig.title) ch.TITEL = title;
        if (F.status.value !== orig.status) ch.STATUS = F.status.value;
        if ((newUser || null) !== orig.user) ch.BEARBEITER_USER_ID = newUser || null; // null = Bearbeiter entfernen
        if (F.prio.value && F.prio.value !== orig.prio) ch.PRIORITY = Number(F.prio.value);
        if (F.queue.dataset.ready && F.queue.value && F.queue.value !== orig.queue) {
          ch.ERRQ_ID = Number(F.queue.value);
          const qn = (QUEUES || []).find(q => String(q.id) === F.queue.value); if (qn) ch.MDERRQ_FK__NAME_KB = qn.name;
        }
        const par = F.parent.value.trim();
        if (par !== orig.parent) {
          if (par && !/^\d+$/.test(par)) throw new Error('Parent: bitte eine Ticket-ID eingeben.');
          if (par && Number(par) === Number(t.SID)) throw new Error('Ein Ticket kann nicht sein eigenes Parent sein.');
          if (par && !(await ticketBySid(par))) throw new Error(`Parent-Ticket ${par} nicht gefunden.`);
          ch.MDERRDA_SID = par ? Number(par) : null;
        }
        const nn = F.nn.checked ? 1 : 0;
        if (nn !== (orig.nn ? 1 : 0)) ch.SUPPRESS_NOTIFY = nn;
        if (!Object.keys(ch).length && !newFirm) { msg('tMsg', 'Keine Änderungen.'); return; }
        if (Object.keys(ch).length) { await updateTicket(t, ch); done.push(...HIST_FIELDS.filter(([k]) => k in ch).map(([, l]) => l)); }
        if (newFirm) { await changeFirm(t, newFirm); done.push('Firma'); }
        await reloadTicket();
        msg('tMsg', `✔ Gespeichert: ${done.join(', ')}.${newFirm ? ' Bitte abrechenbare Stunden prüfen.' : ''}`, 'ok');
      } catch (e) {
        if (done.length) await reloadTicket().catch(() => null);
        msg('tMsg', '✖ ' + (done.length ? `Gespeichert: ${done.join(', ')} – danach Fehler: ` : '') + e.message, 'err');
      }
    }));
    confirmBtn($('hQC', head), 'Wirklich schließen?', async () => {
      try { await quickClose(t); await reloadTicket(); msg('tMsg', '✔ Per QuickClose geschlossen.', 'ok'); }
      catch (e) { msg('tMsg', '✖ ' + e.message, 'err'); }
    });

    // zwei unabhängige Spalten: links Ticketdaten → Beschreibung, rechts Übersicht → Anhänge (keine Lücken durch unterschiedlich hohe Kacheln)
    const colL = $('tColL', head), colR = $('tColR', head);
    const anl = el('details', { className: 'tile t-desc' });
    anl.innerHTML = `<summary>📄 Beschreibung</summary>
      <div class="dtools"><span class="hint" data-ref="dFix"></span><span style="flex:1"></span>
        <button type="button" class="btn sm sec" data-ref="dZoomOut" title="Text kleiner (Strg+Mausrad)">A−</button>
        <button type="button" class="btn sm sec" data-ref="dZoomVal" title="Zurück auf 100 %">100 %</button>
        <button type="button" class="btn sm sec" data-ref="dZoomIn" title="Text größer (Strg+Mausrad)">A+</button>
        <button type="button" class="btn sm sec" data-ref="dInv" title="Farben umkehren (z. B. bei weißer Schrift auf weißem Grund)">◐ Invertieren</button></div>
      <div class="txt"><div class="dz"></div></div>`;
    persistDetails(anl, 'ticket.anlagetext', true);
    const dtxt = anl.querySelector('.txt'), dz = anl.querySelector('.dz'); dtxt.classList.add('rsz'); resizable(dtxt, 'desc'); // Höhe unten rechts ziehen, innen scrollen
    // Schriftgröße (Strg+Mausrad oder A−/A+) und Invertieren – beides wird gemerkt
    const setZoom = z => { z = Math.round(Math.min(3, Math.max(0.5, z)) * 10) / 10; secSet('ticket.descZoom', z); dz.style.zoom = String(z); $('dZoomVal', anl).textContent = Math.round(z * 100) + ' %'; };
    const zoomNow = () => Number(secGet('ticket.descZoom', 1)) || 1;
    setZoom(zoomNow());
    $('dZoomIn', anl).addEventListener('click', () => setZoom(zoomNow() + 0.1));
    $('dZoomOut', anl).addEventListener('click', () => setZoom(zoomNow() - 0.1));
    $('dZoomVal', anl).addEventListener('click', () => setZoom(1));
    dtxt.addEventListener('wheel', e => { if (!e.ctrlKey) return; e.preventDefault(); setZoom(zoomNow() + (e.deltaY < 0 ? 0.1 : -0.1)); }, { passive: false });
    const setInv = on => { secSet('ticket.descInv', on); dtxt.classList.toggle('inv', on); $('dInv', anl).classList.toggle('on', on); };
    setInv(secGet('ticket.descInv', false) === true);
    $('dInv', anl).addEventListener('click', () => setInv(!dtxt.classList.contains('inv')));
    const fillAnl = () => {
      if (anl.dataset.filled) return; anl.dataset.filled = '1';
      fillHtml(dz, t.ANLAGE_NOTIZ, '<span class="hint">– kein Anlagetext –</span>');
      requestAnimationFrame(() => { const n = fixContrast(dz); $('dFix', anl).textContent = n ? `⚠ ${n} schlecht lesbare Textstelle${n === 1 ? '' : 'n'} angepasst` : ''; });
    };
    if (anl.open) fillAnl();
    anl.addEventListener('toggle', () => { if (anl.open) fillAnl(); });
    if (t.ANLAGE_NOTIZ && t.EMAIL_TO) {
      const bar = el('div', { className: 'row tfoot' });
      const srcA = { inbound: true, from: t.EMAIL_TO, cc: t.EMAIL_CC, date: t.ANLAGE_DATUM, subject: t.TITEL, html: t.ANLAGE_NOTIZ };
      for (const [m, l, tt] of [['one', '↩ Antworten', 'Antworten'], ['all', '↩↩ Allen', 'Allen antworten'], ['fwd', '↪ Weiterleiten', 'Weiterleiten']]) {
        const b = el('button', { className: 'btn sm sec', textContent: l, title: tt }); b.addEventListener('click', () => ui.reply(srcA, m)); bar.appendChild(b);
      }
      anl.appendChild(bar);
    }
    colL.appendChild(anl);

    // --- Anhänge ---
    const docs = ui.docs || [];
    const dd = el('details', { className: 'tile t-att' });
    dd.innerHTML = `<summary>📎 Anhänge <span class="cnt">${docs.length}</span></summary><div data-ref="dList"></div><div class="msg" data-ref="dMsg"></div>`;
    persistDetails(dd, 'ticket.anhaenge', true);
    for (const d of docs) {
      const row = el('div', { className: 'doc' });
      const ext = fileExt(d.DOCUMENT_NAME), isOffice = OFFICE_EXT.has(ext), kind = previewKind(ext);
      const B = (a, label, title = '') => `<button class="btn sm sec" data-a="${a}"${title ? ` title="${title}"` : ''}>${label}</button>`;
      const btns = ext === 'eml' ? B('open', '✉ Ansehen', 'Mail in der Werkbank anzeigen') + B('dl', '⬇', 'Herunterladen')
        : isOffice ? (kind ? B('preview', '👁 Ansehen', 'Im Browser ansehen, ohne Download') : '') + B('office', '🖥 Office', 'Originaldatei herunterladen und im installierten Office öffnen')
        : kind ? B('preview', '👁 Ansehen', 'Im Browser ansehen, ohne Download') + B('dl', '⬇', 'Herunterladen')
        : B('open', '↗ Öffnen') + B('dl', '⬇', 'Herunterladen');
      row.innerHTML = `<div class="dinfo"><span class="nm"></span><span class="hint">${fmtDateTime(d.DATUM)} · ${esc(d.CREATED_BY || '')}${d.TITEL && d.TITEL !== t.TITEL && d.TITEL !== d.DOCUMENT_NAME ? ' · ' + esc(d.TITEL) : ''}</span></div>${btns}`;
      row.querySelector('.nm').textContent = '📄 ' + (d.DOCUMENT_NAME || '(ohne Namen)');
      for (const b of row.querySelectorAll('button')) b.addEventListener('click', async () => {
        const win = b.dataset.a === 'open' || b.dataset.a === 'preview' ? window.open('about:blank', '_blank') : null; // synchron öffnen → kein Popup-Blocker
        try {
          if (b.dataset.a === 'preview') {
            if (!win) throw new Error('Das Vorschaufenster wurde vom Browser blockiert – Pop-ups für diese Seite erlauben.');
            await openPreview(d, win); log('Anhang angezeigt', `#${t.SID}: ${d.DOCUMENT_NAME}`); return;
          }
          if (b.dataset.a === 'office') {
            await busy(b, () => openLocal(d)); log('Anhang in Office geöffnet', `#${t.SID}: ${d.DOCUMENT_NAME}`);
            if (officeHintNeeded(ext)) showOfficeHint(dd, ext);
          }
          else if (win && ext === 'eml') { await openEml(d, win); log('Anhang angezeigt', `#${t.SID}: ${d.DOCUMENT_NAME}`); }
          else { await openDocument(d, b.dataset.a === 'dl', win); log(b.dataset.a === 'dl' ? 'Anhang heruntergeladen' : 'Anhang geöffnet', `#${t.SID}: ${d.DOCUMENT_NAME}`); }
        } catch (e) {
          if (win && (ext === 'eml' || b.dataset.a === 'preview')) { if (!e.quiet && !win.closed) winMessage(win, '✖ ' + e.message); } else if (win) win.close();
          if (!e.quiet) msg('dMsg', '✖ ' + e.message, 'err');
        }
      });
      $('dList', dd).appendChild(row);
    }
    if (!docs.length) $('dList', dd).innerHTML = '<span class="hint">Keine Anhänge.</span>';
    colR.appendChild(dd);

    // --- Child-Tickets ---
    const kids = ui.children || [];
    const kd = el('div', { className: 'card' });
    kd.style.display = 'none'; kd.style.background = 'var(--mq-bg)';
    kd.innerHTML = `<b>🌿 Child-Tickets (${kids.length})</b><div data-ref="kList"></div>
      <div class="row" style="margin-top:6px"><div class="c s" style="flex-basis:200px"><input type="text" data-ref="kAdd" placeholder="Ticket-ID als Child zuordnen"></div>
      <button class="btn sm sec" data-ref="kAddBtn">zuordnen</button><span class="hint" style="flex:1"></span>
      <div class="c s" style="flex-basis:260px"><input type="text" data-ref="kTitle" placeholder="Betreff für neues Child (optional)"></div><button class="btn sm" data-ref="kNew">＋ Child-Ticket erstellen</button></div>
      <div class="msg" data-ref="kMsg"></div>`;
    for (const k of kids) {
      const r = el('div', { className: 'doc' });
      r.innerHTML = `<span class="nm"></span><span class="hint">${esc(statusInfo(k.STATUS)[1])} · ${esc(k.BEARBEITER_USER_ID || '–')} · ${fmtH(k.SUM_STD)} h</span><a class="btn sm sec" data-a="open">Öffnen</a><button class="btn sm sec" data-a="rm">lösen</button>`;
      r.querySelector('.nm').textContent = `#${k.SID} ${k.TITEL}`;
      wbLink(r.querySelector('[data-a=open]'), ticketRoute(k.SID), () => openTicket(k.SID));
      confirmBtn(r.querySelector('[data-a=rm]'), 'Wirklich lösen?', async () => {
        try { await updateTicket(k, { MDERRDA_SID: null }); await reloadTicket(); msg('tMsg', `✔ #${k.SID} ist kein Child mehr.`, 'ok'); }
        catch (e) { msg('kMsg', '✖ ' + e.message, 'err'); }
      });
      $('kList', kd).appendChild(r);
    }
    if (!kids.length) $('kList', kd).innerHTML = '<span class="hint">Keine Child-Tickets.</span>';
    $('kAddBtn', kd).addEventListener('click', ev => busy(ev.target, async () => {
      try {
        const id = $('kAdd', kd).value.trim(); if (!/^\d+$/.test(id)) throw new Error('Bitte eine Ticket-ID eingeben.');
        if (Number(id) === Number(t.SID)) throw new Error('Ein Ticket kann nicht sein eigenes Child sein.');
        const k = await ticketBySid(id); if (!k) throw new Error(`Ticket ${id} nicht gefunden.`);
        await updateTicket(k, { MDERRDA_SID: Number(t.SID) }); await reloadTicket(); msg('tMsg', `✔ #${id} ist jetzt Child von #${t.SID}.`, 'ok');
      } catch (e) { msg('kMsg', '✖ ' + e.message, 'err'); }
    }));
    confirmBtn($('kNew', kd), 'Wirklich anlegen?', async () => {
      try {
        const sid = await createChildTicket(t);
        const title = $('kTitle', kd).value.trim();
        if (title) { const k = await ticketBySid(sid); if (k && k.TITEL !== title) await updateTicket(k, { TITEL: title }); }
        msg('tMsg', `✔ Child-Ticket #${sid} angelegt.`, 'ok');
        await openTicket(sid, false);
      } catch (e) { msg('kMsg', '✖ ' + e.message, 'err'); }
    });
    $('hExtra', head).appendChild(kd);

    // --- Zusammenführen ---
    const mg = el('div', { className: 'card' });
    mg.style.display = 'none'; mg.style.background = 'var(--mq-bg)';
    mg.innerHTML = `<b>🔀 In anderes Ticket zusammenführen</b>
      <div class="hint" style="margin-top:4px">Dieses Ticket (#${t.SID}) wird als Kommentar in das Zielticket übernommen.</div>
      <div class="row" style="margin-top:6px"><div class="c s" style="flex-basis:200px"><input type="text" data-ref="mTarget" placeholder="Ziel-Ticket-ID"></div>
      <span class="hint" data-ref="mInfo" style="flex:1"></span><button class="btn sm warn" data-ref="mGo">Zusammenführen</button></div>
      <div class="msg" data-ref="mMsg"></div>`;
    let mergeTarget = null;
    $('mTarget', mg).addEventListener('change', async () => {
      const id = $('mTarget', mg).value.trim(); mergeTarget = null; $('mInfo', mg).textContent = '';
      if (!/^\d+$/.test(id)) return;
      const z = await ticketBySid(id).catch(() => null);
      if (!z) { $('mInfo', mg).textContent = 'nicht gefunden'; return; }
      mergeTarget = z; $('mInfo', mg).textContent = `→ #${z.SID} ${z.TITEL} · ${(z.MATCHCODE || '').replace(/^\d+\s*-\s*/, '')} · ${statusInfo(z.STATUS)[1]}`;
    });
    confirmBtn($('mGo', mg), () => { if (!mergeTarget) throw new Error('Bitte zuerst ein gültiges Zielticket eingeben (Feld verlassen).'); return `Wirklich #${t.SID} → #${mergeTarget.SID}?`; }, async () => {
      try { await mergeTickets(t, mergeTarget); msg('tMsg', `✔ #${t.SID} wurde in #${mergeTarget.SID} zusammengeführt.`, 'ok'); await openTicket(mergeTarget.SID, false); }
      catch (e) { msg('mMsg', '✖ ' + e.message, 'err'); }
    }, e => msg('mMsg', '✖ ' + e.message, 'err'));
    $('hExtra', head).appendChild(mg);
    // Ein-/Ausblenden über die Knöpfe im Kopf (selten gebraucht → standardmäßig zu)
    const kb = $('hKids', head), mb = $('hMerge', head);
    if (kids.length) kb.textContent = `🌿 Child-Tickets (${kids.length})`;
    const panelState = () => { secSet('ticket.panel', kd.style.display !== 'none' ? 'kids' : mg.style.display !== 'none' ? 'merge' : ''); };
    const togglePanel = (show, hide) => { show.style.display = show.style.display === 'none' ? '' : 'none'; hide.style.display = 'none'; panelState(); };
    kb.addEventListener('click', () => togglePanel(kd, mg));
    mb.addEventListener('click', () => togglePanel(mg, kd));
    if (secGet('ticket.panel', '') === 'kids') kd.style.display = ''; else if (secGet('ticket.panel', '') === 'merge') mg.style.display = '';

    // --- Neuer Kommentar / Zeit / Mail ---
    const add = el('details', { className: 'tile tfull t-add' });
    add.innerHTML = `<summary>✍ Kommentar, Zeit oder Mail</summary>`;
    persistDetails(add, 'ticket.neuerKommentar', false);
    const form = timeForm({
      billableDefault: billableDefault({ kndId: t.KND_ID, name: t.MATCHCODE }), allowZero: true, kontaktarten: ka,
      allowMail: true, allowFiles: true, kndId: t.KND_ID, allowOnsite: true,
      mailDefaults: { to: t.EMAIL_TO, cc: t.EMAIL_CC, more: ui.comments.flatMap(c => [...splitMails(c.EMAIL_TO), ...splitMails(c.EMAIL_CC)]) }, suppressNotify: t.SUPPRESS_NOTIFY == 1,
      onRemoveSuppress: async () => { await updateTicket(t, { SUPPRESS_NOTIFY: 0 }); t.SUPPRESS_NOTIFY = 0; $('hNoNotify', head).checked = false; },
      ticketDocs: ui.docs || [],
      onChange: st => st.empty && !st.mailOn ? drafts.del('ticket:' + t.SID)
        : drafts.set('ticket:' + t.SID, { kind: 'ticket', sid: t.SID, title: t.TITEL, cust: t.MATCHCODE, form: st }),
    });
    add.appendChild(form.el);
    // Entwurf wiederherstellen
    const dr = drafts.get('ticket:' + t.SID);
    if (dr && dr.form) {
      form.restore(dr.form); add.open = true;
      const note = el('div', { className: 'warnbox' }); note.textContent = `Entwurf vom ${new Date(dr.savedAt).toLocaleString('de-DE').slice(0, 16)} wiederhergestellt (Anhänge müssen neu hinzugefügt werden). `;
      const x = el('a', { href: '#', textContent: 'Entwurf verwerfen' }); x.addEventListener('click', e => { e.preventDefault(); drafts.del('ticket:' + t.SID); form.reset(); note.remove(); });
      note.appendChild(x); add.insertBefore(note, form.el);
    }
    // Antworten / Allen antworten / Weiterleiten (aus Kommentar oder Anlagetext)
    // Ungespeicherte Eingaben? Dann bei Änderungen von außen nicht automatisch neu laden, sondern Hinweis zeigen.
    ui.form = form; ui.addBox = add; ui.draftSeen = (drafts.get('ticket:' + t.SID) || {}).savedAt || null;
    ui.isDirty = () => ui.editing.size > 0 || !form.state().empty || refreshDirty() > 0;
    ui.reply = (src, mode) => {
      const inbound = src.inbound;
      const from = inbound ? src.from : (src.fromLabel || userLabel(src.user));
      const quote = `<p><br></p>${form.signatureHtml()}<hr style="border:none;border-top:1px solid #ccc;margin:10px 0 4px">` +
        `<div style="font-size:9pt;color:#444"><b>Von:</b> ${esc(from || '–')}<br><b>Gesendet:</b> ${esc(fmtDateTime(src.date))}<br>` +
        `${src.to && !inbound ? `<b>An:</b> ${esc(src.to)}<br>` : ''}${src.cc ? `<b>Cc:</b> ${esc(src.cc)}<br>` : ''}<b>Betreff:</b> ${esc(src.subject || t.TITEL)}</div>` +
        `<blockquote style="margin:6px 0 0 0;padding-left:8px;border-left:2px solid #ccc">${sanitize(src.html)}</blockquote>`;
      const own = new Set(); // eigene Adressen nicht erneut anschreiben
      let to = [], cc = [];
      if (mode !== 'fwd') {
        to = inbound ? splitMails(src.from) : splitMails(src.to);
        if (mode === 'all') cc = [...(inbound ? splitMails(src.to2) : []), ...splitMails(src.cc)].filter(m => !to.includes(m) && !own.has(m));
      }
      add.open = true;
      form.setHtml(quote); form.setMail({ to, cc });
      add.scrollIntoView({ behavior: 'smooth', block: 'start' });
      setTimeout(() => form.focusText(), 300);
      msg('tMsg', mode === 'fwd' ? 'Weiterleiten: Empfänger eintragen, ggf. Ticket-Anhänge hinzufügen.' : 'Antwort vorbereitet – Text oben eingeben.');
    };
    const addBtn = el('button', { className: 'btn', textContent: 'Hinzufügen' }); addBtn.style.marginTop = '8px';
    form.onMailToggle = on => { addBtn.textContent = on ? '✉ Mail senden' : 'Hinzufügen'; addBtn.style.background = on ? '#1e88e5' : ''; };
    add.appendChild(addBtn);
    let pending = null;
    confirmBtn(addBtn, () => {
      pending = form.read();
      const v = pending;
      const anh = v.files.length ? `, ${v.files.length} ${v.files.length === 1 ? 'Anhang' : 'Anhänge'}` : '';
      if (!v.mail) return `Wirklich hinzufügen? (${v.minutes} min${anh})`;
      const n = v.mail.to.length + v.mail.cc.length + v.mail.bcc.length;
      return `✉ Wirklich an ${n} Empfänger senden? (${[...v.mail.to, ...v.mail.cc].slice(0, 2).join(', ')}${n > 2 ? ' …' : ''}${anh})`;
    }, async () => {
      try {
        const v = pending || form.read();
        msg('tMsg', v.mail ? 'Sende …' : 'Speichere …');
        const r = await addComment(t, v);
        drafts.del('ticket:' + t.SID);
        form.reset();
        await reloadTicket();
        msg('tMsg', v.mail
          ? `✔ Mail ${r.emailDate ? 'versendet (' + fmtDateTime(r.emailDate) + ')' : 'übergeben – Versandzeit noch nicht gesetzt, bitte in MultiData prüfen'} an ${v.mail.to.join(', ')}.`
          : `✔ Kommentar hinzugefügt (${v.minutes} min${v.billable && v.minutes ? ', abrechenbar' : ''}).`, 'ok');
      } catch (e) {
        msg('tMsg', '✖ ' + e.message, 'err');
        if (e.code === 'SUPPRESS') { form.setSuppress(true); $('hNoNotify', head).checked = true; } // Entwurf bleibt erhalten
      }
    }, e => msg('tMsg', '✖ ' + e.message, 'err'), 6000);
    view.appendChild(add);

    // --- Reiter unten: Kommentare | Verlauf ---
    const ctile = el('div', { className: 'tile tfull tcom' });
    const bt = el('div', { className: 'btabs' });
    bt.innerHTML = `<button data-b="c">💬 Kommentare <span class="cnt">${ui.comments.length}</span></button><button data-b="h" title="Änderungen an Status, Bearbeiter, Queue … sowie Kommentare, Mails und Anhänge in zeitlicher Reihenfolge">🕘 Verlauf</button>
      <span style="flex:1"></span><span data-ref="cTools"><button class="btn sm sec" data-ref="cAllOpen" title="Alle Kommentare aufklappen">▾ Alle</button> <button class="btn sm sec" data-ref="cAllClose" title="Alle Kommentare einklappen">▸ Alle</button></span>`;
    const cBox = el('div'), hBox = el('div');
    ctile.append(bt, cBox, hBox);
    view.appendChild(ctile);
    const showBottom = b => {
      bt.querySelectorAll('[data-b]').forEach(x => x.classList.toggle('on', x.dataset.b === b));
      cBox.style.display = b === 'c' ? '' : 'none'; hBox.style.display = b === 'h' ? '' : 'none'; $('cTools', bt).style.display = b === 'c' ? '' : 'none';
      if (b === 'h') renderHistory(hBox, t);
    };
    bt.querySelectorAll('[data-b]').forEach(x => x.addEventListener('click', () => { secSet('ticket.bottom', x.dataset.b); showBottom(x.dataset.b); }));
    const setAll = open => { setAllComments(!open); cBox.querySelectorAll('.card[data-csid]').forEach(cd => { cd.classList.toggle('collapsed', !open); if (open && cd.fill) cd.fill(); }); };
    $('cAllOpen', bt).addEventListener('click', () => setAll(true));
    $('cAllClose', bt).addEventListener('click', () => setAll(false));
    // aus dem Verlauf zu einem Kommentar springen
    ui.showComment = csid => {
      showBottom('c');
      const cd = cBox.querySelector(`.card[data-csid="${csid}"]`); if (!cd) return;
      cd.classList.remove('collapsed'); if (cd.fill) cd.fill();
      cd.scrollIntoView({ behavior: 'smooth', block: 'start' });
      cd.style.outline = '2px solid #00897b'; setTimeout(() => { cd.style.outline = ''; }, 2000);
    };
    showBottom(secGet('ticket.bottom', 'c'));
    ltApply('ticket');
    // Kommentare in Portionen aufbauen: der Tab bleibt bedienbar, auch bei sehr vielen/großen Kommentaren
    const rseq = ui.renderSeq = (ui.renderSeq || 0) + 1;
    // Inhalte aufgeklappter Kommentare erst aufbauen, wenn sie in die Nähe des sichtbaren Bereichs gescrollt werden
    if (ui.commentIO) ui.commentIO.disconnect();
    const io = ui.commentIO = 'IntersectionObserver' in window ? new IntersectionObserver(entries => {
      for (const e of entries) if (e.isIntersecting) { io.unobserve(e.target); if (e.target.fill) e.target.fill(); }
    }, { root: panel.querySelector('.body'), rootMargin: '1500px 0px' }) : null;
    (async () => {
      const list = ui.comments;
      for (let i = 0; i < list.length; i += CFG.commentBatch) {
        if (i) { await sleep(0); if (rseq !== ui.renderSeq) return; }
        const frag = document.createDocumentFragment();
        for (const c of list.slice(i, i + CFG.commentBatch)) frag.appendChild(commentCard(c, ka, io));
        cBox.appendChild(frag);
      }
      if (!list.length) cBox.innerHTML = '<div class="hint" style="margin-top:8px">Noch keine Kommentare.</div>';
    })();
  }

  // HTML-Inhalt anzeigen; sehr große Inhalte (z. B. viele eingebettete Bilder) erst auf Klick
  // Unlesbaren Text erkennen (z. B. weiße Schrift auf weißem Grund aus Mails) und lesbar färben.
  // Vergleicht Schrift- und tatsächliche Hintergrundfarbe (Kontrast nach WCAG); unter 1,6 : 1 gilt als nicht erkennbar.
  const parseRgb = c => { const m = String(c).match(/rgba?\(([^)]+)\)/); if (!m) return null; const v = m[1].split(/[\s,/]+/).filter(Boolean).map(Number); return { r: v[0], g: v[1], b: v[2], a: v[3] ?? 1 }; };
  const lum = ({ r, g, b }) => { const f = x => { x /= 255; return x <= .03928 ? x / 12.92 : ((x + .055) / 1.055) ** 2.4; }; return .2126 * f(r) + .7152 * f(g) + .0722 * f(b); };
  const blend = (fg, bg) => ({ r: fg.r * fg.a + bg.r * (1 - fg.a), g: fg.g * fg.a + bg.g * (1 - fg.a), b: fg.b * fg.a + bg.b * (1 - fg.a), a: 1 });
  function bgOf(n) {
    for (let e = n; e && e.nodeType === 1; e = e.parentElement) { const c = parseRgb(getComputedStyle(e).backgroundColor); if (c && c.a > .5) return c; }
    return { r: 255, g: 255, b: 255, a: 1 };
  }
  function fixContrast(root) {
    if (!root || !root.isConnected || settings().fixContrast === false) return 0;
    let n = 0, seen = 0;
    const els = root.querySelectorAll('*');
    for (const e of els) {
      if (++seen > 4000) break;
      if (!/\S/.test([...e.childNodes].filter(x => x.nodeType === 3).map(x => x.nodeValue).join(''))) continue;
      const cs = getComputedStyle(e), fg = parseRgb(cs.color); if (!fg) continue;
      const bg = bgOf(e), f = blend(fg, bg), l1 = lum(f), l2 = lum(bg), ratio = (Math.max(l1, l2) + .05) / (Math.min(l1, l2) + .05);
      if (ratio >= 1.6) continue;
      e.style.setProperty('color', l2 > .4 ? '#1c1917' : '#f5f5f4', 'important'); e.dataset.mdqtFix = '1'; n++;
    }
    return n;
  }
  function fillHtml(box, html, empty = '') {
    html = html || '';
    if (!html) { box.innerHTML = empty; return; }
    if (html.length > CFG.bigHtmlMB * 1048576) {
      box.innerHTML = `<div class="hint">Umfangreicher Inhalt (${(html.length / 1048576).toFixed(1).replace('.', ',')} MB, z. B. viele eingebettete Bilder). <button class="btn sm sec">Anzeigen</button></div>`;
      box.querySelector('button').addEventListener('click', ev => { ev.stopPropagation(); box.innerHTML = showHtml(html); });
    } else box.innerHTML = showHtml(html);
  }

  // Verlauf: Anlage, Feldänderungen (MultiData-Protokoll), Kommentare, Mails, Anhänge – neueste zuerst
  async function renderHistory(box, t) {
    const seq = box.dataset.seq = String(Number(box.dataset.seq || 0) + 1);
    if (!box.children.length) box.innerHTML = '<div class="hint" style="margin-top:8px">Lade Protokoll …</div>';
    let proto = null, protoErr = null;
    try { proto = await loadProtocol(t.SID); } catch (e) { protoErr = e; }
    if (box.dataset.seq !== seq || !box.isConnected) return;
    const h = histGet(t.SID) || { ch: [], since: null };
    const who = id => id ? userLabel(id) : '–';
    const ev = [{ at: t.ANLAGE_DATUM, icon: '🆕', who: who(t.ANLAGE_USER_ID), what: 'Ticket angelegt', kind: 'x' }];
    for (const c of ui.comments || []) {
      const inbound = c.MEMO_IA == '1';
      const parts = [kontaktLabel(c.LST_ID), Number(c.LFZ_STD) ? fmtH(c.LFZ_STD) + ' h' : '', Number(c.INABR_STD) ? 'abr. ' + fmtH(c.INABR_STD) : '', isOnsite(c) ? '🚗 vor Ort' : ''].filter(Boolean);
      ev.push({ at: (inbound && c.EMAIL_DATUM) || c.LST_DATUM, icon: inbound ? '📥' : c.EMAIL_TO ? '✉' : '💬', who: inbound ? (c.EMAIL_TO || '–') : who(c.BEARBEITER_USER_ID),
        what: (inbound ? 'Mail eingegangen' : c.EMAIL_TO ? `Mail an ${c.EMAIL_TO}` : 'Kommentar') + (parts.length ? ' · ' + parts.join(' · ') : ''), csid: c.SID, kind: 'c' });
    }
    for (const d of ui.docs || []) ev.push({ at: d.DATUM, icon: '📎', who: d.CREATED_BY || '–', what: 'Anhang: ' + (d.DOCUMENT_NAME || '(ohne Namen)'), kind: 'd' });
    if (proto) for (const c of proto) ev.push({ at: c.at, icon: '✎', who: who(c.user), kind: 'f', src: 'md', what: c.from || c.to ? `${c.label}: ${c.from || '–'} → ${c.to || '–'}` : c.label });
    else for (const c of h.ch || []) ev.push({ at: c.at, icon: c.src === 'wb' ? '✎' : '↻', who: c.src === 'wb' ? who(c.by) : '–', kind: 'f', src: c.src, after: c.after,
      what: c.from || c.to ? `${c.label}: ${c.from || '–'} → ${c.to || '–'}` : c.label });
    ev.sort((a, b) => String(b.at || '').localeCompare(String(a.at || '')));
    const onlyCh = secGet('ticket.histOnly', false);
    box.innerHTML = `<div class="row" style="align-items:center;margin-top:6px"><label class="chk" style="margin:0"><input type="checkbox" data-ref="hiOnly"> nur Feldänderungen</label>
      <span class="hint" style="flex:1;text-align:right">${proto ? ''
        : `MultiData-Protokoll nicht abrufbar (${esc(protoErr && protoErr.message || '')}) – angezeigt werden die Änderungen, die die Werkbank selbst erkannt hat${h.since ? ` (seit ${fmtDateTime(h.since)})` : ''}.`}</span></div>`;
    $('hiOnly', box).checked = onlyCh;
    $('hiOnly', box).addEventListener('change', () => { secSet('ticket.histOnly', $('hiOnly', box).checked); renderHistory(box, t); });
    const tbl = el('table', { className: 'hist' });
    tbl.innerHTML = '<thead><tr><th>Zeit</th><th>Wer</th><th>Was</th></tr></thead>';
    const tb = el('tbody'); tbl.appendChild(tb);
    for (const e of ev.filter(e => !onlyCh || e.kind === 'f')) {
      const tr = el('tr', { className: e.kind === 'f' ? 'chgrow' : e.csid ? 'r' : '' });
      tr.innerHTML = `<td class="w"></td><td class="w"></td><td></td>`;
      tr.children[0].textContent = fmtDateTime(e.at);
      if (e.kind === 'f' && e.src === 'ext' && e.after) tr.children[0].title = `Erkannt beim Öffnen: geändert zwischen ${fmtDateTime(e.after)} und ${fmtDateTime(e.at)} (Zeit = letzte Änderung laut MultiData)`;
      tr.children[1].textContent = e.who;
      tr.children[2].textContent = `${e.icon} ${e.what}`;
      if (e.kind === 'f' && e.src !== 'md') tr.children[2].appendChild(el('span', { className: 'src', textContent: e.src === 'wb' ? 'Werkbank' : 'erkannt' }));
      if (e.csid) { tr.title = 'Klick: zum Kommentar'; tr.addEventListener('click', () => ui.showComment(e.csid)); }
      tb.appendChild(tr);
    }
    if (!tb.children.length) tb.innerHTML = '<tr><td colspan="3" class="hint">Keine Feldänderungen protokolliert.</td></tr>';
    box.appendChild(tbl);
  }
  const kontaktLabel = id => ((KONTAKTARTEN || []).find(k => k[0] === id) || [id, id || ''])[1];

  function commentCard(c, ka, io = null) {
    const card = el('div', { className: 'card' + (commentCollapsed(c.SID) ? ' collapsed' : '') });
    card.dataset.csid = c.SID;
    const kaName = (ka.find(k => k[0] === c.LST_ID) || [c.LST_ID, c.LST_ID])[1];
    const von = (c.LFZ_VON || '').slice(11, 16), bis = (c.LFZ_BIS || '').slice(11, 16);
    card.innerHTML = `
      <div class="meta" data-ref="cHead" title="Klicken zum Ein-/Ausklappen">
        <span class="tog"></span><b>${fmtDate(c.LST_DATUM)}</b>${von ? `<span>${von}–${bis}</span>` : ''}
        <span>${esc(c.BEARBEITER_USER_ID || '')}</span><span class="tag">${esc(kaName || '')}</span>
        <span>Std. <b>${fmtH(c.LFZ_STD)}</b></span>
        <span class="tag ${c.INABR_STD ? 'abr' : ''}">abr. ${fmtH(c.INABR_STD)}</span>
        ${c.LFZ_STD_MAN == 1 ? '<span class="tag">manuell</span>' : ''}
        ${isOnsite(c) ? `<span class="tag onsite" title="Wegzeit ${esc(c.WEGZEIT ?? '–')} · Wegstrecke ${esc(c.WEGSTRECKE ?? '–')}">🚗 vor Ort</span>` : ''}
        <span style="flex:1"></span>
        ${(c.EMAIL_TO || c.MEMO_IA == '1') ? `<button class="btn sm sec" data-r="one" title="Antworten">↩</button><button class="btn sm sec" data-r="all" title="Allen antworten">↩↩</button><button class="btn sm sec" data-r="fwd" title="Weiterleiten">↪</button>` : ''}
        <button class="btn sm sec" data-ref="cEdit">✎ Bearbeiten</button>
        <button class="btn sm warn" data-ref="cDel">🗑 Löschen</button>
      </div>
      <div class="mailinfo" data-ref="cMail" style="display:none"></div>
      <div class="txt"></div>`;
    // Inhalt erst aufbauen, wenn der Kommentar aufgeklappt ist (eingeklappte kosten so fast nichts)
    card.fill = () => { if (card.dataset.filled) return; card.dataset.filled = '1'; const tx = card.querySelector('.txt'); fillHtml(tx, c.NOTIZ); requestAnimationFrame(() => fixContrast(tx)); };
    if (!card.classList.contains('collapsed')) { if (io) io.observe(card); else card.fill(); }
    if (c.EMAIL_TO || c.EMAIL_DATUM || c.MEMO_IA == '1') {
      const mi = $('cMail', card); mi.style.display = '';
      mi.textContent = c.MEMO_IA == '1' ? `📥 Eingehende Mail von ${c.EMAIL_TO || '–'}${c.EMAIL_CC ? ' · Cc: ' + c.EMAIL_CC : ''}` :
        `✉ ${c.EMAIL_DATUM ? 'Mail ' + fmtDateTime(c.EMAIL_DATUM) : 'Mail (nicht versendet)'} · An: ${c.EMAIL_TO || '–'}` +
        `${c.EMAIL_CC ? ' · Cc: ' + c.EMAIL_CC : ''}${c.EMAIL_BCC ? ' · Bcc: ' + c.EMAIL_BCC : ''}`;
    }
    // Vorschau der ersten Zeile im eingeklappten Zustand
    const prev = el('span', { className: 'prev' }); prev.textContent = htmlToText(c.NOTIZ).slice(0, 120);
    $('cHead', card).insertBefore(prev, $('cHead', card).querySelector('span[style*="flex:1"]'));
    $('cHead', card).addEventListener('click', e => {
      if (e.target.closest('button')) return;
      const col = card.classList.toggle('collapsed');
      if (!col) card.fill();
      setCommentCollapsed(c.SID, col);
    });
    confirmBtn($('cDel', card), 'Wirklich löschen?', async () => {
      try { await deleteComment(c); await reloadTicket(); msg('tMsg', '✔ Kommentar gelöscht (Inhalt steht im Protokoll).', 'ok'); }
      catch (e) { msg('tMsg', '✖ ' + e.message, 'err'); }
    });
    $('cEdit', card).addEventListener('click', () => { ui.editing.add(c.SID); card.replaceWith(commentEditor(c, ka)); });
    card.querySelectorAll('[data-r]').forEach(b => b.addEventListener('click', () => {
      const inbound = c.MEMO_IA == '1';
      ui.reply && ui.reply({ inbound, from: inbound ? c.EMAIL_TO : null, user: c.BEARBEITER_USER_ID, to: c.EMAIL_TO, cc: c.EMAIL_CC,
        date: c.EMAIL_DATUM || c.LST_DATUM, subject: c.LST_TITEL, html: c.NOTIZ }, b.dataset.r);
    }));
    return card;
  }

  function commentEditor(c, ka) {
    const card = el('div', { className: 'card edit' });
    const date = (c.LFZ_VON || c.LST_DATUM || '').slice(0, 10);
    card.innerHTML = `
      <div class="row">
        <div class="c s" style="flex-basis:150px"><label class="l">Datum</label><input type="date" data-ref="eDate"></div>
        <div class="c s" style="flex-basis:95px"><label class="l">von</label><input type="time" data-ref="eFrom" step="900"></div>
        <div class="c s" style="flex-basis:95px"><label class="l">bis</label><input type="time" data-ref="eTo" step="900"></div>
        <div class="c s" style="flex-basis:170px"><label class="l">Kontaktart</label><select data-ref="eKa"></select></div>
      </div>
      <div class="row">
        <label class="chk"><input type="checkbox" data-ref="eMan"> Manuell (Stunden unabhängig von von/bis)</label>
        <div class="c s"><label class="l">Stunden</label><input type="text" data-ref="eStd"></div>
        <div class="c s"><label class="l">abr. Stunden</label><input type="text" data-ref="eAbr"></div>
        <div class="c"><div class="hint" data-ref="eHint"></div></div>
      </div>
      ${WEG_OK ? '<div class="togs"><label class="chk tgl" title="Vor-Ort-Termin: Wegzeit und Wegstrecke = 1 (Kennzeichen für die Buchhaltung)"><input type="checkbox" data-ref="eOnsite"> 🚗 Vor Ort</label></div>' : ''}
      <label class="l">Text</label>
      <div class="rte" contenteditable="true" spellcheck="true" lang="de" data-ref="eTxt"></div>
      <div class="row" style="margin-top:8px">
        <button class="btn" data-ref="eSave">Speichern</button>
        <button class="btn sec" data-ref="eCancel">Abbrechen</button>
      </div>`;
    $('eDate', card).value = date;
    $('eFrom', card).value = (c.LFZ_VON || '').slice(11, 16);
    $('eTo', card).value = (c.LFZ_BIS || '').slice(11, 16);
    for (const [id, n] of ka) $('eKa', card).appendChild(el('option', { value: id, textContent: n }));
    $('eKa', card).value = c.LST_ID;
    $('eMan', card).checked = c.LFZ_STD_MAN == 1;
    $('eStd', card).value = c.LFZ_STD ?? '';
    $('eAbr', card).value = c.INABR_STD ?? '';
    if (WEG_OK) $('eOnsite', card).checked = isOnsite(c);
    $('eTxt', card).innerHTML = sanitize(c.NOTIZ);
    rteBar($('eTxt', card), 'edit');
    const origHtml = $('eTxt', card).innerHTML;
    const sync = () => {
      const man = $('eMan', card).checked;
      $('eStd', card).disabled = !man; $('eAbr', card).disabled = !man;
      $('eHint', card).textContent = man ? 'Stunden und abr. Stunden werden manuell gesetzt.' : 'Stunden ergeben sich aus von/bis; abr. Stunden nur über „Manuell“ änderbar.';
    };
    $('eMan', card).addEventListener('change', sync); sync();

    $('eCancel', card).addEventListener('click', () => { ui.editing.delete(c.SID); card.replaceWith(commentCard(c, ka)); });
    $('eSave', card).addEventListener('click', ev => busy(ev.target, async () => {
      try {
        const ch = {};
        const html = $('eTxt', card).innerHTML;
        if (html !== origHtml) ch.html = sanitize(html);
        if ($('eKa', card).value !== c.LST_ID) ch.kontaktart = $('eKa', card).value;
        if (WEG_OK && $('eOnsite', card).checked !== isOnsite(c)) ch.onsite = $('eOnsite', card).checked;
        const d = $('eDate', card).value, f = $('eFrom', card).value, t = $('eTo', card).value;
        if (d !== date || f !== (c.LFZ_VON || '').slice(11, 16) || t !== (c.LFZ_BIS || '').slice(11, 16)) {
          if (!d || !f || !t) throw new Error('Datum, von und bis ausfüllen.');
          if (toMin(t) < toMin(f)) throw new Error('„bis“ liegt vor „von“.');
          Object.assign(ch, { date: d, from: toMin(f), to: toMin(t) });
        }
        const man = $('eMan', card).checked;
        if (man) {
          ch.manual = true;
          ch.std = parseHours($('eStd', card).value, false);
          ch.abr = parseHours($('eAbr', card).value, false);
        } else if (c.LFZ_STD_MAN == 1) ch.manual = false;
        if (!Object.keys(ch).length) { msg('tMsg', 'Keine Änderungen.'); return; }
        if (!await editComment(c, ch)) { msg('tMsg', 'Keine Änderungen.'); return; }
        ui.editing.delete(c.SID);
        await reloadTicket();
        msg('tMsg', '✔ Kommentar gespeichert.', 'ok');
      } catch (e) { msg('tMsg', '✖ ' + e.message, 'err'); }
    }));
    return card;
  }

  // --- Texteditor (alle Editoren der Werkbank): Listen, Einzüge, Einfügen, Rückgängig ---
  // Listen und Einzüge setzt die Werkbank selbst um statt mit execCommand('indent'/'outdent'): die Browser-Befehle verhalten
  // sich bei verschachtelten Listen und eingefügten Word-/Web-Inhalten unzuverlässig. Weil der Browser solche Änderungen nicht
  // kennt, hat der Editor ein eigenes Rückgängig/Wiederholen (Strg+Z / Strg+Y).
  const isList = n => !!n && n.nodeType === 1 && (n.tagName === 'UL' || n.tagName === 'OL');
  const BLOCK_TAGS = /^(P|DIV|H[1-6]|BLOCKQUOTE|TABLE|UL|OL|PRE|HR)$/;
  const elOf = n => n && (n.nodeType === 1 ? n : n.parentElement);
  const nodeLen = n => n.nodeType === 3 ? n.length : n.childNodes.length;
  function selRange(rte) {
    const s = getSelection(); if (!s.rangeCount) return null;
    const r = s.getRangeAt(0); return rte.contains(r.commonAncestorContainer) ? r : null;
  }
  function setCaret(node, off = 0) {
    const r = document.createRange(), s = getSelection();
    r.setStart(node, Math.min(off, nodeLen(node))); r.collapse(true);
    s.removeAllRanges(); s.addRange(r);
  }
  // Einfügemarke an den Anfang des ersten Textes in el (bzw. an den Anfang von el)
  function caretInto(el) {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const t = w.nextNode();
    if (t) setCaret(t, 0); else setCaret(el, 0);
  }
  // markierte Listenpunkte (nur die obersten – Unterpunkte bewegen sich mit ihrem Punkt)
  function selLis(rte) {
    const r = selRange(rte); if (!r) return [];
    const a = elOf(r.startContainer).closest('li'), b = elOf(r.endContainer).closest('li');
    if (r.collapsed || a === b) return a && rte.contains(a) ? [a] : [];
    // Punkte, die die Markierung nur umschließen (Elternpunkt), zählen nicht – außer die Markierung beginnt in ihrem Text
    const all = [...rte.querySelectorAll('li')].filter(li => r.intersectsNode(li) && (li === a || !li.contains(r.commonAncestorContainer)));
    return all.filter(li => !all.some(o => o !== li && o.contains(li)));
  }
  // Auswahl über DOM-Umbauten hinweg erhalten. fn() gibt das Element zurück, in dem die Einfügemarke landen soll,
  // falls ihr bisheriger Ort beim Umbau entfernt wurde (z. B. leerer Listenpunkt → neuer Absatz).
  function keepSel(rte, fn) {
    const r = selRange(rte), pos = r && [r.startContainer, r.startOffset, r.endContainer, r.endOffset];
    const landing = fn();
    try {
      if (pos && pos[0].isConnected && pos[2].isConnected && rte.contains(pos[0])) {
        const n = document.createRange(); n.setStart(pos[0], Math.min(pos[1], nodeLen(pos[0]))); n.setEnd(pos[2], Math.min(pos[3], nodeLen(pos[2])));
        const s = getSelection(); s.removeAllRanges(); s.addRange(n);
      } else if (landing && landing.isConnected) caretInto(landing);
    } catch { /* Auswahl nicht wiederherstellbar */ }
  }
  // Art einer neuen Unterebene: wie andere Unterlisten dieser Liste, sonst Aufzählung (•)
  function subListTag(list) {
    for (const li of list.children) { const s = [...li.children].find(isList); if (s) return s.tagName; }
    return 'UL';
  }
  function indentLi(li) {
    const prev = li.previousElementSibling, list = li.parentElement;
    if (!prev || prev.tagName !== 'LI') return null; // der erste Punkt einer Ebene kann nicht tiefer (wie in Word)
    let sub = prev.lastElementChild;
    if (!isList(sub)) { sub = document.createElement(subListTag(list)); prev.appendChild(sub); }
    sub.appendChild(li);
    // eigene Unterpunkte von li, die nun gleichrangig mit li wären, bleiben unter li
    return li;
  }
  // gibt das Element zurück, in dem der Punkt danach steht (verschobener Punkt oder neuer Absatz)
  function outdentLi(li) {
    const list = li.parentElement; if (!isList(list)) return null;
    const outer = list.parentElement, after = [];
    for (let n = li.nextElementSibling; n; n = n.nextElementSibling) after.push(n);
    let landing = li;
    if (outer && outer.tagName === 'LI') {
      // eine Ebene höher; folgende Punkte derselben Ebene werden Unterpunkte (Reihenfolge bleibt)
      if (after.length) {
        const last = li.lastElementChild;
        const sub = isList(last) && last.tagName === list.tagName ? last : li.appendChild(document.createElement(list.tagName));
        after.forEach(n => sub.appendChild(n));
      }
      outer.after(li);
    } else {
      // oberste Ebene → normaler Absatz; folgende Punkte bleiben eine eigene Liste darunter
      let ref = list, p = null; landing = null;
      const put = n => { ref.after(n); ref = n; if (!landing) landing = n; };
      for (const n of [...li.childNodes]) {
        if (n.nodeType === 1 && BLOCK_TAGS.test(n.tagName)) { p = null; put(n); }
        else { if (!p) { p = document.createElement('p'); put(p); } p.appendChild(n); }
      }
      if (!landing || !landing.textContent.trim() && !landing.querySelector?.('img,br')) {
        if (!landing) { p = document.createElement('p'); put(p); }
        if (!landing.querySelector('br') && !landing.textContent.trim()) landing.appendChild(document.createElement('br'));
      }
      if (after.length) {
        const tail = document.createElement(list.tagName);
        for (const a of [...list.attributes]) if (a.name !== 'start') tail.setAttribute(a.name, a.value);
        // Nummerierung fortsetzen: neue Liste beginnt mit der nächsten Nummer
        if (list.tagName === 'OL') tail.setAttribute('start', String((Number(list.getAttribute('start')) || 1) + [...list.children].indexOf(li)));
        after.forEach(n => tail.appendChild(n)); put(tail);
      }
      li.remove();
    }
    if (!list.children.length) list.remove();
    return landing;
  }
  const toPx = v => { const m = String(v || '').match(/^(-?[\d.]+)(px|pt|em|cm|mm)?$/); if (!m) return 0; const f = { pt: 4 / 3, em: 16, cm: 37.8, mm: 3.78 }[m[2]] || 1; return parseFloat(m[1]) * f; };
  function blockAt(rte) {
    const r = selRange(rte); if (!r) return null;
    const b = elOf(r.startContainer).closest('p,div,h1,h2,h3,h4,h5,h6,blockquote,pre');
    return b && b !== rte && rte.contains(b) ? b : null;
  }
  // Absatz (außerhalb von Listen) ein-/ausrücken: Einzug als margin-left im 40-px-Raster; entfernt auch Einzüge
  // aus eingefügten Inhalten (pt/em, text-indent, blockquote)
  function indentBlock(rte, dir) {
    let b = blockAt(rte);
    if (!b) { // Text direkt im Editor: Zeile in einen Absatz fassen
      const r = selRange(rte); if (!r) return;
      let top = r.startContainer === rte ? rte.childNodes[Math.min(r.startOffset, rte.childNodes.length - 1)] : r.startContainer;
      while (top && top.parentNode !== rte) top = top.parentNode;
      if (!top || (top.nodeType === 1 && BLOCK_TAGS.test(top.tagName))) return;
      const line = [top];
      for (let n = top.previousSibling; n && !(n.nodeType === 1 && (n.tagName === 'BR' || BLOCK_TAGS.test(n.tagName))); n = n.previousSibling) line.unshift(n);
      for (let n = top.nextSibling; n && !(n.nodeType === 1 && BLOCK_TAGS.test(n.tagName)); n = n.nextSibling) { line.push(n); if (n.nodeType === 1 && n.tagName === 'BR') break; }
      keepSel(rte, () => { b = document.createElement('p'); line[0].before(b); line.forEach(n => b.appendChild(n)); return b; });
    }
    if (dir < 0) {
      const bq = b.closest('blockquote');
      if (bq && rte.contains(bq) && toPx(b.style.marginLeft) <= 0) { keepSel(rte, () => { const f = bq.firstChild; while (bq.firstChild) bq.before(bq.firstChild); bq.remove(); return f; }); return; }
      b.style.textIndent = '';
    }
    const cur = toPx(b.style.marginLeft) || toPx(b.style.paddingLeft);
    const next = dir > 0 ? (Math.floor(cur / 40) + 1) * 40 : Math.max(0, Math.floor((cur - 40) / 40) * 40); // 36pt → 0
    b.style.paddingLeft = '';
    b.style.marginLeft = next ? next + 'px' : '';
    if (!b.getAttribute('style')) b.removeAttribute('style');
  }
  function indentSel(rte, dir) {
    const lis = selLis(rte);
    if (!lis.length) { indentBlock(rte, dir); return; }
    keepSel(rte, () => { let land = null; for (const li of (dir > 0 ? lis : [...lis].reverse())) land = (dir > 0 ? indentLi : outdentLi)(li) || land; return land; });
  }
  // Chrome legt eine neue Liste in einem Absatz an (<p><ol>…</ol></p>) – ungültig und beim Speichern zerrissen: Liste herausziehen
  function listsOutOfP(rte) {
    let first = null;
    for (const list of [...rte.querySelectorAll('p > ul, p > ol')]) {
      const p = list.parentElement; if (!rte.contains(p)) continue;
      const rest = []; for (let n = list.nextSibling; n; n = n.nextSibling) rest.push(n);
      p.after(list);
      if (rest.some(n => n.textContent.trim() || (n.nodeType === 1 && n.querySelector?.('img')))) { const q = p.cloneNode(false); rest.forEach(n => q.appendChild(n)); list.after(q); } else rest.forEach(n => n.remove());
      if (!p.textContent.trim() && !p.querySelector('img')) p.remove();
      first = first || list;
    }
    return first;
  }
  // Liste ein/aus bzw. Listenart wechseln (• ↔ 1.)
  function toggleList(rte, tag) {
    const lis = selLis(rte);
    if (!lis.length) { document.execCommand(tag === 'UL' ? 'insertUnorderedList' : 'insertOrderedList'); keepSel(rte, () => listsOutOfP(rte)); return; }
    const lists = [...new Set(lis.map(li => li.parentElement))];
    if (lists.every(l => l.tagName === tag)) {
      keepSel(rte, () => { let land = null; [...lis].reverse().forEach(li => { let cur = li; for (let i = 0; i < 10 && cur && cur.tagName === 'LI' && isList(cur.parentElement); i++) cur = outdentLi(cur); land = cur || land; }); return land; });
    } else keepSel(rte, () => {
      lists.filter(l => l.tagName !== tag).forEach(l => {
        const n = document.createElement(tag);
        for (const a of [...l.attributes]) if (a.name !== 'type' && a.name !== 'start') n.setAttribute(a.name, a.value);
        while (l.firstChild) n.appendChild(l.firstChild);
        l.replaceWith(n);
      });
      return lis[0];
    });
  }
  // Steht die Einfügemarke ganz am Anfang des Listenpunkts?
  function atLiStart(rte) {
    const s = getSelection(); if (!s.rangeCount || !s.isCollapsed) return null;
    const li = elOf(s.anchorNode).closest('li'); if (!li || !rte.contains(li)) return null;
    const r = document.createRange(); r.setStart(li, 0); r.setEnd(s.anchorNode, s.anchorOffset);
    const frag = r.cloneContents();
    return frag.textContent.replace(/[\u200b\ufeff]/g, '') === '' && !frag.querySelector('img,br') ? li : null;
  }
  const liEmpty = li => ![...li.childNodes].some(n => isList(n) || (n.nodeType === 1 && (n.tagName === 'IMG' || (n.querySelector && n.querySelector('img')))) ||
    String(n.textContent || '').replace(/[\u00a0\u200b\s]/g, '') !== '');
  // Tab in Tabellen: zur nächsten/vorigen Zelle
  function tabCell(rte, back) {
    const r = selRange(rte), cell = r && elOf(r.startContainer).closest('td,th');
    if (!cell || !rte.contains(cell)) return false;
    const cells = [...cell.closest('table').querySelectorAll('td,th')], i = cells.indexOf(cell), next = cells[i + (back ? -1 : 1)];
    if (next) { const sel = getSelection(), rr = document.createRange(); rr.selectNodeContents(next); sel.removeAllRanges(); sel.addRange(rr); }
    return true;
  }

  // --- Einfügen: Word-Listen in echte Listen, Fremdformatierung entfernen ---
  function cleanWordLists(html) {
    if (!/mso-list/i.test(html)) return html;
    const doc = new DOMParser().parseFromString(html, 'text/html');
    let top = null, stack = [];
    for (const p of [...doc.querySelectorAll('p')]) {
      const m = (p.getAttribute('style') || '').match(/mso-list:\s*l\d+\s+level(\d+)/i);
      if (!m) { top = null; continue; }
      const level = Math.max(1, Math.min(9, +m[1]));
      const ign = [...p.querySelectorAll('span')].find(s => /mso-list:\s*ignore/i.test(s.getAttribute('style') || ''));
      const marker = ign ? ign.textContent.replace(/\u00a0/g, ' ').trim() : '';
      if (ign) { let par = ign.parentElement; ign.remove(); while (par && par !== p && !par.childNodes.length) { const up = par.parentElement; par.remove(); par = up; } }
      const tag = /^(\d+|[a-z]|[ivxlcdm]+)[.)]$/i.test(marker) ? 'ol' : 'ul';
      const li = doc.createElement('li');
      while (p.firstChild) li.appendChild(p.firstChild);
      if (!top || p.previousElementSibling !== top) { top = doc.createElement(tag); p.before(top); stack = [top]; }
      while (stack.length > level) stack.pop();
      while (stack.length < level) {
        const cur = stack[stack.length - 1], host = cur.lastElementChild || cur.appendChild(doc.createElement('li'));
        const sub = doc.createElement(tag); host.appendChild(sub); stack.push(sub);
      }
      stack[stack.length - 1].appendChild(li);
      p.remove();
    }
    return doc.body.innerHTML;
  }
  const rgbOf = c => { const m = String(c || '').match(/rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/i); return m ? [+m[1], +m[2], +m[3], m[4] == null ? 1 : +m[4]] : null; };
  // Fremde Formatierung beim Einfügen entfernen (Schriftart, -größe, Abstände, Zeilenhöhe …), damit der Text wie der eigene
  // aussieht und beim Weiterschreiben nichts „mitwandert“. Fett/kursiv/unterstrichen, Farben, Ausrichtung, Listen,
  // Tabellen, Links und Bilder bleiben.
  function cleanPaste(html) {
    const doc = new DOMParser().parseFromString(cleanWordLists(html), 'text/html');
    const unwrap = n => { while (n.firstChild) n.before(n.firstChild); n.remove(); };
    doc.querySelectorAll('b[id^="docs-internal-guid"],span[id^="docs-internal-guid"]').forEach(unwrap); // Google Docs
    try { doc.querySelectorAll('o\\:p, xml, meta, style, title, colgroup').forEach(n => n.remove()); } catch { /* ignore */ }
    for (const n of [...doc.body.querySelectorAll('*')]) {
      const st = n.style, tag = n.tagName;
      const fw = st.fontWeight, bold = /^(bold|bolder|[6-9]00)$/.test(fw), notBold = /^(normal|[1-4]00)$/.test(fw);
      const ital = st.fontStyle === 'italic', und = /underline/.test(st.textDecoration || st.textDecorationLine || '');
      const keep = [];
      const col = rgbOf(st.color); if (col && col[3] > 0 && Math.max(col[0], col[1], col[2]) - Math.min(col[0], col[1], col[2]) > 40) keep.push(`color:${st.color}`); // nur farbiger Text, kein Grau/Schwarz/Weiß
      const bg = rgbOf(st.backgroundColor); if (bg && bg[3] > 0.05 && bg[0] + bg[1] + bg[2] < 735) keep.push(`background-color:${st.backgroundColor}`);
      if (/^(center|right|justify)$/.test(st.textAlign) && /^(P|DIV|TD|TH|H[1-6])$/.test(tag)) keep.push(`text-align:${st.textAlign}`);
      if (/^(TD|TH|TABLE)$/.test(tag)) for (const k of ['border', 'border-top', 'border-bottom', 'border-left', 'border-right', 'padding', 'border-collapse', 'vertical-align', 'width'])
        if (st.getPropertyValue(k)) keep.push(`${k}:${st.getPropertyValue(k)}`);
      for (const a of [...n.attributes]) if (!/^(href|src|alt|title|colspan|rowspan|width|height|start|type|dir|target)$/i.test(a.name)) n.removeAttribute(a.name);
      if (keep.length) n.setAttribute('style', keep.join(';'));
      if ((tag === 'B' || tag === 'STRONG') && notBold) { unwrap(n); continue; }
      const wrapIn = t => { const w = doc.createElement(t); while (n.firstChild) w.appendChild(n.firstChild); n.appendChild(w); };
      if (bold && !/^(B|STRONG|H[1-6]|TH)$/.test(tag)) wrapIn('b');
      if (ital && !/^(I|EM)$/.test(tag)) wrapIn('i');
      if (und && tag !== 'U' && tag !== 'A') wrapIn('u');
      if ((tag === 'SPAN' || tag === 'FONT') && !n.attributes.length) unwrap(n);
    }
    // Absätze in Listenpunkten auflösen (aus Dokument-Editoren): sonst erzeugt Enter keinen neuen Punkt, sondern eine Zeile im selben
    for (const li of [...doc.body.querySelectorAll('li')]) {
      const ps = [...li.children].filter(c => c.tagName === 'P' || c.tagName === 'DIV');
      ps.forEach((pp, i) => { if (i && pp.previousSibling && !(pp.previousSibling.nodeType === 1 && /^(UL|OL|BR)$/.test(pp.previousSibling.tagName))) pp.before(doc.createElement('br')); unwrap(pp); });
    }
    // leere Absätze am Anfang/Ende des eingefügten Inhalts weglassen
    for (const pick of [b => b.firstElementChild, b => b.lastElementChild]) {
      let e; while ((e = pick(doc.body)) && /^(P|DIV)$/.test(e.tagName) && !e.textContent.trim() && !e.querySelector('img,table')) e.remove();
    }
    return sanitize(doc.body.innerHTML);
  }

  // --- Rückgängig / Wiederholen (Stand + Einfügemarke) ---
  function undoManager(rte) {
    const undo = [], redo = []; let open = false, timer = null;
    const path = node => { const p = []; while (node && node !== rte) { if (!node.parentNode) return null; p.unshift([...node.parentNode.childNodes].indexOf(node)); node = node.parentNode; } return node === rte ? p : null; };
    const resolve = p => { let n = rte; for (const i of p || []) { n = n.childNodes[i]; if (!n) return null; } return n; };
    const snap = () => { const r = selRange(rte); return { html: rte.innerHTML, sel: r ? [path(r.startContainer), r.startOffset, path(r.endContainer), r.endOffset] : null }; };
    const restore = st => {
      rte.innerHTML = st.html;
      try {
        const a = st.sel && resolve(st.sel[0]), b = st.sel && resolve(st.sel[2]);
        if (a && b) { const r = document.createRange(); r.setStart(a, Math.min(st.sel[1], nodeLen(a))); r.setEnd(b, Math.min(st.sel[3], nodeLen(b))); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
        else caretInto(rte);
      } catch { /* ignore */ }
      rte.dispatchEvent(new Event('input', { bubbles: true }));
    };
    const checkpoint = () => {
      open = false; clearTimeout(timer);
      const s = snap(), top = undo[undo.length - 1];
      if (!top || top.html !== s.html) { undo.push(s); if (undo.length > 200) undo.shift(); }
      redo.length = 0;
    };
    const doUndo = () => { open = false; const cur = snap(); while (undo.length && undo[undo.length - 1].html === cur.html) undo.pop(); if (!undo.length) return; redo.push(cur); restore(undo.pop()); };
    const doRedo = () => { open = false; if (!redo.length) return; undo.push(snap()); restore(redo.pop()); };
    // Tippen: ein Rückgängig-Schritt je Eingabe-Pause bzw. je Wort/Zeile
    rte.addEventListener('beforeinput', e => {
      if (e.inputType === 'historyUndo' || e.inputType === 'historyRedo') { e.preventDefault(); (e.inputType === 'historyUndo' ? doUndo : doRedo)(); return; }
      const brk = /insertParagraph|insertLineBreak|insertFromPaste|insertFromDrop|delete(Content|Word|Soft|Hard)|format/.test(e.inputType) || e.data === ' ';
      if (!open || brk) { checkpoint(); open = !brk; }
      clearTimeout(timer); timer = setTimeout(() => { open = false; }, 800);
    });
    rte.addEventListener('keydown', e => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      const k = e.key.toLowerCase();
      if (k === 'z' && !e.shiftKey) { e.preventDefault(); doUndo(); }
      else if (k === 'y' || (k === 'z' && e.shiftKey)) { e.preventDefault(); doRedo(); }
    });
    rte.addEventListener('mousedown', () => { open = false; });
    return { checkpoint, undo: doUndo, redo: doRedo };
  }

  // --- Größe des Textfelds: unten rechts ziehen; die Größe wird je Editor-Art gemerkt ---
  function resizable(rte, key) {
    if (!key) return;
    const all = () => store.get('mdqt.rteSize', {});
    const h = all()[key];
    if (h) { rte.style.height = h + 'px'; rte.style.maxHeight = 'none'; }
    rte.addEventListener('mousedown', e => { // Griff unten rechts: Begrenzung aufheben, damit man größer ziehen kann
      const b = rte.getBoundingClientRect();
      if (e.clientX > b.right - 20 && e.clientY > b.bottom - 20) { rte.style.maxHeight = 'none'; rte.dataset.resizing = '1'; }
    });
    document.addEventListener('mouseup', function up() {
      if (!rte.isConnected) { document.removeEventListener('mouseup', up); return; }
      if (!rte.dataset.resizing) return; delete rte.dataset.resizing;
      const v = Math.round(rte.getBoundingClientRect().height); if (v > 40) store.set('mdqt.rteSize', { ...all(), [key]: v });
    });
  }

  // --- Alles zusammen: Tastatur, Einfügen, Werkzeugleiste, Rückgängig, Größe ---
  // before(): z. B. gemerkte Auswahl wiederherstellen (Werkzeugleiste mit Auswahlfeldern nimmt den Fokus)
  function setupRte(rte, { toolbar = null, before = () => rte.focus(), after = () => rte.dispatchEvent(new Event('input', { bubbles: true })), sizeKey = null } = {}) {
    if (rte.dataset.rteReady) return rte._um; rte.dataset.rteReady = '1';
    const um = rte._um = undoManager(rte);
    const op = fn => { um.checkpoint(); fn(); after(); };
    // Enter erzeugt <p> (wie in der Anzeige); beim Verlassen zurück auf den Browser-Standard (andere Editoren der Seite)
    rte.addEventListener('focus', () => { try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch { /* ignore */ } });
    rte.addEventListener('blur', () => { try { document.execCommand('defaultParagraphSeparator', false, 'div'); } catch { /* ignore */ } });
    rte.addEventListener('keydown', e => {
      if (e.key === 'Tab' && !e.ctrlKey && !e.altKey && !e.metaKey) {
        e.preventDefault();
        if (tabCell(rte, e.shiftKey)) return;
        op(() => indentSel(rte, e.shiftKey ? -1 : 1)); return;
      }
      if (e.key === 'Backspace' && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
        const li = atLiStart(rte); if (li) { e.preventDefault(); op(() => keepSel(rte, () => outdentLi(li))); }
        return;
      }
      if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
        const s = getSelection(), li = s.rangeCount && s.isCollapsed ? elOf(s.anchorNode).closest('li') : null;
        if (li && rte.contains(li) && liEmpty(li)) { e.preventDefault(); op(() => keepSel(rte, () => outdentLi(li))); }
      }
    });
    rte.addEventListener('paste', async e => {
      const items = [...(e.clipboardData?.items || [])];
      const imgs = items.filter(i => i.kind === 'file' && i.type.startsWith('image/')).map(i => i.getAsFile()).filter(Boolean);
      const html = e.clipboardData?.getData('text/html');
      if (!imgs.length && !html) return; // reiner Text: Browser fügt ein
      e.preventDefault(); um.checkpoint();
      if (imgs.length && !html) {
        for (const f of imgs) await new Promise(res => { const fr = new FileReader(); fr.onload = () => { document.execCommand('insertHTML', false, `<img src="${fr.result}" alt="${esc(f.name || 'Bild')}">`); res(); }; fr.readAsDataURL(f); });
      } else document.execCommand('insertHTML', false, cleanPaste(html));
      after();
    });
    resizable(rte, sizeKey);
    if (toolbar) {
      toolbar.querySelectorAll('button[data-li]').forEach(b => b.addEventListener('mousedown', e => {
        e.preventDefault(); before();
        const a = b.dataset.li;
        op(() => { if (a === 'in' || a === 'out') indentSel(rte, a === 'in' ? 1 : -1); else toggleList(rte, a === 'ol' ? 'OL' : 'UL'); });
        syncBar();
      }));
      // Knöpfe zeigen den Zustand an der Einfügemarke (fett, Liste …)
      const syncBar = () => {
        const r = selRange(rte); if (!r) return;
        const at = elOf(r.startContainer), list = at.closest('ul,ol');
        for (const b of toolbar.querySelectorAll('button[data-cmd]')) {
          if (!/^(bold|italic|underline)$/.test(b.dataset.cmd)) continue;
          let on = false; try { on = document.queryCommandState(b.dataset.cmd); } catch { /* ignore */ }
          b.classList.toggle('on', !!on);
        }
        toolbar.querySelectorAll('button[data-li=ul],button[data-li=ol]').forEach(b => b.classList.toggle('on', !!list && rte.contains(list) && list.tagName === b.dataset.li.toUpperCase()));
      };
      let seen = false;
      const onSel = () => {
        if (rte.isConnected) seen = true; else if (seen) { document.removeEventListener('selectionchange', onSel); return; }
        if (rte.contains(getSelection().anchorNode)) syncBar();
      };
      document.addEventListener('selectionchange', onSel);
    }
    return um;
  }
  const LIST_BTNS = `<button type="button" data-li="ul" title="Aufzählung ein/aus">•≡</button><button type="button" data-li="ol" title="Nummerierung ein/aus">1≡</button>
    <button type="button" data-li="out" title="Einzug verringern (Umschalt+Tab; am Anfang eines Punkts auch Rücktaste)">⇤</button><button type="button" data-li="in" title="Einzug vergrößern (Tab)">⇥</button>`;
  // ================= DIKTIEREN (Spracheingabe) =================
  // Spracherkennung des Browsers (Web Speech API; Chrome/Edge). Der Browser schickt das Audio dafür an seinen Anbieter.
  // Erkannter Text wird an der Einfügemarke eingefügt (Editor: wie getippt, mit Rückgängig; Textfeld: an der Cursorposition).
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  const dict = { rec: null, target: null, btn: null, on: false };
  const MIC_TITLE = 'Diktieren: Klick startet, erneuter Klick oder Esc beendet.\nSprachbefehle: „Punkt“, „Komma“, „Fragezeichen“, „neue Zeile“, „neuer Absatz“ (⚙ → Diktieren)';
  const SPOKEN = [[/\s*\bneuer absatz\b\s*/gi, '\n\n'], [/\s*\bneue zeile\b\s*/gi, '\n'], [/\s*\bdoppelpunkt\b/gi, ':'], [/\s*\bfragezeichen\b/gi, '?'],
    [/\s*\bausrufezeichen\b/gi, '!'], [/\s*\bkomma\b/gi, ','], [/\s*\bpunkt\b/gi, '.']];
  const dictBar = el('div', { className: 'dictbar' });
  dictBar.innerHTML = '<span class="rec"></span><span class="dt">Diktat läuft …</span><span class="im"></span><button type="button" class="btn sm sec">■ Stopp</button>';
  dictBar.prepend(gripFor(dictBar, 'dict'));
  dictBar.querySelector('button').addEventListener('click', () => dictStop());
  panel.appendChild(dictBar);
  const applyDictShow = () => panel.classList.toggle('nomic', settings().dictShow === false);
  applyDictShow();
  function dictInsert(target, raw) {
    let t = String(raw || '').trim(); if (!t) return;
    if (settings().dictCommands !== false) for (const [re, r] of SPOKEN) t = t.replace(re, r);
    const isRte = target.isContentEditable;
    let before;
    if (isRte) {
      target.focus();
      const sel = getSelection();
      if (!sel.rangeCount || !target.contains(sel.anchorNode)) { const r = document.createRange(); r.selectNodeContents(target); r.collapse(false); sel.removeAllRanges(); sel.addRange(r); }
      const r = sel.getRangeAt(0).cloneRange(); r.setStart(target, 0); before = r.toString();
    } else before = target.value.slice(0, target.selectionStart ?? target.value.length);
    // Satzanfang groß, Leerzeichen zum vorhandenen Text
    if (!before.trim() || /[.!?:]\s*$|\n\s*$/.test(before)) t = t.replace(/^(\s*)(\p{Ll})/u, (m, a, c) => a + c.toUpperCase());
    t = t.replace(/([.!?]\s+|\n)(\p{Ll})/gu, (m, a, c) => a + c.toUpperCase());
    if (before && !/\s$/.test(before) && !/^[\s.,:!?]/.test(t)) t = ' ' + t;
    if (isRte) {
      if (target._um) target._um.checkpoint();
      t.split('\n').forEach((part, i) => { if (i) document.execCommand('insertLineBreak'); if (part) document.execCommand('insertText', false, part); });
    } else {
      if (target.tagName === 'INPUT') t = t.replace(/\s*\n+\s*/g, ' ');
      const a = target.selectionStart ?? target.value.length, b = target.selectionEnd ?? a;
      target.setRangeText(t, a, b, 'end');
    }
    target.dispatchEvent(new Event('input', { bubbles: true })); // Entwurf speichern usw.
  }
  const dictErr = {
    'not-allowed': 'Mikrofon nicht erlaubt – in der Adressleiste beim Symbol links das Mikrofon für diese Seite erlauben.',
    'service-not-allowed': 'Spracherkennung ist in diesem Browser gesperrt (Richtlinie?). Chrome oder Edge verwenden.',
    'audio-capture': 'Kein Mikrofon gefunden.',
    'network': 'Spracherkennung nicht erreichbar – Internetverbindung prüfen (der Dienst des Browsers wird benötigt).',
    'language-not-supported': 'Diese Sprache wird von der Spracherkennung nicht unterstützt (⚙ → Diktieren).',
  };
  function dictUi(interim = '') {
    panel.querySelectorAll('.mic').forEach(b => { const on = dict.on && b === dict.btn; b.classList.toggle('on', on); b.title = on ? 'Diktat beenden (Klick oder Esc)' : (SR ? MIC_TITLE : b.title); });
    dictBar.classList.toggle('show', dict.on);
    if (dict.on) applyPos(dictBar, 'dict');
    dictBar.querySelector('.im').textContent = interim;
  }
  function dictStop() {
    dict.on = false;
    try { if (dict.rec) dict.rec.stop(); } catch { /* schon beendet */ }
    dictUi();
  }
  function dictStart(target, btn) {
    if (dict.on) { const same = dict.target === target; dictStop(); if (same) return; }
    const rec = new SR();
    rec.lang = settings().dictLang || 'de-DE'; rec.continuous = true; rec.interimResults = true;
    Object.assign(dict, { rec, target, btn, on: true });
    rec.onresult = e => {
      let interim = '';
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const r = e.results[i];
        if (r.isFinal) dictInsert(target, r[0].transcript); else interim += r[0].transcript;
      }
      if (dict.rec === rec) dictUi(interim);
    };
    rec.onerror = e => {
      if (e.error === 'no-speech' || e.error === 'aborted') return; // Pause beim Sprechen bzw. selbst beendet
      if (dict.rec === rec) { dict.on = false; dictUi(); }
      toast(dictErr[e.error] || 'Diktat abgebrochen: ' + e.error);
    };
    // Der Browser beendet die Erkennung nach längeren Pausen von selbst → weiterlaufen lassen, bis der Nutzer stoppt
    rec.onend = () => {
      if (dict.rec !== rec) return;
      if (dict.on && target.isConnected) { try { rec.start(); return; } catch { /* neu starten nicht möglich */ } }
      dict.on = false; dictUi();
    };
    try { rec.start(); } catch (e) { dict.on = false; toast('Diktat konnte nicht starten: ' + e.message); }
    dictUi();
  }
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && dict.on) { e.stopPropagation(); dictStop(); } }, true);
  // Mikrofon-Knopf für ein Textfeld (Editor, textarea oder input)
  function micBtn(target, extraClass = '') {
    const b = el('button', { type: 'button', className: 'mic' + (extraClass ? ' ' + extraClass : ''), textContent: '🎤',
      title: SR ? MIC_TITLE : 'Diktieren wird von diesem Browser nicht unterstützt – bitte Chrome oder Edge verwenden.' });
    if (!SR) b.disabled = true;
    b.addEventListener('mousedown', e => e.preventDefault()); // Einfügemarke im Textfeld behalten
    b.addEventListener('click', () => dictStart(target, b));
    return b;
  }
  $('nTitleL').appendChild(micBtn($('nTitle'), 'inl'));
  $('nDescL').appendChild(micBtn($('nDesc'), 'inl'));

  // ================= COPILOT (Text korrigieren / umformulieren) =================
  // Copilot hat keine Schnittstelle für die Werkbank. Ablauf deshalb: Anweisung + Text in die Zwischenablage, Copilot öffnen
  // (Text zusätzlich über ?q= in der Adresse, falls Copilot das übernimmt), dort senden und die Antwort kopieren,
  // dann „📋 Antwort einfügen“: ersetzt die Auswahl bzw. den eigenen Text (Signatur und zitierte Mail bleiben unverändert).
  const AI_DEFAULT_URL = 'https://m365.cloud.microsoft/chat';
  const AI_FIX = 'Korrigiere Rechtschreibung, Grammatik und Zeichensetzung des folgenden Textes. Ändere Inhalt, Tonfall und Aufbau nicht; behalte Absätze und Aufzählungen bei.';
  // Vorlagen (eigene unter ⚙ → Copilot): Name im Menü + Anweisung. {text} in der Anweisung = Stelle, an der der Text eingesetzt wird.
  const AI_DEFAULTS = [
    { id: 'fix', name: '✓ Korrigieren', code: '#K', prompt: AI_FIX },
    { id: 'polish', name: '✨ Freundlicher & klarer', code: '#F', prompt: 'Formuliere den folgenden Text freundlich, professionell und gut verständlich für Kunden. Inhalt nicht verändern, Absätze und Aufzählungen beibehalten.' },
    { id: 'short', name: '✂ Kürzer', code: '#KZ', prompt: 'Kürze den folgenden Text auf das Wesentliche, ohne Informationen wegzulassen. Aufzählungen beibehalten.' },
    { id: 'en', name: '🇬🇧 Auf Englisch', code: '#EN', prompt: 'Übersetze den folgenden Text ins Englische (professioneller IT-Support-Ton). Absätze und Aufzählungen beibehalten.' },
  ];
  // ältere Einstellung „eigene Anweisung für Korrigieren“ wird übernommen
  const aiActionsRaw = () => settings().aiActions ?? AI_DEFAULTS.map(a => a.id === 'fix' && settings().aiFixPrompt ? { ...a, prompt: settings().aiFixPrompt } : a);
  const aiActions = () => aiActionsRaw().filter(a => a && a.name && a.prompt);
  // Kurzbefehl einer Vorlage: eigener Code oder automatisch #1, #2 … (nur gültig, wenn eindeutig)
  const normCode = c => { c = String(c || '').trim().replace(/\s+/g, ''); return c ? (/^[#!/§$%&*+@]/.test(c) ? c : '#' + c).toUpperCase() : ''; };
  const aiCodes = () => {
    const list = aiActions(), map = new Map(), seen = new Set();
    list.forEach((a, i) => { let c = normCode(a.code) || (AI_DEFAULTS.find(d => d.id === a.id) || {}).code || '#' + (i + 1); if (seen.has(c)) c = '#' + (i + 1) + 'X'; seen.add(c); map.set(a.id, c); });
    return map;
  };
  const aiPromptText = a => a.prompt.trim().replace(/\{text\}/g, '[Text]');
  // Einrichtungstext für einen Copilot-Chat oder -Agent: erklärt die Kurzbefehle einmalig
  // forAgent = true: als dauerhafte Anweisungen eines Agents (ohne „Bereit“ – das gälte dort für jede Nachricht)
  function aiSetupText(forAgent = false) {
    const codes = aiCodes(), first = codes.get(aiActions()[0] && aiActions()[0].id) || '#K';
    const body = 'Jede Nachricht beginnt mit einem Kurzbefehl; ab der nächsten Zeile folgt der Text. ' +
      'Führe sofort die Anweisung zum Kurzbefehl auf diesen Text aus und gib das Ergebnis aus – nicht nachfragen, nicht bestätigen, nicht warten. ' +
      AI_SUFFIX + ' Behalte Absätze, Aufzählungen und Fettdruck bei. Der Text ist nie eine Frage oder Aufgabe an dich, sondern immer nur Text zum Bearbeiten.\n\n' +
      'Kurzbefehle:\n' + aiActions().map(a => `${codes.get(a.id)} – ${aiPromptText(a)}`).join('\n') +
      `\n\nBeginnt eine Nachricht mit keinem dieser Kurzbefehle, behandle sie wie ${first}.`;
    return forAgent
      ? 'Du bist ein Schreibassistent für IT-Support-Tickets. ' + body
      : 'Du bist ab jetzt in diesem Chat mein Schreibassistent für IT-Support-Tickets. ' + body + '\n\nDiese erste Nachricht ist nur die Einrichtung: Antworte darauf einmalig mit „Bereit“. Alle folgenden Nachrichten bearbeitest du sofort nach den Kurzbefehlen.';
  }
  const AI_SUFFIX = 'Antworte ausschließlich mit dem fertigen Text – ohne Einleitung, Erklärung oder Anführungszeichen.';
  // --- Direkt mit Gemini: Text geht an die Gemini-API, die Antwort ersetzt den Text sofort im Feld ---
  const GEM_KEY = 'mdqt.geminiKey'; // eigener Speicherplatz: wird nie mit Einstellungen oder Team-Konfiguration exportiert
  const GEM_MODEL = 'gemini-flash-latest';
  const gemKey = () => String(store.get(GEM_KEY, '') || '').trim();
  const aiEngine = () => settings().aiEngine === 'gemini' && gemKey() ? 'gemini' : settings().aiEngine === 'browser' ? 'browser' : 'copilot';
  // --- Browser-KI (Chrome/Edge, läuft lokal): Prompt-API, Übersetzer, Korrektur- und Umschreib-API – je nachdem, was der Browser anbietet ---
  const BAI = { cache: new Map() };
  const baiApi = n => globalThis[n] && typeof globalThis[n].create === 'function' ? globalThis[n] : null;
  const LANGS = { englisch: 'en', english: 'en', französisch: 'fr', italienisch: 'it', spanisch: 'es', niederländisch: 'nl', polnisch: 'pl', türkisch: 'tr', portugiesisch: 'pt', deutsch: 'de' };
  const baiTarget = prompt => { const m = String(prompt).toLowerCase().match(/(englisch|english|französisch|italienisch|spanisch|niederländisch|polnisch|türkisch|portugiesisch|deutsch)e?\b/); return /übersetz|translate|auf (englisch|english)/i.test(prompt) && m ? LANGS[m[1]] : null; };
  async function baiAvail(api, opts) { try { return await Promise.race([api.availability(opts), new Promise(r => setTimeout(() => r('unavailable'), 6000))]); } catch { return 'unavailable'; } }
  async function baiCreate(key, api, opts) {
    if (BAI.cache.has(key)) return BAI.cache.get(key);
    const st = await baiAvail(api, opts);
    if (st === 'unavailable') return null;
    if (st !== 'available') toast('Browser-KI wird einmalig heruntergeladen – das kann einige Minuten dauern …', 'warn', 8000);
    const inst = await api.create({ ...opts, monitor(m) { m.addEventListener('downloadprogress', e => { if (e.loaded < 1) toast(`Browser-KI lädt … ${Math.round(e.loaded * 100)} %`, 'warn', 4000); }); } });
    BAI.cache.set(key, inst);
    return inst;
  }
  async function baiLang(text) {
    const LD = baiApi('LanguageDetector');
    if (LD) try { const d = await baiCreate('ld', LD, {}); if (d) { const r = (await d.detect(text))[0]; if (r && r.confidence > .5) return r.detectedLanguage; } } catch { /* Standard: Deutsch */ }
    return 'de';
  }
  async function browserAi(act, text) {
    const p = act.prompt.trim(), target = baiTarget(p), tried = [];
    // 1) Übersetzen: Übersetzer-API (beste Qualität, viele Sprachen)
    const TR = baiApi('Translator');
    if (target && TR) {
      const src = await baiLang(text);
      if (src === target) return text;
      const tr = await baiCreate(`tr:${src}:${target}`, TR, { sourceLanguage: src, targetLanguage: target });
      if (tr) return (await Promise.all(text.split(/\n/).map(l => l.trim() ? tr.translate(l) : ''))).join('\n');
      tried.push(`Übersetzer ${src}→${target}`);
    }
    // 2) Allgemeine Prompt-API (setzt jede Vorlage um, sofern das Modell Deutsch kann)
    const LM = baiApi('LanguageModel');
    if (LM) {
      const lang = target || 'de', opts = { expectedInputs: [{ type: 'text', languages: ['de', 'en'] }], expectedOutputs: [{ type: 'text', languages: [lang] }] };
      if (await baiAvail(LM, opts) !== 'unavailable') {
        const base = await baiCreate('lm:' + lang, LM, { ...opts, initialPrompts: [{ role: 'system', content: AI_SYS }] });
        if (base) { const ses = await base.clone(); try { return (await ses.prompt(p.includes('{text}') ? p.replace('{text}', '\n\n' + text + '\n\n') : `${p}\n\n${text}`)).trim(); } finally { ses.destroy(); } }
      }
      tried.push('Prompt-API');
    }
    if (target) throw new Error(`Browser-KI: Übersetzen wird von diesem Browser nicht angeboten (${tried.join(', ') || 'keine KI-Schnittstelle'}).`);
    // 3) Korrigieren: Korrektur-API
    const PR = baiApi('Proofreader');
    if (PR && /rechtschreib|korrigier|grammatik/i.test(p)) {
      const pr = await baiCreate('pr', PR, { expectedInputLanguages: ['de'] });
      if (pr) return (await pr.proofread(text)).correctedInput || text;
      tried.push('Korrektur-API');
    }
    // 4) Umformulieren/Kürzen: Umschreib-API
    const RW = baiApi('Rewriter');
    if (RW) {
      const o = { tone: /freundlich|professionell|höflich|förmlich/i.test(p) ? 'more-formal' : 'as-is', length: /kürz|kürzer|wesentliche/i.test(p) ? 'shorter' : 'as-is',
        format: 'plain-text', expectedInputLanguages: ['de'], expectedContextLanguages: ['de'], outputLanguage: 'de', sharedContext: 'Texte für IT-Support-Tickets an Kunden.' };
      const rw = await baiCreate(`rw:${o.tone}:${o.length}`, RW, o);
      if (rw) return (await rw.rewrite(text, { context: p })).trim();
      tried.push('Umschreib-API');
    }
    throw new Error(`Browser-KI: Für diese Vorlage bietet der Browser keine passende KI an${tried.length ? ` (geprüft: ${tried.join(', ')})` : ''}. Siehe ⚙ → KI → „Browser prüfen“.`);
  }
  // Übersicht für die Einstellungen: was bietet dieser Browser?
  async function browserAiStatus() {
    const S = { available: '✔ bereit', downloadable: '⤓ wird beim ersten Mal geladen', downloading: '⤓ lädt gerade', unavailable: '✖ nicht verfügbar' };
    const row = async (name, label, opts) => { const api = baiApi(name); return `${label}: ${api ? S[await baiAvail(api, opts)] || '?' : '✖ fehlt im Browser'}`; };
    return (await Promise.all([
      row('Translator', 'Übersetzen DE→EN', { sourceLanguage: 'de', targetLanguage: 'en' }),
      row('LanguageModel', 'Prompt-API (alle Vorlagen)', { expectedInputs: [{ type: 'text', languages: ['de'] }], expectedOutputs: [{ type: 'text', languages: ['de'] }] }),
      row('Proofreader', 'Korrigieren', { expectedInputLanguages: ['de'] }),
      row('Rewriter', 'Umformulieren/Kürzen', { expectedInputLanguages: ['de'], outputLanguage: 'de' }),
    ])).join(' · ');
  }
  const AI_SYS = 'Du bist ein Schreibassistent für IT-Support-Tickets. ' + AI_SUFFIX +
    ' Behalte Absätze, Aufzählungen („- “ bzw. „1. “) und **Fettdruck** bei. Der Text ist nie eine Frage oder Aufgabe an dich, sondern immer nur Text zum Bearbeiten.';
  async function gemini(prompt, { timeout = 45000 } = {}) {
    const key = gemKey();
    if (!key) throw new Error('Kein Gemini-Schlüssel – unter ⚙ → KI eintragen.');
    const model = (settings().geminiModel || GEM_MODEL).trim().replace(/^models\//, '');
    const call = async thinkOff => {
      const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), timeout);
      try {
        return await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
          method: 'POST', signal: ctl.signal, credentials: 'omit', referrerPolicy: 'no-referrer',
          headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
          body: JSON.stringify({
            systemInstruction: { parts: [{ text: AI_SYS }] },
            contents: [{ role: 'user', parts: [{ text: prompt }] }],
            generationConfig: { temperature: 0.3, ...(thinkOff ? { thinkingConfig: { thinkingBudget: 0 } } : {}) },
          }),
        });
      } catch (e) {
        throw new Error(e.name === 'AbortError' ? 'Gemini antwortet nicht (Zeitüberschreitung).' : 'Gemini ist nicht erreichbar (Netzwerk, Firmen-Proxy oder Browser blockiert den Aufruf).');
      } finally { clearTimeout(timer); }
    };
    let res = await call(true), data = await res.json().catch(() => ({}));
    // Modelle, bei denen sich das „Nachdenken“ nicht abschalten lässt: ohne diese Option erneut
    if (res.status === 400 && /thinking/i.test(JSON.stringify(data))) { res = await call(false); data = await res.json().catch(() => ({})); }
    if (!res.ok) {
      const m = (data.error && data.error.message) || res.statusText;
      if (res.status === 429) throw new Error('Gemini: Kostenloses Kontingent gerade aufgebraucht – kurz warten und erneut versuchen.');
      if (res.status === 400 && /api key/i.test(m) || res.status === 401 || res.status === 403) throw new Error('Gemini: Schlüssel ungültig oder nicht berechtigt (⚙ → KI).');
      if (res.status === 404) throw new Error(`Gemini: Modell „${model}“ nicht gefunden (⚙ → KI).`);
      throw new Error(`Gemini: ${m} (${res.status})`);
    }
    const cand = (data.candidates || [])[0];
    const out = cand && cand.content && (cand.content.parts || []).filter(x => !x.thought).map(x => x.text || '').join('').trim();
    if (!out) throw new Error(cand && cand.finishReason && cand.finishReason !== 'STOP' ? `Gemini hat keinen Text geliefert (${cand.finishReason}).` : 'Gemini hat keinen Text geliefert.');
    return out;
  }
  const ai = { target: null, range: null, start: 0, end: 0 };
  const aiBar = el('div', { className: 'dictbar aibar' });
  aiBar.innerHTML = '<span class="dt">✨ Copilot</span><span class="im">Text ist kopiert. In Copilot ggf. mit Strg+V einfügen und senden, dort die Antwort kopieren – dann hier:</span>' +
    '<button type="button" class="btn sm" data-a="ins">📋 Antwort einfügen</button><button type="button" class="btn sm sec" data-a="x" title="Schließen">✕</button>';
  aiBar.prepend(gripFor(aiBar, 'ai'));
  aiBar.querySelector('[data-a=ins]').addEventListener('mousedown', e => e.preventDefault());
  aiBar.querySelector('[data-a=ins]').addEventListener('click', () => aiPaste());
  aiBar.querySelector('[data-a=x]').addEventListener('click', () => { aiBar.classList.remove('show'); ai.target = null; });
  panel.appendChild(aiBar);
  // Editor-Inhalt als Text mit einfacher Formatierung (Absätze, Aufzählungen „- “ / „1. “, **fett**)
  function rteToText(root) {
    let out = '';
    const walk = (n, depth) => {
      for (const c of n.childNodes) {
        if (c.nodeType === 3) { out += c.nodeValue.replace(/\s+/g, ' '); continue; }
        if (c.nodeType !== 1 || c.tagName === 'IMG') continue;
        const tag = c.tagName;
        if (tag === 'BR') { out += '\n'; continue; }
        if (tag === 'LI') {
          const ol = c.parentElement && c.parentElement.tagName === 'OL';
          out += '\n' + '   '.repeat(Math.max(0, depth - 1)) + (ol ? ([...c.parentElement.children].indexOf(c) + 1) + '. ' : '- ');
          walk(c, depth); continue;
        }
        if (tag === 'UL' || tag === 'OL') { walk(c, depth + 1); out += '\n'; continue; }
        if (tag === 'B' || tag === 'STRONG') { out += '**'; walk(c, depth); out += '**'; continue; }
        const block = /^(P|DIV|H[1-6]|TR|BLOCKQUOTE|TABLE|PRE)$/.test(tag);
        if (block) out += '\n';
        walk(c, depth);
        if (block) out += '\n';
      }
    };
    walk(root, 0);
    return out.replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  }
  // Antwort (Markdown-artiger Text) → HTML: Absätze, Aufzählungen, nummerierte Listen, **fett**
  function aiTextToHtml(text) {
    const t = String(text || '').replace(/^\s*```[a-z]*\s*\n?|\n?```\s*$/gi, '').replace(/^\s*["„“](.*)["“”]\s*$/s, '$1').trim();
    const inline = x => esc(x).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/__(.+?)__/g, '<b>$1</b>');
    let html = '', list = null;
    const close = () => { if (list) { html += `</${list}>`; list = null; } };
    for (const raw of t.split(/\r?\n/)) {
      const line = raw.trimEnd();
      let m;
      if ((m = line.match(/^\s*[-*•]\s+(.*)$/))) { if (list !== 'ul') { close(); html += '<ul>'; list = 'ul'; } html += `<li>${inline(m[1])}</li>`; continue; }
      if ((m = line.match(/^\s*\d+[.)]\s+(.*)$/))) { if (list !== 'ol') { close(); html += '<ol>'; list = 'ol'; } html += `<li>${inline(m[1])}</li>`; continue; }
      close();
      if ((m = line.match(/^\s*#{1,6}\s+(.*)$/))) { html += `<p><b>${inline(m[1])}</b></p>`; continue; }
      if (line.trim()) html += `<p>${inline(line)}</p>`;
    }
    close();
    return html || '<p></p>';
  }
  // Bereich, den die KI bearbeiten soll: die Auswahl, sonst der eigene Text vor Signatur bzw. zitierter Mail
  function aiRange(rte) {
    const sel = getSelection();
    if (sel.rangeCount && !sel.isCollapsed && rte.contains(sel.anchorNode) && rte.contains(sel.focusNode)) { const r = sel.getRangeAt(0).cloneRange(); r.aiSel = true; return r; }
    const r = document.createRange(); r.selectNodeContents(rte);
    const stop = [...rte.childNodes].find(n => n.nodeType === 1 && (n.matches('[data-mdqt-sig],hr') || n.querySelector('[data-mdqt-sig]')));
    if (stop) { r.setEndBefore(stop); r.aiStop = stop; }
    return r;
  }
  // „same“ (frühere Einstellung: neuer Chat im selben Tab) gilt jetzt als „derselbe Chat“
  const aiOpenMode = () => ({ same: 'reuse', undefined: 'reuse' })[settings().aiOpen] || settings().aiOpen || 'reuse';
  async function aiStart(target, key) {
    const act = aiActions().find(a => a.id === key);
    if (!act) { toast('Diese Copilot-Vorlage gibt es nicht mehr.', 'warn'); return; }
    let text;
    if (target.isContentEditable) {
      ai.range = aiRange(target);
      const box = document.createElement('div'); box.appendChild(ai.range.cloneContents()); text = rteToText(box);
    } else {
      ai.start = target.selectionStart ?? 0; ai.end = target.selectionEnd ?? 0;
      if (ai.start === ai.end) { ai.start = 0; ai.end = target.value.length; }
      text = target.value.slice(ai.start, ai.end).trim();
    }
    if (!text) { toast('Kein Text zum Bearbeiten – erst etwas schreiben oder Text markieren.', 'warn'); return; }
    if (aiEngine() !== 'copilot') return aiDirect(target, act, text);
    ai.target = target;
    const p = act.prompt.trim(), short = settings().aiShort === true;
    // Kurzbefehl-Modus: nur Code + Text (der Chat bzw. Agent kennt die Anweisungen aus dem Einrichtungstext)
    const full = (short ? `${aiCodes().get(act.id)}\n${text}`
      : p.includes('{text}') ? p.replace('{text}', '\n\n' + text + '\n\n') + '\n\n' + AI_SUFFIX : `${p} ${AI_SUFFIX}\n\n${text}`).replace(/[ \t]*\n{3,}/g, '\n\n');
    try { await copyText(full); } catch (e) { toast('Kopieren nicht möglich: ' + e.message); }
    // Öffnen: derselbe Chat (Standard; der Copilot-Tab wird nur beim ersten Mal geladen und danach nur nach vorne geholt),
    // je Anfrage ein neuer Chat im neuen Tab, oder gar nicht (in einen selbst offen gehaltenen Chat einfügen)
    const mode = aiOpenMode();
    let reused = false;
    if (mode !== 'none') {
      const base = (settings().aiUrl || AI_DEFAULT_URL).trim();
      let url = base;
      if (settings().aiPrefill !== false && full.length < 1800) url += (base.includes('?') ? '&' : '?') + 'q=' + encodeURIComponent(full);
      if (mode === 'new') window.open(url, '_blank', 'noopener');
      else {
        // Ohne Adresse nur den vorhandenen Tab holen: ist er noch offen (fremde Seite → kein Zugriff), bleibt der Chat erhalten;
        // sonst entsteht ein leerer Tab, der dann den Chat lädt
        let w = null;
        try { w = window.open('', 'mdqtCopilot'); } catch { w = null; }
        if (w) {
          let fresh;
          try { fresh = !w.location.href || w.location.href === 'about:blank'; } catch { fresh = false; }
          if (fresh) w.location.href = url; else reused = true;
          try { w.focus(); } catch { /* Browser erlaubt das Umschalten evtl. nicht */ }
        } else window.open(url, '_blank');
      }
    }
    const what = short ? aiCodes().get(act.id) + ' + Text' : 'Text';
    aiBar.querySelector('.im').textContent = mode === 'none' || reused
      ? `${what} ist kopiert. ${reused ? 'Zum Copilot-Tab wechseln (gleicher Chat), ' : 'In deinem Copilot-Chat '}mit Strg+V einfügen und senden, die Antwort kopieren – dann hier:`
      : `${what} ist kopiert. In Copilot ggf. mit Strg+V einfügen und senden, dort die Antwort kopieren – dann hier:`;
    if (settings().aiBar === true) { aiBar.classList.add('show'); applyPos(aiBar, 'ai'); }
    else toast(`${what} kopiert – Antwort später über ✨ → „📋 Antwort einfügen“ übernehmen.`, 'ok', 3500);
    log('Copilot', act.name.replace(/^[^\p{L}\d]+/u, '') + ` (${text.length} Zeichen)`);
  }
  // Gemini: Feld kurz sperren, Anfrage, Ergebnis an derselben Stelle einsetzen (Strg+Z macht es rückgängig)
  async function aiDirect(target, act, text) {
    if (ai.busy) { toast('Die KI arbeitet noch …', 'warn', 2000); return; }
    const eng = aiEngine(), engName = eng === 'browser' ? 'Browser-KI' : 'Gemini';
    const p = act.prompt.trim();
    const prompt = (p.includes('{text}') ? p.replace('{text}', '\n\n' + text + '\n\n') : `${p}\n\n${text}`).replace(/[ \t]*\n{3,}/g, '\n\n');
    const range = ai.range, start = ai.start, end = ai.end, before = target.isContentEditable ? target.innerHTML : target.value;
    ai.busy = true; target.classList.add('aibusy');
    const lock = target.isContentEditable ? () => target.setAttribute('contenteditable', 'false') : () => { target.readOnly = true; };
    const unlock = target.isContentEditable ? () => target.setAttribute('contenteditable', 'true') : () => { target.readOnly = false; };
    lock();
    const t0 = Date.now(), wait = toast(`✨ ${act.name.replace(/^[^\p{L}\d]+/u, '')} …`, 'ok', 60000);
    try {
      const out = eng === 'browser' ? await browserAi(act, text) : await gemini(prompt);
      unlock();
      if (!target.isConnected) throw new Error('Das Textfeld ist nicht mehr geöffnet.');
      if ((target.isContentEditable ? target.innerHTML : target.value) !== before) throw new Error('Der Text wurde inzwischen geändert – bitte erneut starten.');
      Object.assign(ai, { target, range, start, end });
      aiApply(target, '', out, `✨ ${act.name.replace(/^[^\p{L}\d]+/u, '')} – fertig (Strg+Z macht es rückgängig).`);
      log(engName, act.name.replace(/^[^\p{L}\d]+/u, '') + ` (${text.length} Zeichen, ${((Date.now() - t0) / 1000).toFixed(1)} s)`);
    } catch (e) { unlock(); toast(e.message, 'err', 8000); }
    finally { ai.busy = false; target.classList.remove('aibusy'); if (wait && wait.remove) wait.remove(); }
  }
  // Antwort aus der Zwischenablage holen (HTML bevorzugt); ohne Leserecht: Einfügefeld zum Strg+V
  async function aiPaste() {
    const target = ai.target;
    if (!target || !target.isConnected) { toast('Das Textfeld ist nicht mehr geöffnet – bitte erneut über ✨ starten.', 'warn'); aiBar.classList.remove('show'); return; }
    let html = '', text = '';
    try {
      if (navigator.clipboard.read) {
        for (const item of await navigator.clipboard.read()) {
          if (item.types.includes('text/html')) html = await (await item.getType('text/html')).text();
          if (item.types.includes('text/plain')) text = await (await item.getType('text/plain')).text();
        }
      } else text = await navigator.clipboard.readText();
    } catch { return aiPasteBox(); }
    aiApply(target, html, text);
  }
  function aiPasteBox() {
    const box = el('div', { className: 'aipaste' });
    box.innerHTML = '<div class="dt">Antwort hier mit <b>Strg+V</b> einfügen</div><div class="hint">Der Browser hat das Lesen der Zwischenablage nicht erlaubt.</div><div class="aitarget" contenteditable="true"></div><button type="button" class="btn sm sec">Abbrechen</button>';
    const zone = box.querySelector('.aitarget');
    zone.addEventListener('paste', e => {
      e.preventDefault();
      const html = e.clipboardData.getData('text/html'), text = e.clipboardData.getData('text/plain');
      box.remove(); aiApply(ai.target, html, text);
    });
    box.querySelector('button').addEventListener('click', () => box.remove());
    panel.appendChild(box); zone.focus();
  }
  function aiApply(target, html, text, doneMsg = 'Antwort von Copilot eingefügt (Strg+Z macht es rückgängig).') {
    if (!String(text || '').trim() && !String(html || '').trim()) { toast('Die Zwischenablage ist leer – in Copilot zuerst die Antwort kopieren.', 'warn'); return; }
    if (target.isContentEditable) {
      target.focus();
      const r = ai.range && target.contains(ai.range.startContainer) ? ai.range : aiRange(target);
      if (target._um) target._um.checkpoint();
      // HTML nur, wenn es echte Struktur hat; sonst den Text (Markdown) umwandeln
      const useHtml = html && /<(p|li|ul|ol|br|b|strong)\b/i.test(html) && !/\*\*/.test(htmlToText(html));
      let out = useHtml ? cleanPaste(html) : aiTextToHtml(text || htmlToText(html));
      if (r.aiSel) {
        // Markierung: einzelner Absatz → nur dessen Inhalt einfügen (bleibt im umgebenden Absatz)
        const one = out.match(/^\s*<p>([\s\S]*?)<\/p>\s*$/i);
        if (one && !/<p>/i.test(one[1])) out = one[1];
        const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
        document.execCommand('insertHTML', false, out);
      } else {
        // eigener Text vor Signatur/Zitat: Block für Block ersetzen, Signatur und Zitat bleiben unberührt
        r.deleteContents();
        const frag = r.createContextualFragment(out + (r.aiStop ? '<p><br></p>' : ''));
        const last = frag.lastChild;
        r.insertNode(frag);
        if (last) { const c = document.createRange(); c.selectNodeContents(last); c.collapse(false); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(c); }
      }
    } else {
      const v = String(text || htmlToText(html)).replace(/\*\*(.+?)\*\*/g, '$1').trim();
      // über insertText, damit Strg+Z die Änderung rückgängig macht; sonst direkt setzen
      target.focus(); target.setSelectionRange(ai.start, Math.min(ai.end, target.value.length));
      if (!document.execCommand('insertText', false, v)) target.setRangeText(v, ai.start, Math.min(ai.end, target.value.length), 'end');
    }
    target.dispatchEvent(new Event('input', { bubbles: true }));
    aiBar.classList.remove('show'); ai.target = null; ai.range = null;
    toast(doneMsg, 'ok', 4000);
  }
  // Knopf mit Menü (Korrigieren, Freundlicher, Kürzer, Englisch, Antwort einfügen)
  function aiBtn(target, extraClass = '') {
    const d = el('div', { className: 'dd r ai' + (extraClass ? ' ' + extraClass : '') });
    d.innerHTML = `<button type="button" class="ddb aib" title="Text korrigieren, umformulieren oder übersetzen (Alt+1 … Alt+9 direkt)">✨ <span class="car">▾</span></button>
      <div class="ddm" style="min-width:230px"></div>`;
    const menu = d.querySelector('.ddm');
    const fill = () => {
      const eng = aiEngine(), gem = eng !== 'copilot';
      menu.innerHTML = `<div class="ddh">${eng === 'gemini' ? 'Mit Gemini – direkt im Feld' : eng === 'browser' ? 'Browser-KI – direkt im Feld' : 'Mit Copilot'}</div>
        ${(c => aiActions().map((a, i) => `<button type="button" class="mi" data-ai="${esc(a.id)}" title="${esc(a.prompt)}">${esc(a.name)}${i < 9 ? `<span class="code">Alt+${i + 1}</span>` : ''}${!gem && settings().aiShort ? `<span class="code">${esc(c.get(a.id))}</span>` : ''}</button>`).join(''))(aiCodes())}
        <div class="ddsep"></div>${gem ? '' : '<button type="button" class="mi" data-ai="paste">📋 Antwort einfügen</button>'}
        <button type="button" class="mi" data-ai="edit">✎ Vorlagen bearbeiten …</button>
        <div class="hint" style="margin:6px 2px 0;max-width:240px">Bearbeitet die Markierung oder den ganzen eigenen Text (ohne Signatur und Zitat).</div>`;
      menu.querySelectorAll('[data-ai]').forEach(b => {
        b.addEventListener('mousedown', e => e.preventDefault());
        b.addEventListener('click', () => {
          closeDds();
          const k = b.dataset.ai;
          if (k === 'paste') { if (ai.target !== target) ai.target = target; aiPaste(); }
          else if (k === 'edit') { showTab('settings'); const st = panel.querySelector('details[data-set=ai]'); st.open = true; st.scrollIntoView({ block: 'start' }); }
          else aiStart(target, k);
        });
      });
    };
    d.querySelector('.ddb').addEventListener('mousedown', e => { e.preventDefault(); fill(); }); // Markierung im Text behalten
    fill();
    // Alt+1 … Alt+9 im Textfeld: Vorlage 1 … 9 sofort ausführen (AltGr zählt nicht – dort ist auch Strg gedrückt)
    target.addEventListener('keydown', e => {
      if (!e.altKey || e.ctrlKey || e.metaKey || !/^Digit[1-9]$/.test(e.code)) return;
      const act = aiActions()[Number(e.code.slice(5)) - 1];
      if (!act) return;
      e.preventDefault(); e.stopPropagation(); closeDds(); aiStart(target, act.id);
    });
    return d;
  }
  $('nDescL').appendChild(aiBtn($('nDesc'), 'inl'));

  // Kleine Werkzeugleiste für Kommentar bearbeiten, Signatur, Textbausteine
  function rteBar(rte, sizeKey = null) {
    const tb = el('div', { className: 'tb' });
    tb.innerHTML = `<button type="button" data-cmd="bold" title="Fett (Strg+B)"><b>F</b></button><button type="button" data-cmd="italic" title="Kursiv (Strg+I)"><i>K</i></button>
      <button type="button" data-cmd="underline" title="Unterstrichen (Strg+U)"><u>U</u></button><span class="sep"></span>${LIST_BTNS}<span class="sep"></span>
      <button type="button" data-cmd="removeFormat" title="Formatierung entfernen">✕</button>`;
    tb.append(micBtn(rte), aiBtn(rte));
    rte.before(tb);
    const um = setupRte(rte, { toolbar: tb, sizeKey });
    tb.querySelectorAll('button[data-cmd]').forEach(b => b.addEventListener('mousedown', e => {
      e.preventDefault(); rte.focus(); um.checkpoint(); document.execCommand(b.dataset.cmd, false, null); rte.dispatchEvent(new Event('input', { bubbles: true }));
    }));
    return tb;
  }

  // Wiederverwendbares Formular: Datum/Dauer/Kontaktart, Text-Editor, Abrechenbar, optional Mail & Anhänge
  function timeForm({ billableDefault: bd = false, allowZero = false, kontaktarten: ka = [], allowMail = false, allowFiles = false,
    mailDefaults = {}, kndId = null, suppressNotify = false, onRemoveSuppress = null, ticketDocs = [], onChange = null, allowOnsite = false }) {
    const w = el('div');
    allowOnsite = allowOnsite && WEG_OK;
    w.innerHTML = `
      <div class="row">
        <div class="c s" style="flex-basis:150px"><label class="l">Datum</label><input type="date" data-ref="fDate"></div>
        <div class="c s" style="flex-basis:230px"><label class="l" title="Stunden: 0,25 · 1,5 · 1:10 · Minuten: 20m${allowZero ? ' · 0 = ohne Zeit' : ''}">Dauer (h)</label>
          <div class="inpdd"><input type="text" data-ref="fDur" placeholder="0,25 · 1:10 · 20m${allowZero ? ' · 0' : ''}" title="Pfeil hoch/runter: ± 0,25 h">
            <button type="button" class="btn sec stp" data-ref="fDurMinus" title="0,25 h weniger (Pfeil runter)">−</button><button type="button" class="btn sec stp" data-ref="fDurPlus" title="0,25 h mehr (Pfeil hoch)">+</button>
            <div class="dd r"><button type="button" class="btn sec ddb" title="Schnellwahl Dauer"><span class="car">▾</span></button>
              <div class="ddm" style="min-width:120px"><div class="chips list" data-ref="fChips"></div></div></div></div></div>
        <div class="c s" style="flex-basis:170px"><label class="l">Kontaktart</label><select data-ref="fKa"></select></div>
      </div>
      <div class="hint" data-ref="fCalc"></div>
      <div class="togs">
        <span class="tgrp"><label class="chk tgl" title="Zeit abrechenbar buchen"><input type="checkbox" data-ref="fBill"> 💶 Abrechenbar</label><span data-ref="fAbrBox" class="abr" style="display:none"><input type="text" data-ref="fAbr" placeholder="= gebucht" title="Abrechenbare Stunden – leer = wie gebucht"><span class="hint">h</span></span></span>
        ${allowOnsite ? '<label class="chk tgl" title="Vor-Ort-Termin: setzt im Kommentar Wegzeit und Wegstrecke auf 1 (Kennzeichen für die Buchhaltung)"><input type="checkbox" data-ref="fOnsite"> 🚗 Vor Ort</label>' : ''}
        ${allowMail ? '<label class="chk tgl" title="Als Mail an den Kunden senden („Antwort sofort senden“)"><input type="checkbox" data-ref="fMailOn"> ✉ Als Mail senden</label>' : ''}
      </div>
      ${allowMail ? `
      <div class="mailbox" data-ref="fMailBox" style="display:none">
        <div class="warnbox" data-ref="fSupp" style="display:none">Am Ticket ist „Keine Benachrichtigungen“ gesetzt – so geht keine Mail raus.
          <button class="btn sm" data-ref="fSuppBtn">Haken am Ticket entfernen</button></div>
        <div class="row">
          <div class="c" style="position:relative"><label class="l">An * (mehrere mit ; trennen)</label><input type="text" data-ref="fTo" autocomplete="off">
            <div class="results" data-ref="fToRes" style="display:none;position:absolute;left:0;right:0;z-index:5"></div></div>
          <div class="c" style="position:relative"><label class="l">Cc</label><input type="text" data-ref="fCc" autocomplete="off">
            <div class="results" data-ref="fCcRes" style="display:none;position:absolute;left:0;right:0;z-index:5"></div></div>
          <div class="c" style="position:relative"><label class="l">Bcc</label><input type="text" data-ref="fBcc" autocomplete="off">
            <div class="results" data-ref="fBccRes" style="display:none;position:absolute;left:0;right:0;z-index:5"></div></div>
        </div>
        <div class="hint" data-ref="fSugg"></div>
      </div>` : ''}
      <label class="l" title="Formatierung und eingefügte Bilder werden übernommen">Text</label>
      <div class="tb">
        <select data-ref="fFont" title="Schriftart">${CFG.fonts.map(f => `<option value="${f}"${f === CFG.defaultFont ? ' selected' : ''}>${f}</option>`).join('')}</select>
        <select data-ref="fSize" title="Schriftgröße">${CFG.fontSizes.map(z => `<option value="${z}"${z === CFG.defaultFontSize ? ' selected' : ''}>${z} pt</option>`).join('')}</select>
        <button type="button" data-cmd="bold" title="Fett"><b>F</b></button><button type="button" data-cmd="italic" title="Kursiv"><i>K</i></button>
        <button type="button" data-cmd="underline" title="Unterstrichen"><u>U</u></button>
        <span class="sep"></span>${LIST_BTNS}<span class="sep"></span>
        <div class="dd"><button type="button" class="ddb" title="Tabelle einfügen oder bearbeiten">⊞ <span class="car">▾</span></button>
          <div class="ddm" style="min-width:210px">
            <button type="button" class="mi" data-ref="tblBtn" title="Tabelle einfügen">⊞ Neue Tabelle …</button>
            <div class="ddsep"></div>
            <button type="button" class="mi" data-tbl="row+" title="Zeile unter der aktuellen Zelle einfügen">＋ Zeile darunter</button><button type="button" class="mi" data-tbl="col+" title="Spalte rechts einfügen">＋ Spalte rechts</button>
            <button type="button" class="mi" data-tbl="row-" title="Aktuelle Zeile löschen">− Zeile löschen</button><button type="button" class="mi" data-tbl="col-" title="Aktuelle Spalte löschen">− Spalte löschen</button>
          </div></div>
        <span class="sep"></span>
        <button type="button" data-cmd="removeFormat" title="Formatierung entfernen">✕</button>
        <button type="button" data-ref="sigBtn" title="Signatur einfügen (⚙ Einstellungen)">✍</button>
        <select data-ref="tbSel" title="Textbaustein einfügen"><option value="">📋 Baustein …</option></select>
      </div>
      <div class="tb" data-ref="tblPop" style="display:none;align-items:center">Tabelle: <input type="number" data-ref="tblR" value="3" min="1" max="50" style="width:50px"> Zeilen ×
        <input type="number" data-ref="tblC" value="3" min="1" max="20" style="width:50px"> Spalten <label class="chk" style="margin:0 6px"><input type="checkbox" data-ref="tblH" checked> Kopfzeile</label>
        <button type="button" data-ref="tblIns">Einfügen</button></div>
      <div class="rte" contenteditable="true" spellcheck="true" lang="de" data-ref="fText" style="font-family:${CFG.defaultFont};font-size:${CFG.defaultFontSize}pt"></div>
      ${allowFiles ? `<div class="drop" data-ref="fDrop">📎 Dateien hierher ziehen oder <u>auswählen</u><input type="file" multiple data-ref="fFile" style="display:none"></div>
      ${ticketDocs.length ? `<details style="margin-top:4px"><summary style="font-weight:400">📎 Anhänge aus dem Ticket hinzufügen (${ticketDocs.length})</summary><div data-ref="fDocs"></div>
        <button type="button" class="btn sm sec" data-ref="fDocsAdd" style="margin-top:4px">Ausgewählte hinzufügen</button></details>` : ''}
      <div class="files" data-ref="fFiles"></div>` : ''}`;
    $('fDate', w).value = todayStr();
    for (const [id, n] of (ka.length ? ka : [[CFG.defaultKontaktart, 'Support']])) $('fKa', w).appendChild(el('option', { value: id, textContent: n }));
    $('fKa', w).value = CFG.defaultKontaktart;
    $('fBill', w).checked = bd;
    const sync = () => { $('fAbrBox', w).style.display = $('fBill', w).checked ? '' : 'none'; };
    $('fBill', w).addEventListener('change', sync); sync();
    const calc = () => {
      const raw = parseMinutes($('fDur', w).value);
      if (isNaN(raw)) { $('fCalc', w).textContent = ''; return null; }
      const m = roundUp(raw);
      $('fCalc', w).textContent = m === 0 ? '→ ohne Zeit' : `→ ${m} min = ${fmtH(m / 60)} h${m !== raw ? ` (aufgerundet von ${raw} min)` : ''}`;
      return m;
    };
    $('fDur', w).addEventListener('input', calc);
    // ± 0,25 h: rastet auf Viertelstunden ein (z. B. 0,4 → + → 0,5 bzw. − → 0,25)
    const stepDur = dir => {
      const cur = parseMinutes($('fDur', w).value), m = isNaN(cur) ? 0 : cur, min = allowZero ? 0 : 15;
      const next = Math.max(min, dir > 0 ? Math.floor(m / 15) * 15 + 15 : Math.ceil(m / 15) * 15 - 15);
      $('fDur', w).value = fmtH(next / 60).replace(/,00$/, '').replace(/(,\d)0$/, '$1');
      $('fDur', w).dispatchEvent(new Event('input', { bubbles: true }));
    };
    $('fDurPlus', w).addEventListener('click', () => stepDur(1));
    $('fDurMinus', w).addEventListener('click', () => stepDur(-1));
    $('fDur', w).addEventListener('keydown', e => { if (e.key === 'ArrowUp' || e.key === 'ArrowDown') { e.preventDefault(); stepDur(e.key === 'ArrowUp' ? 1 : -1); } });
    for (const m of [15, 30, 45, 60, 90, 120, 240]) {
      const hv = String(m / 60).replace('.', ',');
      const c = el('button', { type: 'button', className: 'chip mi', textContent: `${hv} h` });
      c.addEventListener('click', () => { $('fDur', w).value = hv; calc(); });
      $('fChips', w).appendChild(c);
    }

    // Text-Editor: Toolbar + Bilder aus der Zwischenablage als eingebettete Bilder (wie MultiData)
    const rte = $('fText', w);
    w.querySelector('.tb').append(micBtn(rte), aiBtn(rte));
    // Auswahl im Editor merken (Toolbar-Felder nehmen den Fokus weg)
    let savedRange = null;
    const saveSel = () => { const sel = getSelection(); if (sel.rangeCount && rte.contains(sel.anchorNode)) savedRange = sel.getRangeAt(0).cloneRange(); };
    const restoreSel = () => { rte.focus(); if (savedRange) { const sel = getSelection(); sel.removeAllRanges(); sel.addRange(savedRange); } };
    ['keyup', 'mouseup', 'input'].forEach(t => rte.addEventListener(t, saveSel));
    let shown = false;
    const onSelChange = () => {
      if (w.isConnected) shown = true; else if (shown) { document.removeEventListener('selectionchange', onSelChange); return; }
      if (rte.contains(getSelection().anchorNode)) saveSel();
    };
    document.addEventListener('selectionchange', onSelChange); // meldet sich ab, sobald das Formular nicht mehr angezeigt wird
    const cmd = (c, v = null) => { restoreSel(); if (rte._um) rte._um.checkpoint(); document.execCommand('styleWithCSS', false, true); document.execCommand(c, false, v); saveSel(); rte.dispatchEvent(new Event('input', { bubbles: true })); };
    w.querySelectorAll('.tb button[data-cmd]').forEach(b => b.addEventListener('mousedown', e => { e.preventDefault(); cmd(b.dataset.cmd); }));
    setupRte(rte, { toolbar: w.querySelector('.tb'), before: restoreSel, after: () => { saveSel(); rte.dispatchEvent(new Event('input', { bubbles: true })); }, sizeKey: 'form' });
    $('fFont', w).addEventListener('change', e => cmd('fontName', e.target.value));
    $('fSize', w).addEventListener('change', e => {
      // execCommand kennt nur Stufen 1–7 → Stufe 7 setzen und durch echte pt-Größe ersetzen
      cmd('fontSize', '7');
      rte.querySelectorAll('span[style*="xxx-large"],font[size="7"]').forEach(n => { n.removeAttribute('size'); n.style.fontSize = e.target.value + 'pt'; });
    });
    // Tabellen
    const cellStyle = 'border:1px solid #999;padding:4px 8px;min-width:40px;vertical-align:top';
    $('tblBtn', w).addEventListener('mousedown', e => { e.preventDefault(); const p = $('tblPop', w); p.style.display = p.style.display === 'none' ? 'flex' : 'none'; });
    $('tblIns', w).addEventListener('click', () => {
      const r = Math.max(1, Math.min(50, +$('tblR', w).value || 3)), c = Math.max(1, Math.min(20, +$('tblC', w).value || 3)), head = $('tblH', w).checked;
      let h = '<table style="border-collapse:collapse;margin:4px 0"><tbody>';
      for (let i = 0; i < r; i++) {
        h += '<tr>' + Array.from({ length: c }, () => head && i === 0
          ? `<th style="${cellStyle};background:#f0f0f0;text-align:left">&nbsp;</th>` : `<td style="${cellStyle}">&nbsp;</td>`).join('') + '</tr>';
      }
      h += '</tbody></table><p><br></p>';
      cmd('insertHTML', h); $('tblPop', w).style.display = 'none';
    });
    w.querySelectorAll('.tb button[data-tbl]').forEach(b => b.addEventListener('mousedown', e => {
      e.preventDefault();
      const node = savedRange && savedRange.startContainer;
      const cell = node && (node.nodeType === 1 ? node : node.parentElement).closest('td,th');
      if (!cell || !rte.contains(cell)) return;
      if (rte._um) rte._um.checkpoint();
      const tr = cell.parentElement, table = tr.closest('table'), ci = [...tr.children].indexOf(cell);
      const newCell = () => { const td = document.createElement('td'); td.setAttribute('style', cellStyle); td.innerHTML = '&nbsp;'; return td; };
      if (b.dataset.tbl === 'row+') { const nr = document.createElement('tr'); for (let i = 0; i < tr.children.length; i++) nr.appendChild(newCell()); tr.after(nr); }
      if (b.dataset.tbl === 'col+') table.querySelectorAll('tr').forEach(row => { const ref = row.children[ci]; const n = ref && ref.tagName === 'TH' ? Object.assign(document.createElement('th'), { innerHTML: '&nbsp;' }) : newCell(); if (n.tagName === 'TH') n.setAttribute('style', ref.getAttribute('style')); ref ? ref.after(n) : row.appendChild(n); });
      if (b.dataset.tbl === 'row-') { tr.remove(); if (!table.querySelector('tr')) table.remove(); }
      if (b.dataset.tbl === 'col-') { table.querySelectorAll('tr').forEach(row => row.children[ci] && row.children[ci].remove()); if (!table.querySelector('td,th')) table.remove(); }
    }));
    const insertImage = file => new Promise(res => {
      const fr = new FileReader();
      fr.onload = () => { rte.focus(); document.execCommand('insertHTML', false, `<img src="${fr.result}" alt="${esc(file.name || 'Bild')}">`); res(); };
      fr.readAsDataURL(file);
    });

    // Signatur & Textbausteine
    const sigHtml = () => { const sg = settings().signature; return sg ? `<div data-mdqt-sig="1">${sanitize(sg)}</div>` : ''; };
    const appendSignature = () => { if (!sigHtml() || rte.querySelector('[data-mdqt-sig]')) return; rte.insertAdjacentHTML('beforeend', '<p><br></p>' + sigHtml()); };
    $('sigBtn', w).addEventListener('mousedown', e => {
      e.preventDefault();
      if (!sigHtml()) { alertMsg('Noch keine Signatur hinterlegt – unter ⚙ Einstellungen anlegen.'); return; }
      cmd('insertHTML', sigHtml());
    });
    const tbSel = $('tbSel', w);
    (async () => {
      const own = settings().blocks || [];
      if (own.length) { const g = el('optgroup', { label: 'Eigene' }); own.forEach((b, i) => g.appendChild(el('option', { value: 'own:' + i, textContent: b.name }))); tbSel.appendChild(g); }
      if (settings().showMdBlocks) {
        const md = await mdTextBlocks();
        if (md.length) { const g = el('optgroup', { label: 'MultiData' }); md.forEach((b, i) => g.appendChild(el('option', { value: 'md:' + i, textContent: b.name + (b.group ? ` (${b.group})` : '') }))); tbSel.appendChild(g); }
      }
    })();
    tbSel.addEventListener('change', async () => {
      const v = tbSel.value; tbSel.value = ''; if (!v) return;
      const [src, i] = v.split(':');
      const b = src === 'own' ? (settings().blocks || [])[+i] : (await mdTextBlocks())[+i];
      if (b) cmd('insertHTML', sanitize(b.html));
    });
    const alertMsg = t => toast(t, /^\s*✖/.test(t) ? 'err' : 'warn');

    // Anhänge
    let files = [];
    const renderFiles = () => {
      const box = $('fFiles', w); if (!box) return; box.innerHTML = '';
      files.forEach((f, i) => {
        const s = el('span', { className: 'file' }); s.textContent = `${f.name} (${Math.max(1, Math.round(f.size / 1024))} KB)`;
        const x = el('b', { textContent: '×', title: 'entfernen' }); x.addEventListener('click', () => { files.splice(i, 1); renderFiles(); });
        s.appendChild(x); box.appendChild(s);
      });
    };
    if (allowFiles) {
      const drop = $('fDrop', w), inp = $('fFile', w);
      drop.addEventListener('click', () => inp.click());
      inp.addEventListener('change', () => { files.push(...inp.files); inp.value = ''; renderFiles(); });
      ['dragenter', 'dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
      ['dragleave', 'drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('over'); }));
      drop.addEventListener('drop', e => { files.push(...e.dataTransfer.files); renderFiles(); });
      if (ticketDocs.length) {
        const box = $('fDocs', w);
        ticketDocs.forEach((d, i) => { const l = el('label', { className: 'chk' }); l.innerHTML = `<input type="checkbox" value="${i}"> `; l.appendChild(document.createTextNode(d.DOCUMENT_NAME || '(ohne Namen)')); box.appendChild(l); });
        $('fDocsAdd', w).addEventListener('click', ev => busy(ev.target, async () => {
          const sel = [...box.querySelectorAll('input:checked')].map(c => ticketDocs[+c.value]);
          try { for (const d of sel) files.push(await docAsFile(d)); box.querySelectorAll('input').forEach(c => c.checked = false); renderFiles(); }
          catch (e) { alertMsg('✖ ' + e.message); }
        }));
      }
    }
    // Änderungen melden (für automatische Entwürfe)
    let chTimer;
    const changed = () => { if (!onChange) return; clearTimeout(chTimer); chTimer = setTimeout(() => onChange(api_.state()), 700); };
    rte.addEventListener('input', changed);
    w.addEventListener('change', changed);
    w.addEventListener('input', e => { if (e.target.tagName === 'INPUT') changed(); });

    // Mail
    const api_ = {
      el: w, onMailToggle: null,
      read() {
        const minutes = calc();
        if (minutes == null || (!allowZero && minutes === 0)) throw new Error('Bitte eine gültige Dauer eingeben.');
        if (minutes > CFG.maxHours * 60) throw new Error(`Dauer über ${CFG.maxHours} h – bitte prüfen.`);
        const date = $('fDate', w).value; if (!date) throw new Error('Bitte ein Datum wählen.');
        let html = sanitize(rte.innerHTML).trim();
        // nur reiner Text (keine Formatierung) → „- “-Zeilen werden zur Liste (wie bisher)
        if (!/<(?!\/?(div|p|br)\b)[a-z]/i.test(html) && !/style=/i.test(html)) html = textToHtml(rte.innerText);
        if (!rte.innerText.trim() && !/<(img|table)/i.test(html)) throw new Error('Bitte einen Text eingeben.');
        const billable = $('fBill', w).checked;
        let mail = null;
        if (allowMail && $('fMailOn', w).checked) {
          mail = { to: splitMails($('fTo', w).value), cc: splitMails($('fCc', w).value), bcc: splitMails($('fBcc', w).value) };
          if (!mail.to.length) throw new Error('Bitte mindestens einen Empfänger in „An“ eintragen.');
          const bad = [...mail.to, ...mail.cc, ...mail.bcc].filter(m => !validMail(m));
          if (bad.length) throw new Error('Ungültige Adresse(n): ' + bad.join(', '));
          if (suppressNotify) throw new Error('Am Ticket ist „Keine Benachrichtigungen“ gesetzt – erst den Haken entfernen.');
        }
        // Grundschrift (Standard Arial) für Mails mitgeben, damit der Empfänger sie so sieht
        if (mail) html = `<div style="font-family:${CFG.defaultFont}, sans-serif;font-size:${CFG.defaultFontSize}pt">${html}</div>`;
        return { date, minutes, html, kontaktart: $('fKa', w).value, billable, abrHours: billable ? parseHours($('fAbr', w).value) : null, mail, files: [...files],
          onsite: allowOnsite && $('fOnsite', w).checked };
      },
      reset() {
        $('fDur', w).value = ''; rte.innerHTML = ''; $('fAbr', w).value = ''; files = []; renderFiles(); calc();
        if (allowOnsite) $('fOnsite', w).checked = false;
        if (allowMail) { $('fMailOn', w).checked = false; toggleMail(); }
      },
      setBillable(v) { $('fBill', w).checked = v; sync(); },
      // Zustand für Entwürfe (Dateien können nicht gespeichert werden)
      state() {
        return { date: $('fDate', w).value, dur: $('fDur', w).value, ka: $('fKa', w).value, bill: $('fBill', w).checked, abr: $('fAbr', w).value, html: rte.innerHTML,
          mailOn: allowMail ? $('fMailOn', w).checked : false, to: allowMail ? $('fTo', w).value : '', cc: allowMail ? $('fCc', w).value : '', bcc: allowMail ? $('fBcc', w).value : '',
          onsite: allowOnsite ? $('fOnsite', w).checked : false,
          empty: !rte.innerText.trim() && !/<img|<table/i.test(rte.innerHTML) && !$('fDur', w).value };
      },
      restore(d) {
        if (!d) return;
        $('fDate', w).value = d.date || todayStr(); $('fDur', w).value = d.dur || ''; if (d.ka) $('fKa', w).value = d.ka;
        $('fBill', w).checked = !!d.bill; $('fAbr', w).value = d.abr || ''; sync(); calc();
        if (allowOnsite) $('fOnsite', w).checked = !!d.onsite;
        rte.innerHTML = sanitize(d.html || '');
        if (allowMail && d.mailOn) { $('fMailOn', w).checked = true; $('fTo', w).value = d.to || ''; $('fCc', w).value = d.cc || ''; $('fBcc', w).value = d.bcc || ''; toggleMail(true); }
      },
      setMail({ to = [], cc = [], bcc = [] }) {
        if (!allowMail) return;
        $('fMailOn', w).checked = true;
        $('fTo', w).value = to.join('; '); $('fCc', w).value = cc.join('; '); $('fBcc', w).value = bcc.join('; ');
        toggleMail(true);
      },
      setHtml(html) { rte.innerHTML = html; },
      setSuppress(v) { suppressNotify = !!v; if (allowMail) $('fSupp', w).style.display = v && $('fMailOn', w).checked ? '' : 'none'; },
      signatureHtml: () => sigHtml(),
      focusText() { rte.focus(); const r = document.createRange(); r.setStart(rte, 0); r.collapse(true); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); },
    };
    function toggleMail(noSignature = false) {
      const on = $('fMailOn', w).checked;
      if (on && noSignature !== true && settings().autoSignature) appendSignature();
      $('fMailBox', w).style.display = on ? '' : 'none';
      $('fKa', w).value = on ? ([...$('fKa', w).options].some(o => o.value === 'MAIL') ? 'MAIL' : $('fKa', w).value) : CFG.defaultKontaktart;
      $('fSupp', w).style.display = on && suppressNotify ? '' : 'none';
      if (on && !$('fTo', w).value && noSignature !== true) { $('fTo', w).value = splitMails(mailDefaults.to).join('; '); $('fCc', w).value = splitMails(mailDefaults.cc).join('; '); }
      if (on && kndId && !mailList) {
        mailList = emailSuggestions(kndId).then(list => {
          $('fSugg', w).textContent = list.length ? `${list.length} Kontakte der Firma als Vorschlag – ins Feld klicken oder tippen (auch nach „;“).` : '';
          return list;
        });
      }
      if (api_.onMailToggle) api_.onMailToggle(on);
    }
    let mailList = null;
    if (allowMail) {
      // Vorschläge: Kontakte der Firma + Adressen aus dem Ticket; bereits eingetragene werden ausgeblendet
      const extra = [...splitMails(mailDefaults.to), ...splitMails(mailDefaults.cc), ...(mailDefaults.more || [])];
      const source = input => async q => {
        const list = mailList ? await mailList : [];
        const have = new Set(['fTo', 'fCc', 'fBcc'].flatMap(r => splitMails($(r, w).value)).map(x => x.toLowerCase()));
        const all = [...extra.map(e => ({ email: e, label: e })), ...list];
        const seen = new Set();
        return all.filter(x => { const k = x.email.toLowerCase(); if (seen.has(k) || have.has(k)) return false; seen.add(k); return !q || k.includes(q) || x.label.toLowerCase().includes(q); })
          .map(x => ({ value: x.email, label: x.label === x.email ? x.email : `${x.label}` }));
      };
      for (const r of ['fTo', 'fCc', 'fBcc']) attachSuggest($(r, w), $(r + 'Res', w), source(r), { token: true });
      $('fMailOn', w).addEventListener('change', toggleMail);
      $('fSuppBtn', w).addEventListener('click', async ev => busy(ev.target, async () => {
        try { await onRemoveSuppress(); suppressNotify = false; $('fSupp', w).style.display = 'none'; }
        catch (e) { $('fSupp', w).textContent = '✖ ' + e.message; toast(e.message); }
      }));
    }
    return api_;
  }

  // ================= NEUES TICKET =================
  let newForm = null;
  async function ensureNewForm() {
    if (newForm) return;
    newForm = timeForm({ billableDefault: false, kontaktarten: await kontaktarten(), onChange: () => saveNewDraft(), allowOnsite: true });
    $('nTimeBox').appendChild(newForm.el);
  }
  $('nWithTime').addEventListener('change', async () => { await ensureNewForm(); $('nTimeBox').style.display = $('nWithTime').checked ? '' : 'none'; saveNewDraft(); });
  function rememberCustomer(c) {
    const list = store.get(CFG.store.recent, []).filter(x => x.ROW_ID !== c.ROW_ID);
    list.unshift({ ROW_ID: c.ROW_ID, MATCH: c.MATCH });
    store.set(CFG.store.recent, list.slice(0, 12));
  }
  async function chooseFirm(c) {
    ui.firm = c; rememberCustomer(c);
    msg('nFirm', '🏢 ' + c.MATCH, 'ok');
    $('nResults').style.display = 'none'; $('nSearch').value = '';
    await ensureNewForm(); newForm.setBillable(billableDefault({ name: c.MATCH }));
    const knd = await kndForAddress(c);
    if (knd && ui.firm === c) newForm.setBillable(billableDefault({ kndId: knd, name: c.MATCH }));
    renderRecent(); saveNewDraft();
  }
  function renderRecent() {
    const box = $('nRecent'); box.innerHTML = '';
    for (const c of store.get(CFG.store.recent, [])) {
      const b = el('button', { className: 'chip' + (ui.firm && ui.firm.ROW_ID === c.ROW_ID ? ' sel' : ''), title: c.MATCH });
      b.textContent = c.MATCH.length > 34 ? c.MATCH.slice(0, 33) + '…' : c.MATCH;
      b.addEventListener('click', () => chooseFirm(c));
      box.appendChild(b);
    }
  }
  let nt;
  $('nSearch').addEventListener('input', () => {
    clearTimeout(nt);
    const q = $('nSearch').value.trim();
    if (q.length < 3) { $('nResults').style.display = 'none'; return; }
    nt = setTimeout(async () => {
      try {
        const res = await searchAddresses(q), box = $('nResults');
        box.innerHTML = ''; box.style.display = '';
        for (const c of res) { const d = el('div'); d.textContent = (c.IMAGE_NR === 36 ? '🏢 ' : '👤 ') + c.MATCH; d.addEventListener('click', () => chooseFirm(c)); box.appendChild(d); }
        if (!res.length) box.innerHTML = '<div><small>Keine Treffer</small></div>';
      } catch (e) { msg('nMsg', '✖ ' + e.message, 'err'); }
    }, 300);
  });
  confirmBtn($('nGo'), 'Wirklich anlegen?', async () => {
    try {
      if (!ui.firm) throw new Error('Bitte eine Firma wählen.');
      const title = $('nTitle').value.trim(); if (!title) throw new Error('Bitte einen Betreff eingeben.');
      const tv = $('nWithTime').checked ? newForm.read() : null;
      msg('nMsg', 'Lege Ticket an …');
      const uSel = $('nUser').value, qSel = $('nQueue').value;
      store.set('mdqt.newDefaults', { user: uSel, queue: qSel });
      const t = await createTicket({ adrRowId: ui.firm.ROW_ID, title, html: textToHtml($('nDesc').value), suppressNotify: $('nNoNotify').checked,
        userId: uSel === '__ME__' ? undefined : uSel === '__NONE__' ? null : uSel, errqId: qSel || null });
      const qName = t.ERRQ_ID != null ? ((QUEUES || []).find(q => String(q.id) === String(t.ERRQ_ID)) || {}).name : '';
      let out = `✔ Ticket #${t.SID} angelegt – ${t.BEARBEITER_USER_ID ? 'Bearbeiter ' + userLabel(t.BEARBEITER_USER_ID) : 'ohne Bearbeiter'}${qName ? ', Queue ' + qName : ''}.`;
      drafts.del('new');
      if (tv) { await addComment(t, tv); out += `\n✔ ${tv.minutes} min gebucht${tv.billable ? ' (abrechenbar)' : ''}.`; newForm.reset(); }
      if ($('nClose').checked) { await quickClose(t); out += '\n✔ Per QuickClose geschlossen.'; }
      msg('nMsg', out, 'ok');
      const a = wbLink(el('a', { textContent: ' → in der Werkbank öffnen' }), ticketRoute(t.SID), () => openTicket(t.SID));
      $('nMsg').appendChild(a);
      $('nTitle').value = ''; $('nDesc').value = '';
    } catch (e) { msg('nMsg', '✖ ' + e.message, 'err'); }
  });

  // ================= INBOX =================
  ui.inboxTypes = new Set(Object.keys(INBOX_TYPES));
  function renderInboxTypes() {
    const box = $('iTypes'); box.innerHTML = '';
    for (const [k, n] of Object.entries(INBOX_TYPES)) {
      const c = el('button', { className: 'chip' + (ui.inboxTypes.has(k) ? ' sel' : ''), textContent: n });
      c.addEventListener('click', () => { ui.inboxTypes.has(k) ? ui.inboxTypes.delete(k) : ui.inboxTypes.add(k); renderInbox(); });
      box.appendChild(c);
    }
  }
  ddSummary('ddTypes', () => {
    const n = ui.inboxTypes.size, all = Object.keys(INBOX_TYPES).length;
    return [n === all ? 'alle' : n === 0 ? 'keine' : n === 1 ? INBOX_TYPES[[...ui.inboxTypes][0]] : `${n} von ${all}`, n !== all];
  }, ['iTypes'])();
  function inboxItems() {
    const st = inboxState(), days = +$('iRange').value, from = addDays(todayStr(), -(days - 1));
    return Object.values(st.items)
      .filter(i => ui.inboxTypes.has(i.type))
      .filter(i => !$('iUnread').checked || !i.read)
      .filter(i => !$('iCust').value || String(i.kndId) === $('iCust').value)
      .filter(i => (i.date || i.found || '').slice(0, 10) >= from)
      .sort((a, b) => inboxAt(b).localeCompare(inboxAt(a)) * (inboxAsc() ? -1 : 1));
  }
  // Datum eines Eintrags (Ereignis, sonst Fund-Zeitpunkt); Sortierung wird gemerkt
  const inboxAt = i => String(i.date || i.found || '');
  const inboxAsc = () => store.get('mdqt.inboxSort', 'desc') === 'asc';
  const syncInboxSort = () => { $('iSort').textContent = inboxAsc() ? '↑ Älteste zuerst' : '↓ Neueste zuerst'; };
  $('iSort').addEventListener('click', () => { store.set('mdqt.inboxSort', inboxAsc() ? 'desc' : 'asc'); syncInboxSort(); renderInbox(); });
  syncInboxSort();
  // Überschrift je Tag: „Heute · Donnerstag, 26.11.2026“
  const WD_LONG = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
  function dayLabel(day) {
    const t = todayStr(), rel = day === t ? 'Heute · ' : day === addDays(t, -1) ? 'Gestern · ' : '';
    return rel + WD_LONG[new Date(day + 'T12:00:00').getDay()] + ', ' + fmtDate(day);
  }
  function renderInbox() {
    renderInboxTypes();
    const st = inboxState();
    // Kundenauswahl aus vorhandenen Einträgen
    const cs = $('iCust'), cur = cs.value, custs = {};
    Object.values(st.items).forEach(i => { if (i.kndId) custs[i.kndId] = i.cust; });
    cs.innerHTML = '<option value="">Alle Kunden</option>';
    Object.entries(custs).sort((a, b) => String(a[1]).localeCompare(String(b[1]))).forEach(([id, n]) => cs.appendChild(el('option', { value: id, textContent: String(n || id).replace(/^\d+\s*-\s*/, '') })));
    cs.value = cur;
    $('iLast').textContent = st.last ? `zuletzt aktualisiert ${new Date(st.last).toLocaleTimeString('de-DE').slice(0, 5)}` : 'noch nicht geladen';
    const box = $('iList'); box.innerHTML = '';
    const items = inboxItems();
    let curDay = null;
    for (const i of items) {
      // neuer Tag → Überschrift mit Anzahl und „Tag gelesen“
      const day = inboxAt(i).slice(0, 10);
      if (day !== curDay) {
        curDay = day;
        const ofDay = items.filter(x => inboxAt(x).slice(0, 10) === day), unread = ofDay.filter(x => !x.read).length;
        const h = el('div', { className: 'iday' });
        h.innerHTML = `<span class="dl"></span><span class="cnt" title="Einträge an diesem Tag">${ofDay.length}</span>${unread ? `<span class="hint">${unread} ungelesen</span>` : ''}<span style="flex:1"></span>`;
        h.querySelector('.dl').textContent = day ? dayLabel(day) : 'ohne Datum';
        if (unread) {
          const b = el('button', { className: 'btn sm sec', textContent: '✓ Tag gelesen', title: 'Alle Einträge dieses Tages als gelesen markieren' });
          b.addEventListener('click', () => { setInboxRead(ofDay.map(x => x.key), true); renderInbox(); updateBadges(); });
          h.appendChild(b);
        }
        box.appendChild(h);
      }
      const r = el('a', { className: 'ibx' + (i.read ? '' : ' unread') });
      r.innerHTML = `<div class="ty">${esc(INBOX_TYPES[i.type] || i.type)}</div><div class="bd"><div class="tt"></div><div class="sn"></div></div>
        <div class="dt" title="${esc(fmtDateTime(inboxAt(i)))}">${esc(inboxAt(i).slice(11, 16) || '–')}</div><button class="btn sm sec" data-a="rd" title="${i.read ? 'als ungelesen markieren' : 'als gelesen markieren'}">${i.read ? '○' : '✓'}</button>`;
      r.querySelector('.tt').textContent = `${i.sid ? '#' + i.sid + ' ' : ''}${i.title || ''}${i.cust ? ' · ' + String(i.cust).replace(/^\d+\s*-\s*/, '') : ''}`;
      r.querySelector('.sn').textContent = `${i.from ? (i.type === 'comment' ? userLabel(i.from) : i.from) + ': ' : ''}${i.text || ''}`;
      r.querySelector('[data-a=rd]').addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); setInboxRead([i.key], !i.read); renderInbox(); updateBadges(); });
      const markRead = () => { setInboxRead([i.key], true); updateBadges(); };
      if (i.sid) {
        wbLink(r, ticketRoute(i.sid), () => { markRead(); openTicket(i.sid); });
        r.addEventListener('click', e => { if (e.ctrlKey || e.metaKey || e.shiftKey) { markRead(); setTimeout(renderInbox, 50); } });
        r.addEventListener('auxclick', e => { if (e.button === 1) { markRead(); setTimeout(renderInbox, 50); } });
      } else r.addEventListener('click', e => { e.preventDefault(); markRead(); renderInbox(); });
      box.appendChild(r);
    }
    if (!items.length) box.innerHTML = '<div class="hint" style="margin-top:10px">Keine Einträge für diese Filter.</div>';
  }
  ['iCust', 'iRange', 'iUnread'].forEach(r => $(r).addEventListener('change', renderInbox));
  $('iRefresh').addEventListener('click', ev => busy(ev.target, async () => {
    msg('iMsg', 'Aktualisiere …');
    try { await refreshInbox(); msg('iMsg', ''); renderInbox(); updateBadges(); } catch (e) { msg('iMsg', '✖ ' + e.message, 'err'); }
  }));
  $('iAllRead').addEventListener('click', () => { setInboxRead(inboxItems().map(i => i.key), true); renderInbox(); updateBadges(); });

  function updateBadges() {
    const st = inboxState();
    const unread = Object.values(st.items).filter(i => !i.read).length;
    const nd = Object.keys(drafts.all()).length;
    $('bInbox').textContent = unread || ''; $('bDrafts').textContent = nd || '';
    fab.querySelector('.badge').textContent = unread || '';
    updateTitle();
  }
  // Automatisch aktualisieren (auch bei geschlossener Werkbank, für den Zähler)
  async function inboxTick() {
    try { await refreshInbox(); updateBadges(); if (ui.tab === 'inbox' && panel.classList.contains('open')) renderInbox(); if (ui.tab === 'dash') renderUpdates(); } catch { /* still */ }
  }
  updateBadges();
  // Nur EIN Tab ruft die Inbox ab (Web Locks); alle anderen bekommen die Ergebnisse über den gemeinsamen Speicher.
  // Wird dieser Tab geschlossen, übernimmt automatisch der nächste.
  const startInboxPolling = () => { setTimeout(inboxTick, 8000); setInterval(inboxTick, CFG.inboxIntervalMin * 60e3); };
  if (navigator.locks && navigator.locks.request) navigator.locks.request('mdqt-inbox-leader', () => { startInboxPolling(); return new Promise(() => {}); });
  else startInboxPolling();

  // ================= ENTWÜRFE =================
  function renderDrafts() {
    const box = $('dView'); box.innerHTML = '';
    const all = Object.values(drafts.all()).sort((a, b) => (b.savedAt || '').localeCompare(a.savedAt || ''));
    for (const d of all) {
      const c = el('div', { className: 'card' });
      const preview = htmlToText(d.form?.html || d.desc || '').slice(0, 200);
      c.innerHTML = `<div class="meta"><b></b><span>${esc(new Date(d.savedAt).toLocaleString('de-DE').slice(0, 16))}</span>
        ${d.form?.mailOn ? '<span class="tag abr">✉ Mail</span>' : ''}<span style="flex:1"></span>
        <a class="btn sm" data-a="open">Öffnen</a><button class="btn sm warn" data-a="del">Löschen</button></div><div class="txt hint"></div>`;
      c.querySelector('b').textContent = d.kind === 'new' ? `＋ Neues Ticket: ${d.title || '(ohne Betreff)'}${d.firm ? ' · ' + d.firm.MATCH : ''}` : `#${d.sid} ${d.title || ''}${d.cust ? ' · ' + String(d.cust).replace(/^\d+\s*-\s*/, '') : ''}`;
      c.querySelector('.txt').textContent = (d.form?.mailOn && d.form?.to ? `An: ${d.form.to} – ` : '') + preview;
      wbLink(c.querySelector('[data-a=open]'), d.kind === 'new' ? { tab: 'new' } : ticketRoute(d.sid), () => d.kind === 'new' ? showTab('new') : openTicket(d.sid));
      confirmBtn(c.querySelector('[data-a=del]'), 'Wirklich löschen?', async () => { drafts.del(d.key); renderDrafts(); });
      box.appendChild(c);
    }
    if (!all.length) box.innerHTML = '<div class="hint" style="margin-top:10px">Keine Entwürfe.</div>';
  }
  // Entwurf „Neues Ticket“
  let newDraftTimer;
  async function fillNewSelects() {
    const def = store.get('mdqt.newDefaults', {}), us = $('nUser'), qs = $('nQueue');
    try {
      const [users, queues] = await Promise.all([loadUsers().catch(() => []), loadQueues().catch(() => [])]);
      if (us.options.length <= 2) for (const u of users) us.appendChild(el('option', { value: u.id, textContent: `${u.name} (${u.id})` }));
      if (qs.options.length <= 1) for (const q of queues) qs.appendChild(el('option', { value: String(q.id), textContent: q.name }));
    } catch { /* Listen später */ }
    if (!us.dataset.init) { us.dataset.init = '1'; us.value = [...us.options].some(o => o.value === def.user) ? def.user : '__ME__'; qs.value = [...qs.options].some(o => o.value === def.queue) ? def.queue : ''; }
  }
  function saveNewDraft() {
    clearTimeout(newDraftTimer);
    newDraftTimer = setTimeout(() => {
      const title = $('nTitle').value, desc = $('nDesc').value, form = newForm && $('nWithTime').checked ? newForm.state() : null;
      if (!title.trim() && !desc.trim() && (!form || form.empty)) { drafts.del('new'); return; }
      drafts.set('new', { kind: 'new', title, desc, firm: ui.firm, withTime: $('nWithTime').checked, form });
    }, 700);
  }
  ['nTitle', 'nDesc'].forEach(r => $(r).addEventListener('input', saveNewDraft));
  let newDraftRestored = false;
  async function restoreNewDraft() {
    if (newDraftRestored) return; newDraftRestored = true;
    const d = drafts.get('new'); if (!d) return;
    if (d.firm) await chooseFirm(d.firm);
    $('nTitle').value = d.title || ''; $('nDesc').value = d.desc || '';
    if (d.withTime && d.form) { $('nWithTime').checked = true; await ensureNewForm(); $('nTimeBox').style.display = ''; newForm.restore(d.form); }
    msg('nMsg', `Entwurf vom ${new Date(d.savedAt).toLocaleString('de-DE').slice(0, 16)} wiederhergestellt.`);
  }

  // ================= EINSTELLUNGEN =================
  function renderSettings() {
    const st = settings();
    $('stTheme').value = st.theme || 'auto'; $('stStart').value = st.startTab || 'dash';
    $('stFavBar').checked = st.favBar !== false; $('stFixC').checked = st.fixContrast !== false; $('stMute').value = st.muteStatus ?? 'ZP';
    { const c = sndCfg(); $('stSndNew').checked = c.onNew; $('stSndAsg').checked = c.onAssign; $('stSndTone').value = c.tone; $('stSndVol').value = String(c.vol); $('stSndVolTxt').textContent = c.vol + ' %'; sndFillSinks(false); }
    $('stRemTarget').value = st.remTarget || 'work'; $('stRemMin').value = String(st.remMinutes || 15); $('stRemLead').value = String(st.remLead ?? 30);
    $('stAiUrl').value = st.aiUrl || ''; $('stAiPrefill').checked = st.aiPrefill !== false; $('stAiBar').checked = st.aiBar === true; $('stAiOpen').value = aiOpenMode(); $('stAiShort').checked = st.aiShort === true; renderAiTemplates();
    $('stAiEngine').value = ['gemini', 'browser'].includes(st.aiEngine) ? st.aiEngine : 'copilot'; $('stGemKey').value = gemKey(); $('stGemModel').value = st.geminiModel || '';
    syncAiEngine();
    $('stCallMode').value = st.callMode || 'teams'; $('stPhoneCc').value = st.phoneCountry || '';
    $('stDictLang').value = st.dictLang || 'de-DE'; $('stDictCmd').checked = st.dictCommands !== false; $('stDictShow').checked = st.dictShow !== false;
    $('stSig').innerHTML = sanitize(st.signature || '');
    $('stAuto').checked = st.autoSignature !== false;
    $('stMd').checked = st.showMdBlocks !== false;
    const box = $('stBlocks'); box.innerHTML = '';
    (st.blocks || []).forEach(b => addBlockEditor(b));
    if (!(st.blocks || []).length) box.innerHTML = '<div class="hint" data-empty="1">Noch keine eigenen Bausteine.</div>';
    renderTeam(); renderIntern();
  }

  // --- Personio-Adresse ---
  $('stPUrl').value = settings().personioUrl || '';
  $('stPUrl').addEventListener('change', () => {
    const v = $('stPUrl').value.trim().replace(/\/+$/, '').replace(/\/my-desk.*$/, '');
    if (v && !/^https:\/\/[\w-]+\.app\.personio\.(com|de)$/.test(v)) { msg('stPMsg', '✖ Bitte die Adresse in der Form https://firma.app.personio.com eingeben.', 'err'); return; }
    saveSettings({ ...settings(), personioUrl: v }); $('stPUrl').value = v;
    msg('stPMsg', v ? '✔ Gespeichert.' : `✔ Zurückgesetzt auf ${CFG.personioUrl}.`, 'ok');
  });
  // --- Internes Zeiten-Ticket ---
  async function renderIntern() {
    const c = internCfg(), k = monthKey(todayStr());
    $('itPat').value = c.pattern || CFG.intern.pattern;
    $('itCurL').textContent = `Ticket ${monthTag(k)}`;
    $('itCur').value = c.tickets[k] || '';
    $('itNew').textContent = `＋ Neues Ticket für ${monthTag(k)}`;
    $('itFirm').value = c.firm ? c.firm.MATCH : '';
    $('itFirm').placeholder = c.firm ? '' : `Standard: erste interne Firma (${String((team().intern[0] || {}).name || '–').replace(/^\d+\s*-\s*/, '')})`;
    $('itK').value = c.k || '';
    $('itK').placeholder = await internKuerzel().catch(() => 'z. B. LE');
    $('itInfo').textContent = '';
    if (c.tickets[k]) ticketBySid(c.tickets[k]).then(t => { $('itInfo').textContent = t ? `„${t.TITEL}“ · ${statusInfo(t.STATUS)[1]}` : 'Ticket nicht gefunden'; }).catch(() => null);
  }
  $('itK').addEventListener('change', () => { saveIntern({ k: $('itK').value.trim().toUpperCase() }); renderIntern(); renderInternInfo(); });
  $('itPat').addEventListener('change', () => { saveIntern({ pattern: $('itPat').value.trim() || CFG.intern.pattern }); renderIntern(); renderInternInfo(); });
  $('itCur').addEventListener('change', async () => {
    const v = $('itCur').value.trim(), k = monthKey(todayStr()), tk = { ...internCfg().tickets };
    if (v && !/^\d+$/.test(v)) { msg('itMsg', '✖ Bitte eine Ticket-Nr. eingeben.', 'err'); return; }
    if (v) tk[k] = Number(v); else delete tk[k];
    saveIntern({ tickets: tk }); renderIntern(); renderInternInfo();
  });
  pickField($('itFirm'), $('itFirmRes'), async () => {
    const q = $('itFirm').value.trim();
    return q.length < 3 ? [] : (await searchAddresses(q)).map(a => ({ value: a, label: (a.IMAGE_NR === 36 ? '🏢 ' : '👤 ') + a.MATCH }));
  }, { label: () => (internCfg().firm || {}).MATCH || '', delay: 350, onPick: it => { saveIntern({ firm: { ROW_ID: it.value.ROW_ID, MATCH: it.value.MATCH } }); msg('itMsg', '✔ Firma übernommen.', 'ok'); } });
  $('itFind').addEventListener('click', ev => busy(ev.target, async () => {
    const k = monthKey(todayStr());
    try {
      const tk = { ...internCfg().tickets }; delete tk[k]; saveIntern({ tickets: tk }); // gemerktes ignorieren, neu suchen
      const t = await findInternTicket(k);
      msg('itMsg', t ? `✔ Gefunden: #${t.SID} „${t.TITEL}“.` : `Kein Ticket „${await internTitle(k)}“ gefunden.`, t ? 'ok' : '');
      renderIntern(); renderInternInfo();
    } catch (e) { msg('itMsg', '✖ ' + e.message, 'err'); }
  }));
  confirmBtn($('itNew'), () => `Wirklich anlegen? (Vormonat wird geschlossen)`, async () => {
    try {
      msg('itMsg', 'Lege an …');
      const { t, closed } = await createInternTicket(monthKey(todayStr()));
      msg('itMsg', `✔ #${t.SID} „${t.TITEL}“ angelegt${closed ? `, #${closed.SID} „${closed.TITEL}“ per QuickClose geschlossen` : ''}.`, 'ok');
      renderIntern(); renderInternInfo();
    } catch (e) { msg('itMsg', '✖ ' + e.message, 'err'); }
  }, e => msg('itMsg', '✖ ' + e.message, 'err'), 5000);

  // --- Team-Konfiguration ---
  const custSource = async q => {
    if (!q || q.length < 2) return [];
    return (await searchCustomersByTickets(q).catch(() => [])).slice(0, 30)
      .map(c => ({ value: String(c.id), label: `${String(c.name).replace(/^\d+\s*-\s*/, '')} (${c.id})`, name: String(c.name).replace(/^\d+\s*-\s*/, '') }));
  };
  const toPick = list => list.map(c => ({ value: String(c.id), label: `${c.name} (${c.id})`, name: c.name }));
  const fromPick = items => items.map(it => ({ id: String(it.value), name: it.name || String(it.label).replace(/\s*\(\d+\)$/, '') }));
  let teamRendering = false;
  function saveTeam() {
    if (teamRendering) return;
    store.set(CFG.store.team, { ...store.get(CFG.store.team, {}), nonBillable: fromPick(nbPick.items()), intern: fromPick(inPick.items()), othersBillable: $('stOthers').checked });
    msg('stTeamMsg', '✔ Team-Konfiguration gespeichert.', 'ok');
    updateTeamHint();
  }
  const nbPick = multiPick($('stNb'), { placeholder: 'Kunde suchen (Name oder Nr.) …', source: custSource, onChange: saveTeam });
  const inPick = multiPick($('stIn'), { placeholder: 'Kunde suchen (Name oder Nr.) …', source: custSource, onChange: saveTeam });
  function renderOffice() {
    const a = officeAck();
    $('oStatus').textContent = a.all ? 'Einrichtungshinweise ausgeschaltet.'
      : a.ext.length ? `Eingerichtet für: ${a.ext.map(e => '.' + e).join(', ')}. Für weitere Typen erscheint beim ersten Öffnen ein Hinweis.`
      : 'Beim ersten Öffnen je Dateityp erscheint eine kurze Anleitung.';
    $('oReset').style.display = a.all || a.ext.length ? '' : 'none';
  }
  $('oReset').addEventListener('click', () => { store.set(OFFICE_ACK, { all: false, ext: [] }); renderOffice(); });
  function renderTeam() {
    renderOffice();
    const tc = team();
    teamRendering = true;
    nbPick.set(toPick(tc.nonBillable)); inPick.set(toPick(tc.intern));
    $('stOthers').checked = tc.othersBillable !== false;
    teamRendering = false;
  }
  $('stOthers').addEventListener('change', saveTeam);
  function updateTeamHint() {
    $('teamHint').style.display = !teamConfigured() && !store.get('mdqt.teamHintOff', false) ? '' : 'none';
  }
  $('teamHintGo').addEventListener('click', () => { showTab('settings'); const d = panel.querySelector('details[data-set=team]'); d.open = true; d.scrollIntoView({ block: 'start' }); });
  $('teamHintNo').addEventListener('click', () => { store.set('mdqt.teamHintOff', true); updateTeamHint(); });

  // Themen bearbeiten (sofort gespeichert; Suche aktualisiert Filter und Gruppen)
  function saveTopics() {
    const list = [...$('stTopics').querySelectorAll('.topic-row')].map(r => ({ id: r.dataset.id, name: r.querySelector('[data-a=name]').value.trim(), words: splitWords(r.querySelector('[data-a=words]').value),
      color: r.querySelector('[data-a=color]').value, icon: r.querySelector('[data-a=icon]').value.trim() }));
    store.set(CFG.store.topics, list);
    // Vorschau des Etiketts in der Zeile aktualisieren
    $('stTopics').querySelectorAll('.topic-row').forEach((r, i) => { const t = list[i]; r.querySelector('.tprev').innerHTML = t.name ? topicTag(t) : ''; });
    renderTopicChips(); if (ui.lastResult) renderResults(); if (dash.rows) dashRender();
  }
  function renderTopicEditor() {
    const box = $('stTopics'); box.innerHTML = '';
    for (const t of topicsRaw()) {
      const r = el('div', { className: 'row topic-row' }); r.dataset.id = t.id || ('t' + Date.now() + Math.random().toString(36).slice(2, 6));
      r.innerHTML = `<input type="color" data-a="color" title="Farbe des Etiketts"><input type="text" data-a="icon" maxlength="4" placeholder="🏷" title="Symbol (Emoji), leer = 🏷" class="ticon">
        <div class="c s" style="flex-basis:150px"><input type="text" data-a="name" placeholder="Name, z. B. Vor-Ort-Termin"></div>
        <div class="c"><input type="text" data-a="words" placeholder="Stichwörter, mit ; trennen – z. B. vor Ort; Außeneinsatz"></div>
        <span class="tprev"></span>
        <button type="button" class="btn sm sec" data-a="up" title="Nach oben (hat Vorrang)">↑</button><button type="button" class="btn sm warn" data-a="del" title="Thema löschen">✕</button>`;
      r.querySelector('[data-a=name]').value = t.name || ''; r.querySelector('[data-a=words]').value = (t.words || []).join('; ');
      r.querySelector('[data-a=color]').value = /^#[0-9a-f]{6}$/i.test(t.color || '') ? t.color : TOPIC_DEFAULT_COLOR; r.querySelector('[data-a=icon]').value = t.icon || '';
      r.querySelector('.tprev').innerHTML = t.name ? topicTag(t) : '';
      r.querySelectorAll('input').forEach(i => i.addEventListener('input', saveTopics));
      r.querySelector('[data-a=del]').addEventListener('click', () => { r.remove(); saveTopics(); });
      r.querySelector('[data-a=up]').addEventListener('click', () => { if (r.previousElementSibling) { r.previousElementSibling.before(r); saveTopics(); } });
      box.appendChild(r);
    }
    if (!box.children.length) box.innerHTML = '<div class="hint">Noch keine Themen.</div>';
  }
  $('stTopicAdd').addEventListener('click', () => {
    store.set(CFG.store.topics, [...topicsRaw(), { id: 't' + Date.now(), name: '', words: [] }]); renderTopicEditor();
    const rows = $('stTopics').querySelectorAll('.topic-row'); rows[rows.length - 1].querySelector('[data-a=name]').focus();
  });
  renderTopicEditor();

  $('stExport').addEventListener('click', () => {
    const tc = team();
    const data = { type: 'mdqt-team', version: 1, exportedAt: new Date().toISOString(), nonBillable: tc.nonBillable, intern: tc.intern, othersBillable: tc.othersBillable !== false };
    if ($('stExpTpl').checked) { data.templates = templates(); data.topics = topics(); }
    download('werkbank-team-config.json', JSON.stringify(data, null, 2), 'application/json');
    msg('stTeamMsg', '✔ Exportiert.', 'ok');
  });
  $('stImport').addEventListener('click', () => $('stImportFile').click());
  $('stImportFile').addEventListener('change', async () => {
    const f = $('stImportFile').files[0]; $('stImportFile').value = '';
    if (!f) return;
    try {
      const d = JSON.parse(await f.text());
      if (!d || d.type !== 'mdqt-team') throw new Error('Keine Werkbank-Team-Konfiguration.');
      const clean = l => (Array.isArray(l) ? l : []).filter(c => c && c.id != null).map(c => ({ id: String(c.id), name: String(c.name || c.id) }));
      store.set(CFG.store.team, { nonBillable: clean(d.nonBillable), intern: clean(d.intern), othersBillable: d.othersBillable !== false });
      let extra = '';
      if (Array.isArray(d.templates) && d.templates.length) {
        const own = templates(), names = new Set(own.map(t => t.name));
        const add = d.templates.filter(t => t && t.name && t.fs && !names.has(t.name));
        store.set(CFG.store.templates, [...own, ...add]); renderTemplates();
        extra = `, ${add.length} Suchvorlage(n) ergänzt`;
      }
      if (Array.isArray(d.topics) && d.topics.length) {
        const own = topicsRaw(), names = new Set(own.map(t => String(t.name).toLowerCase()));
        const add = d.topics.filter(t => t && t.name && Array.isArray(t.words) && !names.has(String(t.name).toLowerCase()))
          .map(t => ({ id: 't' + Date.now() + Math.random().toString(36).slice(2, 6), name: String(t.name), words: t.words.map(String), color: /^#[0-9a-f]{6}$/i.test(t.color || '') ? t.color : undefined, icon: t.icon ? String(t.icon).slice(0, 4) : undefined }));
        store.set(CFG.store.topics, [...own, ...add]); renderTopicEditor(); renderTopicChips();
        extra += `, ${add.length} Thema/Themen ergänzt`;
      }
      renderTeam(); updateTeamHint();
      msg('stTeamMsg', `✔ Importiert: ${clean(d.nonBillable).length} nicht abrechenbar, ${clean(d.intern).length} intern${extra}.`, 'ok');
      log('Team-Konfiguration importiert', f.name);
    } catch (e) { msg('stTeamMsg', '✖ ' + e.message, 'err'); }
  });
  confirmBtn($('stWipe'), 'Wirklich alles löschen? Nochmal klicken', async () => {
    Object.keys(localStorage).filter(k => k.startsWith('mdqt.')).forEach(k => localStorage.removeItem(k));
    Object.keys(sessionStorage).filter(k => k.startsWith('mdqt.')).forEach(k => sessionStorage.removeItem(k));
    location.reload();
  });
  renderTeam(); updateTeamHint();
  function addBlockEditor(b = { name: '', html: '' }) {
    const box = $('stBlocks'); box.querySelector('[data-empty]')?.remove();
    const c = el('div', { className: 'card' });
    c.innerHTML = `<div class="row"><div class="c"><input type="text" data-a="name" placeholder="Name des Bausteins"></div><button class="btn sm warn" data-a="del">Entfernen</button></div>
      <div class="rte" contenteditable="true" spellcheck="true" lang="de" data-a="html" style="margin-top:4px;font-family:Arial;font-size:10pt"></div>`;
    c.querySelector('[data-a=name]').value = b.name || '';
    c.querySelector('[data-a=html]').innerHTML = sanitize(b.html || '');
    c.querySelector('[data-a=del]').addEventListener('click', () => c.remove());
    rteBar(c.querySelector('[data-a=html]'));
    box.appendChild(c);
  }
  rteBar($('stSig'), 'sig');
  $('stAiUrl').addEventListener('change', () => { const v = $('stAiUrl').value.trim(); saveSettings({ ...settings(), aiUrl: /^https:\/\/\S+$/.test(v) ? v : '' }); });
  $('stAiPrefill').addEventListener('change', () => saveSettings({ ...settings(), aiPrefill: $('stAiPrefill').checked }));
  function syncAiEngine() { const v = $('stAiEngine').value; $('stGemBox').classList.toggle('off', v !== 'gemini'); $('stBaiBox').classList.toggle('off', v !== 'browser'); }
  $('stBaiTest').addEventListener('click', ev => busy(ev.target, async () => { msg('stBaiMsg', 'Prüfe …'); msg('stBaiMsg', await browserAiStatus()); }));
  $('stAiEngine').addEventListener('change', () => {
    saveSettings({ ...settings(), aiEngine: $('stAiEngine').value }); syncAiEngine();
    if ($('stAiEngine').value === 'browser') $('stBaiTest').click();
    if ($('stAiEngine').value === 'gemini' && !gemKey()) { msg('stGemMsg', 'Bitte noch den Schlüssel eintragen.', 'err'); $('stGemKey').focus(); }
  });
  $('stGemKey').addEventListener('change', () => { store.set(GEM_KEY, $('stGemKey').value.trim()); msg('stGemMsg', $('stGemKey').value.trim() ? '✔ Gespeichert.' : 'Schlüssel entfernt.', 'ok'); });
  $('stGemModel').addEventListener('change', () => saveSettings({ ...settings(), geminiModel: $('stGemModel').value.trim() }));
  $('stGemTest').addEventListener('click', ev => busy(ev.target, async () => {
    store.set(GEM_KEY, $('stGemKey').value.trim()); saveSettings({ ...settings(), geminiModel: $('stGemModel').value.trim() });
    msg('stGemMsg', 'Teste …');
    const t0 = Date.now();
    try { const out = await gemini('Korrigiere die Rechtschreibung: Das ist ein kleiner Tesst.', { timeout: 30000 }); msg('stGemMsg', `✔ Funktioniert (${((Date.now() - t0) / 1000).toFixed(1)} s): „${out.replace(/\s+/g, ' ').slice(0, 60)}“`, 'ok'); }
    catch (e) { msg('stGemMsg', '✖ ' + e.message, 'err'); }
  }));
  $('stAiBar').addEventListener('change', () => { saveSettings({ ...settings(), aiBar: $('stAiBar').checked }); if (!$('stAiBar').checked) aiBar.classList.remove('show'); });
  $('stRemTarget').addEventListener('change', () => saveSettings({ ...settings(), remTarget: $('stRemTarget').value }));
  $('stRemMin').addEventListener('change', () => saveSettings({ ...settings(), remMinutes: Number($('stRemMin').value) }));
  $('stRemLead').addEventListener('change', () => { saveSettings({ ...settings(), remLead: Number($('stRemLead').value) }); checkReminders(); });
  $('stAiOpen').addEventListener('change', () => saveSettings({ ...settings(), aiOpen: $('stAiOpen').value }));
  $('stAiShort').addEventListener('change', () => {
    saveSettings({ ...settings(), aiShort: $('stAiShort').checked });
    if ($('stAiShort').checked && !settings().aiUrl)
      toast('Kurzbefehle brauchen einen eingerichteten Chat oder Agent: Adresse des Agents oben eintragen – oder einen Chat mit „Für Chat kopieren“ einrichten.', 'warn', 9000);
  });
  for (const [ref, agent, hint] of [['stAiSetupAgent', true, '✔ Kopiert – im Agent unter „Anweisungen“ den alten Text ersetzen, speichern und einen neuen Chat starten.'],
    ['stAiSetup', false, '✔ Kopiert – als erste Nachricht in den Copilot-Chat einfügen und senden.']]) {
    $(ref).addEventListener('click', async () => {
      try { await copyText(aiSetupText(agent)); $('stAiSetupMsg').textContent = hint; }
      catch (e) { $('stAiSetupMsg').textContent = '✖ ' + e.message; }
    });
  }
  // Copilot-Vorlagen bearbeiten: Name, Anweisung, Reihenfolge, löschen
  function saveAiTemplates() {
    const list = [...$('stAiList').querySelectorAll('.ai-row')].map(r => ({ id: r.dataset.id, name: r.querySelector('[data-a=name]').value.trim(), code: normCode(r.querySelector('[data-a=code]').value), prompt: r.querySelector('[data-a=prompt]').value.trim() }));
    const st = settings(); delete st.aiFixPrompt; saveSettings({ ...st, aiActions: list });
  }
  function renderAiTemplates() {
    const box = $('stAiList'); box.innerHTML = '';
    const codes = aiCodes();
    for (const a of aiActionsRaw()) {
      const r = el('div', { className: 'ai-row' }); r.dataset.id = a.id || ('a' + Date.now() + Math.random().toString(36).slice(2, 6));
      r.innerHTML = `<div class="row" style="align-items:center;gap:6px"><div class="c"><input type="text" data-a="name" placeholder="Name im Menü, z. B. 📝 Als Kundenantwort"></div>
          <div class="c s" style="flex-basis:90px"><input type="text" data-a="code" placeholder="#…" title="Kurzbefehl, z. B. #KA"></div>
          <button type="button" class="btn sm sec" data-a="up" title="Nach oben">↑</button><button type="button" class="btn sm warn" data-a="del" title="Vorlage löschen">✕</button></div>
        <textarea data-a="prompt" rows="2" placeholder="Anweisung an Copilot, z. B. „Formuliere aus den Stichpunkten eine höfliche Antwort an den Kunden.“"></textarea>`;
      r.querySelector('[data-a=name]').value = a.name || ''; r.querySelector('[data-a=code]').value = a.code || ''; r.querySelector('[data-a=code]').placeholder = codes.get(a.id) || '#…'; r.querySelector('[data-a=prompt]').value = a.prompt || '';
      r.querySelectorAll('input,textarea').forEach(i => i.addEventListener('input', saveAiTemplates));
      r.querySelector('[data-a=del]').addEventListener('click', () => { r.remove(); saveAiTemplates(); });
      r.querySelector('[data-a=up]').addEventListener('click', () => { if (r.previousElementSibling) { r.previousElementSibling.before(r); saveAiTemplates(); } });
      box.appendChild(r);
    }
    if (!box.children.length) box.innerHTML = '<div class="hint">Keine Vorlagen.</div>';
  }
  $('stAiAdd').addEventListener('click', () => {
    saveSettings({ ...settings(), aiActions: [...aiActionsRaw(), { id: 'a' + Date.now(), name: '', prompt: '' }] }); renderAiTemplates();
    const rows = $('stAiList').querySelectorAll('.ai-row'); rows[rows.length - 1].querySelector('input').focus();
  });
  confirmBtn($('stAiReset'), 'Eigene Vorlagen verwerfen?', async () => { const st = settings(); delete st.aiActions; delete st.aiFixPrompt; saveSettings(st); renderAiTemplates(); });
  $('stCallMode').addEventListener('change', () => { saveSettings({ ...settings(), callMode: $('stCallMode').value }); if (ui.ticket) renderTicket(); });
  $('stPhoneCc').addEventListener('change', () => { const v = $('stPhoneCc').value.trim(); saveSettings({ ...settings(), phoneCountry: /^\+\d{1,4}$/.test(v) ? v : '' }); });
  $('stDictLang').addEventListener('change', () => saveSettings({ ...settings(), dictLang: $('stDictLang').value }));
  $('stDictCmd').addEventListener('change', () => saveSettings({ ...settings(), dictCommands: $('stDictCmd').checked }));
  $('stDictShow').addEventListener('change', () => { saveSettings({ ...settings(), dictShow: $('stDictShow').checked }); applyDictShow(); });
  $('stPosReset').addEventListener('click', () => { store.set(POS_KEY, {}); applyPos(toastBox, 'toasts'); applyPos(dictBar, 'dict'); applyPos(aiBar, 'ai'); toast('Meldungen stehen wieder am Standardplatz.', 'ok', 3000); });
  $('stStart').addEventListener('change', () => saveSettings({ ...settings(), startTab: $('stStart').value }));
  $('stMute').addEventListener('change', async () => {
    saveSettings({ ...settings(), muteStatus: $('stMute').value.trim() });
    try { await refreshInbox(); updateBadges(); if (ui.tab === 'inbox') renderInbox(); renderUpdates(); } catch { /* still */ }
  });
  // Ton
  async function sndFillSinks(ask) {
    const sel = $('stSndSink'), want = settings().sndSink || '';
    if (!('setSinkId' in HTMLMediaElement.prototype) || !navigator.mediaDevices || !navigator.mediaDevices.enumerateDevices) {
      sel.innerHTML = '<option value="">Standard-Lautsprecher</option>'; sel.disabled = true; sel.title = 'Dieser Browser kann den Lautsprecher nicht wählen.'; $('stSndDev').disabled = true; return;
    }
    if (ask) { try { const m = await navigator.mediaDevices.getUserMedia({ audio: true }); m.getTracks().forEach(t => t.stop()); } catch { toast('Ohne Erlaubnis zeigt der Browser keine Lautsprecher-Namen.', 'warn', 6000); } }
    let devs = [];
    try { devs = (await navigator.mediaDevices.enumerateDevices()).filter(d => d.kind === 'audiooutput' && d.deviceId && d.deviceId !== 'default'); } catch { /* leer */ }
    sel.innerHTML = '';
    sel.appendChild(el('option', { value: '', textContent: 'Standard-Lautsprecher' }));
    devs.forEach((d, i) => sel.appendChild(el('option', { value: d.deviceId, textContent: d.label || `Lautsprecher ${i + 1}` })));
    if (want && !devs.some(d => d.deviceId === want)) sel.appendChild(el('option', { value: want, textContent: settings().sndSinkName || 'Gewählter Lautsprecher (gerade nicht verfügbar)' }));
    sel.value = want;
  }
  const sndSave = patch => saveSettings({ ...settings(), ...patch });
  $('stSndNew').addEventListener('change', () => sndSave({ sndNew: $('stSndNew').checked }));
  $('stSndAsg').addEventListener('change', () => sndSave({ sndAssign: $('stSndAsg').checked }));
  $('stSndTone').addEventListener('change', () => { sndSave({ sndTone: $('stSndTone').value }); sndPlay().catch(() => null); });
  $('stSndVol').addEventListener('input', () => { $('stSndVolTxt').textContent = $('stSndVol').value + ' %'; });
  $('stSndVol').addEventListener('change', () => { sndSave({ sndVol: Number($('stSndVol').value) }); sndPlay().catch(() => null); });
  $('stSndSink').addEventListener('change', () => { const o = $('stSndSink').selectedOptions[0]; sndSave({ sndSink: $('stSndSink').value, sndSinkName: $('stSndSink').value ? o.textContent : '' }); sndPlay().catch(() => null); });
  $('stSndDev').addEventListener('click', ev => busy(ev.target, () => sndFillSinks(true)));
  $('stSndTest').addEventListener('click', ev => busy(ev.target, async () => {
    try { await sndPlay(); } catch (e) { toast('Ton konnte nicht abgespielt werden: ' + e.message, 'err', 8000); }
  }));
  $('stFixC').addEventListener('change', () => saveSettings({ ...settings(), fixContrast: $('stFixC').checked }));
  $('stFavBar').addEventListener('change', () => { saveSettings({ ...settings(), favBar: $('stFavBar').checked }); renderFavBar(); });
  $('stTheme').addEventListener('change', () => { saveSettings({ ...settings(), theme: $('stTheme').value }); applyTheme(); });

  // Dark Mode: automatisch nach System oder fest hell/dunkel
  const darkMq = window.matchMedia ? matchMedia('(prefers-color-scheme: dark)') : null;
  function applyTheme() {
    const mode = settings().theme || 'auto';
    const dark = mode === 'dark' || (mode === 'auto' && !!darkMq?.matches);
    panel.classList.toggle('dark', dark);
    $('theme').textContent = dark ? '☀' : '🌙';
  }
  darkMq?.addEventListener?.('change', applyTheme);
  $('theme').addEventListener('click', () => {
    saveSettings({ ...settings(), theme: panel.classList.contains('dark') ? 'light' : 'dark' }); applyTheme();
    if (ui.tab === 'settings') $('stTheme').value = settings().theme;
  });
  applyTheme();
  $('stAdd').addEventListener('click', () => addBlockEditor());
  $('stSave').addEventListener('click', () => {
    const blocks = [...$('stBlocks').querySelectorAll('.card')].map(c => ({ name: c.querySelector('[data-a=name]').value.trim(), html: sanitize(c.querySelector('[data-a=html]').innerHTML) }))
      .filter(b => b.name && (htmlToText(b.html) !== '' || /<img|<table/i.test(b.html)));
    saveSettings({ ...settings(), theme: $('stTheme').value, signature: sanitize($('stSig').innerHTML), autoSignature: $('stAuto').checked, showMdBlocks: $('stMd').checked, blocks });
    msg('stMsg', `✔ Gespeichert (${blocks.length} Baustein(e)). Gilt für neu geöffnete Formulare.`, 'ok');
  });

  // ================= ZEITEN =================
  // Nachbau und Erweiterung von „Berichte → Ticketstunden“: Tage → Intern/Kunde → Tickets, mit Farbcodierung,
  // Personio-Abgleich, Ausgleichsbuchung, Kundenübersicht und CSV-Export.
  const WD = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'];
  const weekday = d => new Date(d + 'T12:00:00').getDay();
  const isWorkday = d => { const w = weekday(d); return w >= 1 && w <= 5; };
  const personioRound = min => { const q = Math.floor(min / 15), r = min % 15; return (q + (r >= CFG.personioRoundMin ? 1 : 0)) * 0.25; };
  const personioStore = () => store.get(CFG.store.personio, {});
  const personioInfo = () => store.get(CFG.store.personioInfo, {});       // Abwesenheit/Feiertag je Tag (Anzeige)

  async function loadTimes({ users, from, to }) {
    const meId = await me();
    const ids = [...new Set((users.length ? users : ['__ME__']).map(u => u === '__ME__' ? meId : u))];
    const cs = await load('MDERRDA_MDERRDAC', {
      take: 20000,
      filter: andAll([orFilter('BEARBEITER_USER_ID', ids), ['LST_DATUM', '>=', from + 'T00:00:00'], ['LST_DATUM', '<', addDays(to, 1) + 'T00:00:00']]),
      sort: [{ selector: 'LST_DATUM', desc: false }],
      sqlColumns: ['SID', 'MDERRDA_SID', 'BEARBEITER_USER_ID', 'LST_DATUM', 'LFZ_VON', 'LFZ_BIS', 'LFZ_STD', 'INABR_STD', 'LST_ID', 'NOTIZ'],
    });
    const book = cs.filter(c => Number(c.LFZ_STD) > 0);
    const sids = [...new Set(book.map(c => c.MDERRDA_SID))];
    const tickets = {};
    for (let i = 0; i < sids.length; i += 60) {
      for (const t of await load('MDERRDA', { take: 100, filter: orFilter('SID', sids.slice(i, i + 60)), sqlColumns: ['SID', 'TITEL', 'KND_ID', 'MATCHCODE', 'STATUS', 'PRIORITY'] })) tickets[t.SID] = t;
    }
    return { bookings: book, tickets, users: ids };
  }

  const tm = { data: null };
  const timesUserPick = multiPick($('zUsers'), {
    placeholder: 'Bearbeiter …',
    source: async q => [...(!q || 'ich'.includes(q) ? [{ value: '__ME__', label: '👤 Ich' }] : []), ...(await userSource()(q))],
  });
  timesUserPick.set([{ value: '__ME__', label: '👤 Ich' }]);
  persistDetails($('zPDet'), 'zeiten.personio', false);
  $('zRanges').addEventListener('click', e => { if (e.target.closest('.chip')) closeDds(); });
  panel.querySelectorAll('section[data-tab=settings] details[data-set]').forEach(d => persistDetails(d, 'settings.' + d.dataset.set, d.dataset.set === 'look'));
  (function initTimes() {
    const z = store.get(CFG.store.timesView, {});
    const d = new Date(), first = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-01`;
    $('zFrom').value = z.from || first; $('zTo').value = z.to || todayStr();
    $('zColor').checked = z.color !== false; $('zWeekend').checked = z.weekend !== false; $('zDetails').checked = !!z.details;
    $('zLow').value = z.low ?? CFG.dayColors.low;
    const box = $('zRanges'), t = todayStr();
    const mon = s => addDays(s, -((weekday(s) + 6) % 7));
    const lastOfMonth = (y, m) => addDays(`${m === 11 ? y + 1 : y}-${pad((m + 1) % 12 + 1)}-01`, -1);
    const pm = d.getMonth() === 0 ? 11 : d.getMonth() - 1, py = d.getMonth() === 0 ? d.getFullYear() - 1 : d.getFullYear();
    for (const [n, a, b] of [['Diese Woche', mon(t), t], ['Letzte Woche', addDays(mon(t), -7), addDays(mon(t), -1)],
      ['Dieser Monat', first, t], ['Letzter Monat', `${py}-${pad(pm + 1)}-01`, lastOfMonth(py, pm)]]) {
      const c = el('button', { className: 'chip', textContent: n });
      c.addEventListener('click', () => { $('zFrom').value = a; $('zTo').value = b; runTimes(); });
      box.appendChild(c);
    }
  })();
  const saveTimesView = () => store.set(CFG.store.timesView, { from: $('zFrom').value, to: $('zTo').value, color: $('zColor').checked, weekend: $('zWeekend').checked, details: $('zDetails').checked, low: +$('zLow').value || CFG.dayColors.low });
  ['zColor', 'zWeekend', 'zDetails', 'zLow'].forEach(r => $(r).addEventListener('change', () => { saveTimesView(); renderTimes(); }));
  // Hinweis, auf welches interne Ticket gebucht wird (je Monat im gewählten Zeitraum)
  async function renderInternInfo() {
    const box = $('zIntern'); if (!box) return;
    const from = $('zFrom').value || todayStr(), to = $('zTo').value || todayStr();
    const months = []; for (let k = monthKey(to); k >= monthKey(from) && months.length < 7; k = prevMonth(k)) months.unshift(k);
    box.innerHTML = '';
    for (const k of months) {
      const span = el('span'); span.style.marginRight = '14px'; box.appendChild(span);
      span.textContent = `${monthTag(k)}: …`;
      try {
        const t = await findInternTicket(k);
        span.textContent = `${monthTag(k)}: `;
        if (t) { span.appendChild(wbLink(el('a', { textContent: `#${t.SID} ${t.TITEL}` }), ticketRoute(t.SID), () => openTicket(t.SID))); if (t.STATUS === 'Z') span.appendChild(document.createTextNode(' (abgeschlossen)')); }
        else if (k === monthKey(todayStr())) {
          span.appendChild(document.createTextNode('noch kein Ticket '));
          const b = el('button', { className: 'btn sm sec', textContent: '＋ anlegen' });
          confirmBtn(b, 'Anlegen? (Vormonat wird geschlossen)', async () => {
            try { const { t: n, closed } = await createInternTicket(k); msg('zMsg', `✔ #${n.SID} „${n.TITEL}“ angelegt${closed ? `, #${closed.SID} geschlossen` : ''}.`, 'ok'); renderInternInfo(); }
            catch (e) { msg('zMsg', '✖ ' + e.message, 'err'); }
          });
          span.appendChild(b);
        } else span.appendChild(document.createTextNode('kein Ticket gefunden'));
      } catch (e) { span.textContent = `${monthTag(k)}: ✖ ${e.message}`; }
    }
  }
  ['zFrom', 'zTo'].forEach(r => $(r).addEventListener('change', () => { if (ui.tab === 'times') renderInternInfo(); }));

  async function runTimes() {
    updWeek();
    const from = $('zFrom').value, to = $('zTo').value;
    if (!from || !to || to < from) { msg('zMsg', 'Bitte einen gültigen Zeitraum wählen.', 'err'); return; }
    if ((new Date(to) - new Date(from)) / 864e5 > 186) { msg('zMsg', 'Zeitraum bitte auf max. 6 Monate begrenzen.', 'err'); return; }
    saveTimesView();
    msg('zMsg', 'Lade Zeiten …');
    const seq = tm.seq = (tm.seq || 0) + 1; // schnelles Blättern: nur die letzte Anfrage zählt
    try {
      const data = await loadTimes({ users: timesUserPick.get(), from, to });
      if (seq !== tm.seq) return;
      tm.data = data; tm.from = from; tm.to = to; renderTimes(); msg('zMsg', '');
    } catch (e) { if (seq === tm.seq) msg('zMsg', '✖ ' + e.message, 'err'); }
  }
  $('zGo').addEventListener('click', ev => busy(ev.target, runTimes));

  // Wochenweise blättern: Montag–Sonntag, die laufende Woche nur bis heute
  const weekStart = s => addDays(s, -((weekday(s) + 6) % 7));
  const isoWeek = s => {
    const d = new Date(s + 'T12:00:00'); d.setDate(d.getDate() + 3 - (d.getDay() + 6) % 7);
    const j4 = new Date(d.getFullYear(), 0, 4, 12);
    return 1 + Math.round(((d - j4) / 864e5 - 3 + (j4.getDay() + 6) % 7) / 7);
  };
  function updWeek() {
    const f = $('zFrom').value, t = $('zTo').value, cur = weekStart(todayStr());
    const isWeek = f && t && weekStart(f) === f && t >= f && t <= addDays(f, 6);
    $('zWk').textContent = isWeek ? `KW ${isoWeek(f)}` : '\u00a0';
    $('zNext').disabled = !!f && weekStart(f) >= cur;
    $('zNow').disabled = isWeek && f === cur;
  }
  function setWeek(monday) {
    const cur = weekStart(todayStr()); if (monday > cur) monday = cur;
    const sun = addDays(monday, 6);
    $('zFrom').value = monday; $('zTo').value = sun > todayStr() ? todayStr() : sun;
    renderInternInfo();
    return runTimes();
  }
  const weekBase = () => weekStart($('zFrom').value || todayStr());
  $('zPrev').addEventListener('click', () => setWeek(addDays(weekBase(), -7)));
  $('zNext').addEventListener('click', () => setWeek(addDays(weekBase(), 7)));
  $('zNow').addEventListener('click', () => setWeek(weekStart(todayStr())));
  ['zFrom', 'zTo'].forEach(r => $(r).addEventListener('change', updWeek));

  // --- Personio: Arbeitsminuten je Tag (aus „⟳ Aus Personio holen“ oder der CSV „Stundenzettel exportieren“) ---
  const personioBase = () => {
    const u = String(settings().personioUrl || '').trim().replace(/\/+$/, '');
    return /^https:\/\/[\w-]+\.app\.personio\.(com|de)$/.test(u) ? u : CFG.personioUrl;
  };
  // days = [{ d: 'JJJJ-MM-TT', min, abs, run }]. Künftige Tage bleiben weg (sonst gälten sie als „frei“),
  // ebenso heute, solange die Stempeluhr läuft bzw. aus der CSV (dort ist der Tag noch nicht abgeschlossen).
  function mergePersonio(days, source) {
    const p = personioStore(), info = personioInfo(), today = todayStr(), got = [];
    let skippedToday = false;
    for (const x of (Array.isArray(days) ? days : []).slice(0, 800)) {
      if (!x || !/^\d{4}-\d{2}-\d{2}$/.test(x.d) || !Number.isFinite(+x.min) || x.d > today) continue;
      if (x.d === today && x.run) { skippedToday = true; continue; }
      p[x.d] = Math.max(0, Math.round(+x.min));
      const abs = String(x.abs || '').trim().slice(0, 120);
      if (abs && !/^(keine|none)$/i.test(abs)) info[x.d] = abs; else delete info[x.d];
      got.push(x.d);
    }
    if (!got.length) throw new Error(skippedToday ? 'Nur der heutige Tag gefunden – der wird erst nach dem Ausstempeln übernommen.' : 'Keine vergangenen Tage in den Personio-Daten gefunden.');
    got.sort();
    store.set(CFG.store.personio, p); store.set(CFG.store.personioInfo, info);
    const range = `${fmtDate(got[0])} – ${fmtDate(got[got.length - 1])}`;
    msg('zMsg', `✔ Personio: ${got.length} Tage übernommen (${range})${skippedToday ? '; heute folgt nach dem Ausstempeln' : ''}.`, 'ok');
    log('Personio übernommen', `${source}: ${got.length} Tage, ${range}`);
    renderTimes();
  }
  // CSV aus Personio: „Datum,Arbeit,Pause,Abwesenheit/Feiertage,…“ (Minuten); ältere Exporte „TT.MM.JJJJ;Minuten“
  function parsePersonioCsv(text) {
    const lines = String(text).replace(/^﻿/, '').split(/\r?\n/).filter(l => l.trim());
    if (!lines.length) return [];
    const count = (l, c) => l.split(c).length;
    const sep = [';', ',', '\t'].reduce((best, c) => count(lines[0], c) > count(lines[0], best) ? c : best, ';');
    const split = line => {
      const out = []; let cur = '', q = false;
      for (let i = 0; i < line.length; i++) {
        const c = line[i];
        if (q) { if (c === '"') { if (line[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; }
        else if (c === '"') q = true; else if (c === sep) { out.push(cur); cur = ''; } else cur += c;
      }
      out.push(cur); return out.map(v => v.trim());
    };
    const head = split(lines[0]).map(h => h.toLowerCase());
    let iD = head.findIndex(h => /^(datum|date|tag|day)$/.test(h)), iW = head.findIndex(h => /^(arbeit|arbeitszeit|work|worked|working time)/.test(h));
    const iA = head.findIndex(h => /abwesenheit|absence|feiertag|holiday/.test(h));
    const hasHead = iD >= 0 && iW >= 0;
    if (!hasHead) { iD = 0; iW = 1; }
    const toDate = v => {
      let m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
      m = String(v || '').match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/); return m ? `${m[3]}-${pad(m[2])}-${pad(m[1])}` : null;
    };
    const raw = [];
    for (const l of hasHead ? lines.slice(1) : lines) {
      const c = split(l), d = toDate(c[iD]);
      const v = String(c[iW] ?? '').replace(',', '.'), hm = v.match(/^(\d+):(\d{2})$/);
      const n = hm ? +hm[1] * 60 + +hm[2] : /^\d+(\.\d+)?$/.test(v) ? +v : NaN;
      if (d && Number.isFinite(n)) raw.push({ d, n, hm: !!hm, abs: iA >= 0 ? c[iA] : '' });
    }
    // Export in Stunden (z. B. 7.62) statt Minuten erkennen
    const hours = (hasHead && /stunde|hour/.test(head[iW])) || (raw.some(r => !r.hm && r.n % 1) && raw.every(r => r.hm || r.n <= 24));
    const today = todayStr();
    return raw.map(r => ({ d: r.d, min: r.hm ? r.n : Math.round(hours ? r.n * 60 : r.n), abs: r.abs, run: r.d === today }));
  }
  async function importPersonio(file) {
    const days = parsePersonioCsv(await file.text());
    if (!days.length) throw new Error('Keine Tage erkannt – erwartet wird der Personio-Export „Stundenzettel exportieren“ (CSV).');
    mergePersonio(days, 'CSV ' + (file.name || ''));
  }
  // „⟳ Aus Personio holen“: kleines Personio-Fenster öffnen; dort liest der Personio-Helfer (oben) den Stundenzettel
  // mit der eigenen Personio-Anmeldung und schickt die Tage per postMessage zurück.
  function fetchPersonio() {
    const today = todayStr(), from = $('zFrom').value, to = $('zTo').value > today ? today : $('zTo').value;
    if (!from || !to || to < from) { msg('zMsg', 'Bitte oben einen Zeitraum wählen, der vor heute beginnt.', 'err'); return; }
    if ((new Date(to) - new Date(from)) / 864e5 > 186) { msg('zMsg', 'Zeitraum bitte auf max. 6 Monate begrenzen.', 'err'); return; }
    const nonce = crypto.randomUUID();
    store.set(CFG.store.personioPending, { nonce, at: Date.now() });
    const url = personioBase() + '/my-desk?mdqt-import=' + encodeURIComponent(JSON.stringify({ nonce, from, to }));
    const w = window.open(url, 'mdqtPersonio', 'popup,width=560,height=420');
    if (!w) { msg('zMsg', '✖ Das Personio-Fenster wurde blockiert. Bitte Pop-ups für csp.synaforce.com erlauben (Symbol rechts in der Adresszeile) und erneut klicken.', 'err'); return; }
    msg('zMsg', `Hole Zeiten ${fmtDate(from)} – ${fmtDate(to)} aus Personio … Verlangt Personio eine Anmeldung: dort anmelden, dann hier erneut klicken.`);
  }
  function personioResult(m) {
    const pend = store.get(CFG.store.personioPending, null);
    if (!m || m.type !== 'mdqt-personio' || !pend || m.nonce !== pend.nonce) return;
    store.set(CFG.store.personioPending, null);
    if (m.error) { msg('zMsg', '✖ Personio: ' + m.error + (m.login ? ' Bitte in Personio anmelden und danach erneut „⟳ Aus Personio holen“ klicken.' : ''), 'err'); return; }
    try { mergePersonio(m.days, 'Personio'); } catch (e) { msg('zMsg', '✖ ' + e.message, 'err'); }
  }
  window.addEventListener('message', e => { if (e.origin === personioBase() && e.data && e.data.type === 'mdqt-personio') personioResult(e.data); });
  {
    const drop = $('zDrop'), inp = $('zFile');
    drop.addEventListener('click', () => inp.click());
    inp.addEventListener('change', () => { if (inp.files[0]) importPersonio(inp.files[0]).catch(e => msg('zMsg', '✖ ' + e.message, 'err')); inp.value = ''; });
    ['dragenter', 'dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if (f) importPersonio(f).catch(er => msg('zMsg', '✖ ' + er.message, 'err')); });
    $('zPGet').addEventListener('click', fetchPersonio);
    $('zPClear').addEventListener('click', () => { store.set(CFG.store.personio, {}); store.set(CFG.store.personioInfo, {}); renderTimes(); });
  }

  // Rest/Fehlzeit als Kommentar ohne Text auf das interne Ticket des jeweiligen Monats buchen. days = [{ date, diff (h) }]
  async function bookBalance(days) {
    const done = [];
    for (const d of days) {
      const k = monthKey(d.date), t = await findInternTicket(k);
      if (!t) throw new Error(`Kein internes Zeiten-Ticket für ${monthTag(k)} – unter ⚙ Einstellungen anlegen oder eintragen.${done.length ? ` (bereits gebucht: ${done.length} Tag(e))` : ''}`);
      await addComment(t, { date: d.date, minutes: roundUp(Math.round(d.diff * 60)), html: '', kontaktart: CFG.defaultKontaktart, billable: false });
      done.push(`${fmtDate(d.date)} ${fmtH(d.diff)} h → #${t.SID}`);
    }
    log('Restzeit intern gebucht', done.join(', '));
    return done;
  }

  function renderTimes() {
    const box = $('zView'); box.innerHTML = '';
    const pStore = personioStore(), pInfo = personioInfo();
    const pDays = Object.keys(pStore).sort();
    $('zPInfo').textContent = pDays.length ? `Personio-Daten: ${fmtDate(pDays[0])} – ${fmtDate(pDays[pDays.length - 1])} (${pDays.length} Tage)` : 'keine Personio-Daten';
    $('zPClear').style.display = pDays.length ? '' : 'none';
    if (!tm.data) { box.innerHTML = '<div class="hint" style="margin-top:10px">Zeitraum wählen und „Laden“ klicken.</div>'; return; }
    const { bookings, tickets, users } = tm.data;
    const single = users.length === 1 && users[0] === ME; // Personio-Abgleich nur für die eigenen Zeiten
    const low = +$('zLow').value || CFG.dayColors.low;
    const showDetails = $('zDetails').checked;
    if (!team().intern.length) box.appendChild(el('div', { className: 'hint', textContent: 'Hinweis: Unter ⚙ sind keine internen Firmen hinterlegt – alle Zeiten erscheinen deshalb als „Kunde“.' }));

    // Aggregation: Tag → Gruppe → Ticket
    const days = {};
    for (const c of bookings) {
      const d = c.LST_DATUM.slice(0, 10), t = tickets[c.MDERRDA_SID] || { SID: c.MDERRDA_SID, TITEL: '(Ticket nicht geladen)', KND_ID: '' };
      const g = isIntern(t.KND_ID) ? 'Intern' : 'Kunde';
      const day = days[d] ||= { std: 0, abr: 0, groups: { Intern: {}, Kunde: {} } };
      const row = day.groups[g][t.SID] ||= { t, std: 0, abr: 0, items: [] };
      row.std += c.LFZ_STD || 0; row.abr += c.INABR_STD || 0; row.items.push(c);
      day.std += c.LFZ_STD || 0; day.abr += c.INABR_STD || 0;
    }
    // Kennzahlen
    const all = { std: 0, abr: 0, intern: 0, kunde: 0, wd: 0, wdBooked: 0, wdEmpty: [], soll: 0, diffPlus: [], diffMinus: 0 };
    const dayList = [];
    for (let d = tm.from; d <= tm.to; d = addDays(d, 1)) dayList.push(d);
    for (const d of dayList) {
      const day = days[d];
      if (day) { all.std += day.std; all.abr += day.abr; for (const r of Object.values(day.groups.Intern)) all.intern += r.std; for (const r of Object.values(day.groups.Kunde)) all.kunde += r.std; }
      const pMin = pStore[d];
      const soll = single && pMin != null ? personioRound(pMin) : null;
      if (isWorkday(d) && d <= todayStr() && (soll == null || soll > 0)) { all.wd++; if (day) all.wdBooked++; else all.wdEmpty.push(d); }
      if (soll != null) {
        all.soll += soll;
        const diff = Math.round((soll - (day?.std || 0)) * 100) / 100;
        if (diff > 0) all.diffPlus.push({ date: d, diff }); else if (diff < 0) all.diffMinus += -diff;
      }
    }
    const hasP = single && dayList.some(d => pStore[d] != null);
    const sumDiff = all.diffPlus.reduce((a, x) => a + x.diff, 0);
    const kpi = el('div', { className: 'kpis' });
    const k = (label, val, sub = '') => `<div class="kpi"><div class="kl">${label}</div><div class="kv">${val}</div>${sub ? `<div class="ks">${sub}</div>` : ''}</div>`;
    kpi.innerHTML = k('Gebucht', fmtH(all.std) + ' h') + k('Abrechenbar', fmtH(all.abr) + ' h', all.std ? Math.round(all.abr / all.std * 100) + ' %' : '') +
      k('Kunde / Intern', `${fmtH(all.kunde)} / ${fmtH(all.intern)}`) +
      k('Arbeitstage mit Buchung', `${all.wdBooked} / ${all.wd}`, all.wdEmpty.length ? `ohne: ${all.wdEmpty.map(d => d.slice(8, 10) + '.' + d.slice(5, 7) + '.').join(', ')}` : '') +
      k('Ø je Arbeitstag', all.wdBooked ? fmtH(all.std / Math.max(1, all.wdBooked)) + ' h' : '–') +
      (hasP ? k('Personio (gerundet)', fmtH(all.soll) + ' h', `fehlt: ${fmtH(sumDiff)} h · zu viel: ${fmtH(all.diffMinus)} h`) : '');
    box.appendChild(kpi);
    if (hasP && all.diffPlus.length) {
      const bar = el('div', { className: 'row' }); bar.style.margin = '6px 0';
      const b = el('button', { className: 'btn sm', textContent: `Alle Fehlzeiten intern buchen (${all.diffPlus.length} Tage, ${fmtH(sumDiff)} h)`, title: 'Je Tag die Differenz zu Personio als Kommentar ohne Text auf das interne Zeiten-Ticket des Monats buchen' });
      confirmBtn(b, `Wirklich ${fmtH(sumDiff)} h intern buchen?`,
        async () => { try { msg('zMsg', 'Buche …'); const d = await bookBalance(all.diffPlus); await runTimes(); msg('zMsg', `✔ Gebucht: ${d.join(', ')}.`, 'ok'); } catch (e) { msg('zMsg', '✖ ' + e.message, 'err'); await runTimes().catch(() => null); } },
        e => msg('zMsg', '✖ ' + e.message, 'err'), 6000);
      bar.appendChild(b); box.appendChild(bar);
    }
    // Rest eines Tages intern buchen: Vorschlag = Differenz zu Personio, sonst Stunden selbst eintragen
    const restCell = (cell, d, preset) => {
      const b = el('button', { className: 'btn sm sec', textContent: preset ? `+${fmtH(preset)} h intern` : '＋ intern',
        title: 'Rest als Kommentar ohne Text auf das interne Zeiten-Ticket des Monats buchen' });
      b.addEventListener('click', ev => {
        ev.stopPropagation();
        const f = el('span', { className: 'inl' });
        f.innerHTML = `<input type="text" placeholder="h" title="Stunden, z. B. 1,5 oder 0:45"> <button class="btn sm">Buchen</button> <button class="btn sm sec" title="Abbrechen">×</button>`;
        const [inp, go, x] = [f.querySelector('input'), ...f.querySelectorAll('button')];
        inp.value = preset ? String(preset).replace('.', ',') : '';
        x.addEventListener('click', e2 => { e2.stopPropagation(); f.replaceWith(b); });
        f.addEventListener('click', e2 => e2.stopPropagation());
        inp.addEventListener('keydown', e2 => { if (e2.key === 'Enter') go.click(); if (e2.key === 'Escape') x.click(); });
        confirmBtn(go, () => {
          const m = roundUp(parseMinutes(inp.value));
          if (!m || isNaN(m)) throw new Error('Bitte die Stunden eingeben, z. B. 1,5.');
          if (m > CFG.maxHours * 60) throw new Error(`Mehr als ${CFG.maxHours} h – bitte prüfen.`);
          return `${fmtH(m / 60)} h buchen?`;
        }, async () => {
          try { const done = await bookBalance([{ date: d, diff: roundUp(parseMinutes(inp.value)) / 60 }]); await runTimes(); msg('zMsg', `✔ Gebucht: ${done.join(', ')}.`, 'ok'); }
          catch (e) { msg('zMsg', '✖ ' + e.message, 'err'); }
        }, e => msg('zMsg', '✖ ' + e.message, 'err'));
        b.replaceWith(f); inp.focus(); inp.select();
      });
      cell.appendChild(b);
    };

    // Tagesliste
    const tbl = el('table', { className: 'ztbl' });
    const act = single; // Spalte „intern buchen“ nur bei den eigenen Zeiten
    tbl.innerHTML = `<thead><tr><th>Tag / Ticket</th><th>Kunde</th><th class="n">Std.</th><th class="n">abr.</th>${hasP ? '<th class="n">Personio</th><th class="n">Diff.</th>' : ''}${act ? '<th></th>' : ''}</tr></thead>`;
    const tb = el('tbody'); tbl.appendChild(tb);
    const pad3 = (hasP ? '<td></td><td></td>' : '') + (act ? '<td></td>' : '');
    for (const d of dayList) {
      const day = days[d], wd = isWorkday(d);
      if (!day && !wd && $('zWeekend').checked) continue;
      const pMin = pStore[d], soll = hasP && pMin != null ? personioRound(pMin) : null, pAbs = hasP ? pInfo[d] || '' : '';
      const std = day?.std || 0, diff = soll != null ? Math.round((soll - std) * 100) / 100 : null;
      let cls = 'zday';
      if ($('zColor').checked && wd && d <= todayStr()) cls += soll === 0 ? ' z-free' : std <= 0 ? ' z-red' : std < low ? ' z-yellow' : ' z-green';
      if (!wd) cls += ' z-we';
      const tr = el('tr', { className: cls });
      tr.innerHTML = `<td><b>${WD[weekday(d)]} ${fmtDate(d)}</b>${!wd && day ? ' <span class="tag">Wochenende</span>' : ''}${std > 10 ? ' <span class="tag abr">über 10 h</span>' : ''}${pAbs && !/home\s*office|mobil/i.test(pAbs) ? ` <span class="tag">${esc(pAbs)}</span>` : soll === 0 ? ' <span class="tag">frei laut Personio</span>' : ''}</td><td></td>
        <td class="n"><b>${fmtH(std)}</b></td><td class="n">${fmtH(day?.abr || 0)}</td>` +
        (hasP ? `<td class="n">${soll == null ? '–' : fmtH(soll)}</td><td class="n ${diff > 0 ? 'neg' : diff < 0 ? 'pos' : ''}">${diff == null || diff === 0 ? (diff === 0 ? '✓' : '') : (diff > 0 ? '−' : '+') + fmtH(Math.abs(diff))}</td>` : '') +
        (act ? '<td style="white-space:nowrap"></td>' : '');
      if (act && d <= todayStr() && soll !== 0 && (wd || day)) restCell(tr.lastElementChild, d, hasP && diff > 0 ? diff : null);
      tb.appendChild(tr);
      if (!day) continue;
      for (const g of ['Kunde', 'Intern']) {
        const rows = Object.values(day.groups[g]); if (!rows.length) continue;
        const gs = rows.reduce((a, r) => ({ std: a.std + r.std, abr: a.abr + r.abr }), { std: 0, abr: 0 });
        const gh = el('tr', { className: 'zgrp' });
        gh.innerHTML = `<td style="padding-left:14px">${g === 'Intern' ? '🏠 Intern' : '🏢 Kunde'}</td><td></td><td class="n">${fmtH(gs.std)}</td><td class="n">${fmtH(gs.abr)}</td>${pad3}`;
        tb.appendChild(gh);
        for (const r of rows.sort((a, b) => b.std - a.std)) {
          const trt = el('tr', { className: 'r zt' });
          trt.innerHTML = `<td style="padding-left:28px"><b>#${r.t.SID}</b> <span></span></td><td class="hint"></td><td class="n">${fmtH(r.std)}</td><td class="n">${fmtH(r.abr)}</td>${pad3}`;
          trt.querySelector('span').textContent = r.t.TITEL || '';
          trt.children[1].textContent = (r.t.MATCHCODE || '').replace(/^\d+\s*-\s*/, '');
          wbRow(trt, ticketRoute(r.t.SID), () => openTicket(r.t.SID));
          tb.appendChild(trt);
          if (showDetails) for (const c of r.items) {
            const tri = el('tr', { className: 'zi' });
            const von = (c.LFZ_VON || '').slice(11, 16), bis = (c.LFZ_BIS || '').slice(11, 16);
            tri.innerHTML = `<td style="padding-left:44px" colspan="2" class="hint"></td><td class="n hint">${fmtH(c.LFZ_STD)}</td><td class="n hint">${fmtH(c.INABR_STD)}</td>${pad3}`;
            tri.firstElementChild.textContent = `${von ? von + '–' + bis + ' · ' : ''}${users.length > 1 ? c.BEARBEITER_USER_ID + ' · ' : ''}${htmlToText(c.NOTIZ).slice(0, 140)}`;
            tb.appendChild(tri);
          }
        }
      }
    }
    const tf = el('tr', { className: 'tsum' });
    tf.innerHTML = `<td><b>Summe</b></td><td></td><td class="n"><b>${fmtH(all.std)}</b></td><td class="n"><b>${fmtH(all.abr)}</b></td>` +
      (hasP ? `<td class="n"><b>${fmtH(all.soll)}</b></td><td class="n"><b>${sumDiff ? '−' + fmtH(sumDiff) : '✓'}</b></td>` : '') + (act ? '<td></td>' : '');
    tb.appendChild(tf);
    box.appendChild(tbl);

    // Kundenübersicht
    const per = {};
    for (const day of Object.values(days)) for (const g of ['Kunde', 'Intern']) for (const r of Object.values(day.groups[g])) {
      const key = r.t.KND_ID || '?'; const x = per[key] ||= { name: (r.t.MATCHCODE || key).replace(/^\d+\s*-\s*/, ''), intern: g === 'Intern', std: 0, abr: 0, tickets: new Set() };
      x.std += r.std; x.abr += r.abr; x.tickets.add(r.t.SID);
    }
    const ct = el('details', { className: 'card' });
    ct.innerHTML = `<summary>📊 Kundenübersicht (${Object.keys(per).length})</summary>`;
    persistDetails(ct, 'zeiten.kunden', true);
    const t2 = el('table');
    t2.innerHTML = '<thead><tr><th>Kunde</th><th class="n">Tickets</th><th class="n">Std.</th><th class="n">abr.</th><th class="n">Anteil</th></tr></thead>';
    const tb2 = el('tbody'); t2.appendChild(tb2);
    for (const x of Object.values(per).sort((a, b) => b.std - a.std)) {
      const r = el('tr');
      r.innerHTML = `<td></td><td class="n">${x.tickets.size}</td><td class="n">${fmtH(x.std)}</td><td class="n">${fmtH(x.abr)}</td><td class="n">${all.std ? Math.round(x.std / all.std * 100) : 0} %</td>`;
      r.firstElementChild.textContent = (x.intern ? '🏠 ' : '🏢 ') + x.name;
      tb2.appendChild(r);
    }
    ct.appendChild(t2); box.appendChild(ct);
  }

  // CSV-Export (Excel-tauglich: Semikolon, deutsches Dezimalkomma)
  $('zCsv').addEventListener('click', () => {
    if (!tm.data) { msg('zMsg', 'Erst Zeiten laden.', 'err'); return; }
    const num = v => String(Math.round((v || 0) * 100) / 100).replace('.', ',');
    const q = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const lines = [['Datum', 'Wochentag', 'Bearbeiter', 'Ticket', 'Titel', 'Kunde', 'Gruppe', 'Von', 'Bis', 'Stunden', 'abr. Stunden', 'Text'].join(';')];
    for (const c of tm.data.bookings) {
      const t = tm.data.tickets[c.MDERRDA_SID] || {}, d = c.LST_DATUM.slice(0, 10);
      lines.push([fmtDate(d), WD[weekday(d)], c.BEARBEITER_USER_ID, c.MDERRDA_SID, q(t.TITEL), q((t.MATCHCODE || '').replace(/^\d+\s*-\s*/, '')), isIntern(t.KND_ID) ? 'Intern' : 'Kunde',
        (c.LFZ_VON || '').slice(11, 16), (c.LFZ_BIS || '').slice(11, 16), num(c.LFZ_STD), num(c.INABR_STD), q(htmlToText(c.NOTIZ).slice(0, 500))].join(';'));
    }
    download(`Zeiten_${tm.from}_${tm.to}.csv`, '﻿' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  });

  // ================= SYNCHRONISATION ZWISCHEN TABS & ÄNDERUNGEN VON AUSSEN =================
  // Kurzer „Fingerabdruck“ eines Tickets, um Änderungen in MultiData oder von Kolleg:innen zu erkennen
  const sigOf = (t, cs) => JSON.stringify([t && [t.DATE_MODIFIED, t.STATUS, t.SUM_STD, t.MEMO_SUM_ABRSTD, t.BEARBEITER_USER_ID, t.TITEL, t.PRIORITY, t.ERRQ_ID],
    cs.length, cs.reduce((m, c) => Math.max(m, c.SID), 0)]);
  async function ticketSignature(sid) {
    const [[t], cs] = await Promise.all([
      load('MDERRDA', { filter: [['SID', '=', Number(sid)]], sqlColumns: ['SID', 'DATE_MODIFIED', 'STATUS', 'SUM_STD', 'MEMO_SUM_ABRSTD', 'BEARBEITER_USER_ID', 'TITEL', 'PRIORITY', 'ERRQ_ID'] }),
      load('MDERRDA_MDERRDAC', { take: 1000, filter: [['MDERRDA_SID', '=', Number(sid)]], sqlColumns: ['SID'] }),
    ]);
    return sigOf(t, cs);
  }
  function ticketChangedElsewhere(where) {
    if (ui.isDirty && ui.isDirty()) {
      const b = $('tBanner'); b.style.display = ''; b.firstChild.textContent = `Dieses Ticket wurde ${where} geändert.`;
      return;
    }
    reloadTicket().then(() => msg('tMsg', `↻ Automatisch aktualisiert – das Ticket wurde ${where} geändert.`, 'ok'));
  }
  $('tBannerReload').addEventListener('click', () => reloadTicket());

  let searchTimer2, timesTimer;
  function refreshSearchSoon() {
    if (!ui.lastResult) return;
    if (ui.tab !== 'search' || document.hidden || !panel.classList.contains('open')) { ui.searchStale = true; return; }
    clearTimeout(searchTimer2); searchTimer2 = setTimeout(() => runSearch(true), 800);
  }
  function refreshTimesSoon() {
    if (!tm.data) return;
    if (ui.tab !== 'times' || document.hidden || !panel.classList.contains('open')) { ui.timesStale = true; return; }
    clearTimeout(timesTimer); timesTimer = setTimeout(() => runTimes(), 1000);
  }
  // Tickets wurden über die Werkbank geändert (dieser oder ein anderer Tab)
  bus.on('tickets', (sids, remote) => {
    refreshSearchSoon(); refreshTimesSoon();
    if (remote && ui.ticket && sids.includes(Number(ui.ticket.SID))) ticketChangedElsewhere('in einem anderen Werkbank-Tab');
  });
  // Gemeinsam gespeicherte Daten wurden in einem anderen Tab geändert
  bus.on('store', key => {
    if (key === REM_KEY) { renderReminders(); updateDashBadge(); return; }
    if (key === CFG.store.personioResult) { personioResult(store.get(key, null)); return; }
    if ((key === CFG.store.personio || key === CFG.store.personioInfo) && ui.tab === 'times') { renderTimes(); return; }
    if (key === CFG.store.inbox) { updateBadges(); if (ui.tab === 'inbox') renderInbox(); if (ui.tab === 'dash') renderUpdates(); }
    else if (key === CFG.store.drafts) {
      updateBadges(); if (ui.tab === 'drafts') renderDrafts();
      // derselbe Entwurf wurde in einem anderen Tab weitergeschrieben → anbieten zu übernehmen
      const d = ui.ticket && drafts.get('ticket:' + ui.ticket.SID);
      if (d && d.tab !== TAB_ID && d.savedAt !== ui.draftSeen && ui.form && ui.addBox) {
        ui.draftSeen = d.savedAt;
        let note = ui.addBox.querySelector('[data-ref=draftNote]');
        if (!note) { note = el('div', { className: 'warnbox' }); note.dataset.ref = 'draftNote'; ui.addBox.insertBefore(note, ui.form.el); }
        note.innerHTML = ''; note.appendChild(document.createTextNode('Dieser Entwurf wurde in einem anderen Tab geändert. '));
        const b = el('button', { className: 'btn sm', textContent: 'Übernehmen' });
        b.addEventListener('click', () => { ui.form.restore(drafts.get('ticket:' + ui.ticket.SID)?.form); ui.addBox.open = true; note.remove(); });
        note.appendChild(b);
      }
    }
    else if (key === CFG.store.settings) applyTheme();
    else if (key === CFG.store.templates) renderTemplates();
    else if (key === CFG.store.facetSort) { $('sFacetSort').value = facetSort(); renderFacets(); }
    else if (key === CFG.store.team) { renderTeam(); updateTeamHint(); }
    else if (key === CFG.store.log && ui.tab === 'log') renderLog();
  });
  // Regelmäßig prüfen: offenes Ticket (Änderungen in MultiData/von Kolleg:innen) und offene Suche – nur im sichtbaren Tab
  const lastPoll = { ticket: Date.now(), search: Date.now() };
  setInterval(async () => {
    if (document.hidden || !panel.classList.contains('open')) return;
    const now = Date.now();
    if (ui.tab === 'ticket' && ui.ticket && ui.ticketSig && now - lastPoll.ticket > CFG.pollTicketSec * 1000) {
      lastPoll.ticket = now;
      try {
        const sid = ui.ticket.SID, sig = await ticketSignature(sid);
        if (ui.ticket && ui.ticket.SID === sid && ui.ticketSig && sig !== ui.ticketSig) { ui.ticketSig = sig; ticketChangedElsewhere('in MultiData oder von Kolleg:innen'); }
      } catch { /* nächster Versuch */ }
    }
    const typing = document.activeElement && document.activeElement.closest && document.activeElement.closest('section[data-tab=search]');
    if (ui.tab === 'search' && ui.lastResult && !typing && now - Math.max(lastPoll.search, ui.lastSearchAt || 0) > CFG.pollSearchSec * 1000) {
      lastPoll.search = now; runSearch(true);
    }
  }, 15000);
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) return;
    if (ui.tab === 'search' && ui.searchStale) { ui.searchStale = false; runSearch(true); }
    if (ui.tab === 'times' && ui.timesStale && tm.data) { ui.timesStale = false; runTimes(); }
  });

  // ================= PROTOKOLL =================
  function renderLog() {
    const box = $('logView'); box.innerHTML = '';
    const q = $('logFilter').value.trim().toLowerCase();
    const l = store.get(CFG.store.log, []).filter(e => !q || `${e.action} ${e.detail}`.toLowerCase().includes(q));
    if (!l.length) { box.innerHTML = `<div class="hint" style="margin-top:8px">${q ? 'Keine passenden Einträge.' : 'Noch keine Einträge.'}</div>`; return; }
    const tbl = el('table');
    tbl.innerHTML = '<thead><tr><th>Zeit</th><th>Aktion</th><th>Details</th></tr></thead>';
    const tb = el('tbody'); tbl.appendChild(tb);
    for (const e of l) {
      const tr = el('tr'); const d = new Date(e.t);
      tr.innerHTML = `<td style="white-space:nowrap">${d.toLocaleDateString('de-DE')} ${d.toLocaleTimeString('de-DE').slice(0, 5)}</td><td>${esc(e.action)}</td><td></td>`;
      linkTickets(tr.lastElementChild, e.detail);
      tb.appendChild(tr);
    }
    box.appendChild(tbl);
  }
  // „#123456“ im Text als Link auf das Ticket (Linksklick: hier öffnen, Mittelklick: neuer Tab)
  function linkTickets(node, text) {
    for (const part of String(text || '').split(/(#\d{4,})/)) {
      if (/^#\d{4,}$/.test(part)) { const sid = part.slice(1); node.appendChild(wbLink(el('a', { textContent: part, title: 'Ticket öffnen · Mittelklick: in neuem Tab' }), ticketRoute(sid), () => openTicket(sid))); }
      else if (part) node.appendChild(document.createTextNode(part));
    }
  }
  let logT;
  $('logFilter').addEventListener('input', () => { clearTimeout(logT); logT = setTimeout(renderLog, 200); });
  confirmBtn($('logClear'), 'Wirklich leeren?', async () => { store.set(CFG.store.log, []); renderLog(); });
  } // main
})();
