/**
 * Prospects 4S - Google Sheet automatique
 *
 * - Récolte chaque semaine les employeurs probablement en manque d'unités bénéficiaires
 *   (collectivités de 20 agents et plus, entreprises de 20 à 249 salariés des secteurs
 *   où l'emploi de travailleurs handicapés est le plus faible), depuis les API publiques gratuites.
 * - N'ajoute jamais une structure déjà présente : les statuts saisis ne sont jamais écrasés.
 * - Onglet « À appeler » : la liste de la semaine (rappels dus + meilleurs prospects jamais appelés).
 * - Reçoit les appels terminés d'Allo (webhook) : la ligne passe en « Appelé » avec la date et le résumé.
 * - Reçoit les demandes du site : onglet « Demandes entrantes », alerte mail, accusé de réception depuis v.bonnel@ si l'alias existe.
 *
 * Installation : menu « Prospects 4S » > « Installer » (une seule fois).
 */

const CFG = {
  ALIAS: 'v.bonnel@lesquatresaisonsdelozere.fr',     // adresse d'envoi (« envoyer en tant que »)
  ALERT_TO: 'v.bonnel4sl@gmail.com',                 // qui reçoit les alertes de demandes
  WEEKLY_PUBLIC: 150,
  WEEKLY_PRIVATE: 150,
  STATUTS: ['À appeler', 'Appelé', 'À rappeler', 'Pas intéressé', 'Bon envoyé', 'Client', 'Ne plus appeler'],
  RE: 'https://recherche-entreprises.api.gouv.fr/search',
  RECOLTE: 'https://raw.githubusercontent.com/vexxonsult/achats-inclusifs/main/data/recolte.json',
  ANN: 'https://api-lannuaire.service-public.gouv.fr/api/explore/v2.1/catalog/datasets/api-lannuaire-administration/records',
};


const COLS = ['Statut', 'Priorité', 'Cible', 'Structure', 'Type ou secteur', 'Effectif', 'Dép.', 'Commune', 'Standard',
  'E-mail de service', 'Maire ou président', 'Lien', 'SIREN', 'Ajouté le', 'Dernier appel', 'Résumé Allo', 'Rappeler le', 'Notes'];
const CALL_COLS = ['Date', 'Numéro', 'Sens', 'Durée (s)', 'Résumé Allo', 'Source'];
const C = Object.fromEntries(COLS.map((c, i) => [c, i]));
const LEAD_COLS = ['Reçue le', 'Statut', 'Nom', 'Fonction', 'Structure', 'Code postal', 'Téléphone', 'E-mail', 'Créneau', 'Besoin', 'Message',
  'Type', 'Effectif', 'Travailleurs handicapés', 'Surcontribution', 'Contribution estimée', 'Avec le bon', 'Économie année 1', 'Économie 3 ans', 'Source'];

/* ---------- Menu et installation ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Prospects 4S')
    .addItem('Installer (une seule fois)', 'installer')
    .addItem('Récolter des prospects maintenant', 'recolter')
    .addItem("Refaire la liste « À appeler »", 'listeSemaine')
    .addToUi();
}

function installer() {
  const ss = SpreadsheetApp.getActive();
  const p = sheet_('Prospects', COLS);
  sheet_('À appeler', COLS);
  sheet_('Demandes entrantes', LEAD_COLS);
  sheet_('Appels Allo', CALL_COLS);
  ss.setSpreadsheetTimeZone('Europe/Paris');
  const ex = sheet_('Exclus', ['SIREN', 'Structure', 'Raison']);
  if (ex.getLastRow() < 2) {
    ex.getRange(2, 1, 2, 3).setValues([
      ['210500658', 'Commune de Guillestre', 'Déjà en cours (bon envoyé le 15/12/2026)'],
      ['', 'CC Bassée-Montois', 'Déjà en cours (bon envoyé le 15/12/2026) - SIREN à compléter'],
    ]);
  }
  ['Prospects', 'À appeler'].forEach(n => validation_(ss.getSheetByName(n)));
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('KEY')) props.setProperty('KEY', Utilities.getUuid().slice(0, 18));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('recolter').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('listeSemaine').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).create();
  ScriptApp.newTrigger('relanceDemandes').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('onEditSync').forSpreadsheet(ss).onEdit().create();
  ss.toast('Installé. La récolte démarre et se poursuit toute seule chaque heure.', 'Prospects 4S', 10);
  recolter();
}

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) s = ss.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#009C40').setFontColor('#ffffff');
    s.setFrozenRows(1);
  }
  return s;
}

function validation_(s) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(CFG.STATUTS, true).setAllowInvalid(true).build();
  s.getRange(2, 1, Math.max(s.getMaxRows() - 1, 1), 1).setDataValidation(rule);
}

/* ---------- Récolte ----------
 * L'API Recherche d'entreprises refuse les serveurs Google (502). La récolte tourne donc chaque lundi
 * sur GitHub Actions (recolte/recolte.py) et publie data/recolte.json ; ce script l'importe chaque heure.
 * Seules les structures jamais vues sont ajoutées : statuts, notes et appels ne sont jamais écrasés.
 */

function recolter() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const r = UrlFetchApp.fetch(CFG.RECOLTE + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return;
    const d = JSON.parse(r.getContentText());
    if (props.getProperty('LAST_IMPORT') === d.date) return;
    const known = knownSirens_(), called = calledSet_(), today = new Date(), t0 = Date.now();
    const todo = d.rows.filter(x => x.siren && !known.has(String(x.siren)));
    let added = 0;
    for (let i = 0; i < todo.length && Date.now() - t0 < 4 * 60 * 1000; i += 1000) {
      const rows = todo.slice(i, i + 1000).map(x => {
        const row = row_(Object.assign({}, x, { elu: '', today }));
        if (x.tel && called.has(last9_(x.tel))) row[C['Statut']] = 'Appelé';
        return row;
      });
      append_(rows); added += rows.length;
    }
    if (added === todo.length) props.setProperty('LAST_IMPORT', d.date);
    if (added) SpreadsheetApp.getActive().toast(added + ' nouveaux prospects ajoutés', 'Prospects 4S', 5);
  } finally { lock.releaseLock(); }
}

function knownSirens_() {
  const ss = SpreadsheetApp.getActive(), set = new Set();
  const p = ss.getSheetByName('Prospects');
  if (p.getLastRow() > 1) p.getRange(2, C['SIREN'] + 1, p.getLastRow() - 1, 1).getValues().forEach(r => set.add(String(r[0])));
  const ex = ss.getSheetByName('Exclus');
  if (ex.getLastRow() > 1) ex.getRange(2, 1, ex.getLastRow() - 1, 1).getValues().forEach(r => r[0] && set.add(String(r[0])));
  return set;
}

/* Tous les numéros déjà appelés (onglet « Appels Allo », alimenté par le webhook et l'historique). */
function calledSet_() {
  const s = sheet_('Appels Allo', CALL_COLS), set = new Set();
  if (s.getLastRow() > 1) s.getRange(2, 2, s.getLastRow() - 1, 1).getDisplayValues().forEach(r => { const n = last9_(r[0]); if (n.length === 9) set.add(n); });
  return set;
}

function row_(o) {
  const r = new Array(COLS.length).fill('');
  r[C['Statut']] = 'À appeler'; r[C['Priorité']] = o.prio; r[C['Cible']] = o.cible; r[C['Structure']] = o.nom || '';
  r[C['Type ou secteur']] = o.type; r[C['Effectif']] = o.eff; r[C['Dép.']] = "'" + o.dep; r[C['Commune']] = o.commune;
  r[C['Standard']] = o.tel ? '=HYPERLINK("tel:+33' + o.tel.replace(/\D/g, '').replace(/^0/, '') + '";"' + o.tel + '")' : '';
  r[C['E-mail de service']] = o.mail; r[C['Maire ou président']] = o.elu; r[C['Lien']] = o.lien; r[C['SIREN']] = "'" + o.siren;
  r[C['Ajouté le']] = o.today;
  return r;
}

function append_(rows) {
  const s = SpreadsheetApp.getActive().getSheetByName('Prospects');
  s.getRange(s.getLastRow() + 1, 1, rows.length, COLS.length).setValues(rows);
}

/* ---------- Liste de la semaine ---------- */

function listeSemaine() {
  syncFromWeekly_();
  const ss = SpreadsheetApp.getActive(), p = ss.getSheetByName('Prospects'), w = ss.getSheetByName('À appeler');
  if (p.getLastRow() < 2) return;
  const data = p.getRange(2, 1, p.getLastRow() - 1, COLS.length).getValues();
  const forms = p.getRange(2, C['Standard'] + 1, p.getLastRow() - 1, 1).getFormulas();
  data.forEach((r, i) => { if (forms[i][0]) r[C['Standard']] = forms[i][0]; });
  const now = new Date();
  const rappels = data.filter(r => r[C['Statut']] === 'À rappeler' && (!r[C['Rappeler le']] || new Date(r[C['Rappeler le']]) <= now));
  const called = calledSet_();
  const fresh = data.filter(r => (r[C['Statut']] === 'À appeler' || r[C['Statut']] === '') && !called.has(last9_(r[C['Standard']]) || '-'))
    .sort((a, b) => b[C['Priorité']] - a[C['Priorité']]);
  const pub = fresh.filter(r => r[C['Cible']] === 'Public' && r[C['Standard']]).slice(0, CFG.WEEKLY_PUBLIC);
  const pri = fresh.filter(r => r[C['Cible']] === 'Privé').slice(0, CFG.WEEKLY_PRIVATE);
  const list = rappels.concat(pub, pri).map(r => r.map(v => (typeof v === 'string' && /^\d{9}$/.test(v)) ? "'" + v : v));
  if (w.getLastRow() > 1) w.getRange(2, 1, w.getLastRow() - 1, COLS.length).clearContent();
  if (list.length) w.getRange(2, 1, list.length, COLS.length).setValues(list);
  validation_(w);
}

/* Un statut changé dans « À appeler » est recopié dans « Prospects » (et inversement). */
function onEditSync(e) {
  const s = e.range.getSheet(), name = s.getName();
  if (!['À appeler', 'Prospects'].includes(name) || e.range.getRow() < 2) return;
  const other = SpreadsheetApp.getActive().getSheetByName(name === 'Prospects' ? 'À appeler' : 'Prospects');
  const row = e.range.getRow();
  const siren = String(s.getRange(row, C['SIREN'] + 1).getValue());
  if (!siren) return;
  const cols = [C['Statut'], C['Rappeler le'], C['Notes']];
  if (!cols.includes(e.range.getColumn() - 1)) return;
  const r = findRow_(other, siren);
  if (r) cols.forEach(c => other.getRange(r, c + 1).setValue(s.getRange(row, c + 1).getValue()));
}

function syncFromWeekly_() {
  const ss = SpreadsheetApp.getActive(), w = ss.getSheetByName('À appeler'), p = ss.getSheetByName('Prospects');
  if (w.getLastRow() < 2) return;
  const wd = w.getRange(2, 1, w.getLastRow() - 1, COLS.length).getValues();
  const idx = indexBySiren_(p);
  wd.forEach(r => {
    const i = idx[String(r[C['SIREN']])];
    if (!i) return;
    [C['Statut'], C['Rappeler le'], C['Notes'], C['Dernier appel'], C['Résumé Allo']].forEach(c => { if (r[c] !== '') p.getRange(i, c + 1).setValue(r[c]); });
  });
}

function indexBySiren_(s) {
  const idx = {};
  if (s.getLastRow() > 1) s.getRange(2, C['SIREN'] + 1, s.getLastRow() - 1, 1).getValues().forEach((v, i) => idx[String(v[0])] = i + 2);
  return idx;
}
function findRow_(s, siren) { return indexBySiren_(s)[siren] || 0; }

/* ---------- Webhooks : Allo et formulaire du site ---------- */

function doPost(e) {
  if (!e || !e.parameter) return out_({ ok: false });
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (x) { body = e.parameter; }
  // Formulaire du site : public, sans clé (la clé n'apparaît jamais dans la page), avec garde-fous anti-abus.
  if (e.parameter.src === 'site') {
    if (body._honey || !String(body['Téléphone'] || '').trim() || !String(body.Structure || '').trim()) return out_({ ok: false });
    const cache = CacheService.getScriptCache(), n = Number(cache.get('LEADS_H') || 0);
    if (n >= 30) return out_({ ok: false });
    cache.put('LEADS_H', String(n + 1), 3600);
    return out_(lead_(body));
  }
  // Webhook Allo : clé secrète obligatoire.
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (e.parameter.key !== key) return out_({ ok: false });
  return out_(allo_(body));
}

function doGet() { return out_({ ok: true, service: 'Prospects 4S' }); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function flat_(o, acc) {
  acc = acc || {};
  Object.keys(o || {}).forEach(k => { const v = o[k]; if (v && typeof v === 'object' && !Array.isArray(v)) flat_(v, acc); else if (!(k in acc)) acc[k] = v; });
  return acc;
}
function last9_(n) { return String(n || '').replace(/\D/g, '').slice(-9); }

function allo_(body) {
  const f = flat_(body), ev = String(f.event || f.type_event || f.topic || body.type || '');
  if (ev && !/call/.test(ev)) return { ok: true, ignored: ev };
  const dir = String(f.direction || f.type || '').toUpperCase();
  const num = last9_(dir === 'INBOUND' ? (f.from_number || f.from) : (f.to_number || f.to || f.number || f.phone_number));
  if (!num) return { ok: false, reason: 'numéro absent' };
  const ss = SpreadsheetApp.getActive(), when = new Date(), summary = String(f.summary || f.ai_summary || f.result || '').slice(0, 1000);
  sheet_('Appels Allo', CALL_COLS).appendRow([when, "'0" + num, dir, Number(f.duration || f.length_in_minutes || 0) || '', summary, 'Webhook']);
  let hits = 0;
  ['Prospects', 'À appeler'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s.getLastRow() < 2) return;
    const tels = s.getRange(2, C['Standard'] + 1, s.getLastRow() - 1, 1).getDisplayValues();
    tels.forEach((t, i) => {
      if (last9_(t[0]) !== num) return;
      const row = i + 2, st = s.getRange(row, C['Statut'] + 1);
      if (!st.getValue() || st.getValue() === 'À appeler') st.setValue('Appelé');
      s.getRange(row, C['Dernier appel'] + 1).setValue(when);
      if (summary) s.getRange(row, C['Résumé Allo'] + 1).setValue(summary);
      hits++;
    });
  });
  return { ok: true, matched: hits };
}

function lead_(d) {
  const s = sheet_('Demandes entrantes', LEAD_COLS);
  const v = k => String(d[k] == null ? '' : d[k]).slice(0, 2000);
  s.appendRow([new Date(), 'Nouvelle', v('Nom'), v('Fonction'), v('Structure'), "'" + v('Code postal'), "'" + v('Téléphone'), v('email'), v('Créneau'),
    v('Besoin'), v('Message'), v('Type'), v('Effectif'), v('Travailleurs handicapés'), v('Surcontribution'), v("Contribution estimée aujourd'hui"),
    v('Contribution avec le bon'), v('Économie année 1'), v('Économie 3 ans'), v('Source')]);
  const html = '<p><b>Nouvelle demande de rappel</b></p><table cellpadding="4" style="border-collapse:collapse">' +
    Object.keys(d).filter(k => k[0] !== '_').map(k => '<tr><td style="color:#5C6660">' + esc_(k) + '</td><td><b>' + esc_(d[k]) + '</b></td></tr>').join('') +
    '</table><p><a href="' + SpreadsheetApp.getActive().getUrl() + '">Ouvrir le suivi</a></p>';
  MailApp.sendEmail({ to: CFG.ALERT_TO, cc: CFG.ALIAS, subject: 'Demande de rappel : ' + v('Structure') + ' (' + v('Téléphone') + ')', htmlBody: html, replyTo: v('email') || CFG.ALIAS });
  // Accusé de réception au prospect, seulement s'il peut partir de l'adresse v.bonnel@ (alias « envoyer en tant que » de ce compte Gmail).
  if (/^\S+@\S+\.\S+$/.test(v('email')) && GmailApp.getAliases().indexOf(CFG.ALIAS) >= 0) {
    GmailApp.sendEmail(v('email'), 'Votre demande a bien été reçue - Les Quatre Saisons de Lozère', texte_(),
      { from: CFG.ALIAS, name: 'Valentin Bonnel - Les Quatre Saisons de Lozère', htmlBody: accuse_(d) });
  }
  return { ok: true };
}

function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

function texte_() {
  return 'Madame, Monsieur,\n\nNous avons bien reçu votre demande et vous en remercions. Je vous rappelle sous 24 heures ouvrées avec votre calcul détaillé.\n\n' +
    "Pour les employeurs concernés, l'attestation de valorisation délivrée par notre établissement vous exonère de la surcontribution pendant 3 ans si le montant HT engagé atteint l'objectif en vigueur.\n\n" +
    'Bien cordialement,\n\nValentin Bonnel\nDirecteur des programmations\nLes Quatre Saisons de Lozère - Entreprise Adaptée\n04 81 09 50 06\nv.bonnel@lesquatresaisonsdelozere.fr';
}

function accuse_(d) {
  const eco = d['Économie année 1'] && d['Économie année 1'] !== '0 €' ? '<p style="text-align:justify">Selon votre simulation, votre économie estimée la première année est de <b>' + esc_(d['Économie année 1']) + '</b>.</p>' : '';
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1C2620;max-width:600px">' +
    '<p>Madame, Monsieur,</p><p style="text-align:justify">Nous avons bien reçu votre demande et vous en remercions. Je vous rappelle sous 24 heures ouvrées avec votre calcul détaillé.</p>' + eco +
    '<div style="background:#e7f6ed;border-left:4px solid #009C40;padding:10px 14px;margin:14px 0;text-align:justify">Pour les employeurs concernés, l\'attestation de valorisation délivrée par notre établissement vous exonère de la surcontribution pendant 3 ans si le montant HT engagé atteint l\'objectif en vigueur.</div>' +
    '<p>Nos catalogues : <a href="https://lesquatresaisonsdelozere.fr/Catalogues/Catalogue%20General%202026.pdf" style="color:#009C40">Catalogue général 2026</a> - <a href="https://lesquatresaisonsdelozere.fr/Catalogues/Panier%20garnis%202026-2027.pdf" style="color:#009C40">Paniers garnis 2026-2027</a></p>' +
    '<p>Bien cordialement,</p>' +
    '<table cellpadding="0" cellspacing="0" style="font-family:Arial,Helvetica,sans-serif"><tr><td style="border-left:3px solid #009C40;padding-left:14px">' +
    '<div style="font-size:17px;font-weight:bold">Valentin Bonnel</div><div style="font-size:13px;font-weight:bold;color:#009C40">Directeur des programmations</div>' +
    '<div style="font-size:12px;color:#5C6660">Les Quatre Saisons de Lozère - Entreprise Adaptée</div>' +
    '<div style="font-size:12.5px">04 81 09 50 06 - v.bonnel@lesquatresaisonsdelozere.fr</div>' +
    '<div style="font-size:12.5px"><a href="https://lesquatresaisonsdelozere.fr/" style="color:#009C40;font-weight:bold">lesquatresaisonsdelozere.fr</a></div></td></tr></table></div>';
}

/* Chaque matin : rappel par mail des demandes encore « Nouvelle » depuis plus de 24 h. */
function relanceDemandes() {
  const s = SpreadsheetApp.getActive().getSheetByName('Demandes entrantes');
  if (!s || s.getLastRow() < 2) return;
  const d = s.getRange(2, 1, s.getLastRow() - 1, LEAD_COLS.length).getValues();
  const late = d.filter(r => r[1] === 'Nouvelle' && (Date.now() - new Date(r[0]).getTime()) > 24 * 3600 * 1000);
  if (!late.length) return;
  MailApp.sendEmail({ to: CFG.ALERT_TO, subject: late.length + ' demande(s) de rappel en attente depuis plus de 24 h',
    htmlBody: late.map(r => '<p><b>' + esc_(r[4]) + '</b> - ' + esc_(r[2]) + ' - ' + esc_(r[6]) + '</p>').join('') +
      '<p><a href="' + SpreadsheetApp.getActive().getUrl() + '">Ouvrir le suivi</a> (passe le statut à « Rappelé » pour ne plus recevoir ce rappel)</p>' });
}

/* Adresse du webhook à coller dans Allo et dans le site. */
function adresseWebhook() {
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  const url = ScriptApp.getService().getUrl();
  Logger.log('Allo : ' + url + '?key=' + key);
  Logger.log('Site : ' + url + '?src=site');
  return url;
}

