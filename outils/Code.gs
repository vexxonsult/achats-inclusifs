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
  ANN: 'https://api-lannuaire.service-public.gouv.fr/api/explore/v2.1/catalog/datasets/api-lannuaire-administration/records',
};

const DEPTS = (() => { const d = []; for (let i = 1; i <= 95; i++) if (i !== 20) d.push(String(i).padStart(2, '0')); return d.concat(['2A', '2B', '971', '972', '973', '974', '976']); })();
const TRANCHE = { '12': '20-49', '21': '50-99', '22': '100-199', '31': '200-249', '32': '250-499', '41': '500-999' };
const PUBLIC_NJ = { '7210': 'Commune', '7346': 'Communauté de communes', '7348': "Communauté d'agglomération", '7343': 'Communauté urbaine', '7344': 'Métropole', '7361': 'CCAS' };
const SECTIONS = { J: ['Information et communication', 30], K: ['Finance et assurance', 30], M: ['Conseil, ingénierie, activités techniques', 25] };

const COLS = ['Statut', 'Priorité', 'Cible', 'Structure', 'Type ou secteur', 'Effectif', 'Dép.', 'Commune', 'Standard',
  'E-mail de service', 'Maire ou président', 'Lien', 'SIREN', 'Ajouté le', 'Dernier appel', 'Résumé Allo', 'Rappeler le', 'Notes'];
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

/* ---------- Récolte (s'exécute par tranches de 5 minutes, chaque heure) ---------- */

function jobs_() {
  const j = [];
  DEPTS.forEach(d => j.push({ k: 'pub', d }));
  DEPTS.forEach(d => Object.keys(SECTIONS).forEach(s => j.push({ k: 'pri', d, s })));
  return j;
}

function recolter() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const next = Number(props.getProperty('NEXT_CYCLE') || 0);
    if (Date.now() < next) return;                         // cycle complet terminé : on attend lundi prochain
    let i = Number(props.getProperty('CURSOR') || 0);
    const jobs = jobs_(), t0 = Date.now();
    const known = knownSirens_();
    let added = 0;
    while (i < jobs.length && Date.now() - t0 < 4.5 * 60 * 1000) {
      const rows = jobs[i].k === 'pub' ? public_(jobs[i].d, known) : prive_(jobs[i].d, jobs[i].s, known);
      if (rows.length) { append_(rows); added += rows.length; }
      i++;
      props.setProperty('CURSOR', String(i));
    }
    if (i >= jobs.length) {
      props.setProperty('CURSOR', '0');
      const d = new Date(); d.setDate(d.getDate() + ((8 - d.getDay()) % 7 || 7)); d.setHours(3, 0, 0, 0);
      props.setProperty('NEXT_CYCLE', String(d.getTime()));
      props.setProperty('LAST_FULL', new Date().toISOString());
    }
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

function fetchJson_(url, tries) {
  for (let k = 0; k < (tries || 4); k++) {
    try {
      const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'prospects-4s/1.0' } });
      const c = r.getResponseCode();
      if (c === 200) return JSON.parse(r.getContentText());
      if (c === 400 || c === 404) return null;
    } catch (e) { /* réseau : on réessaie */ }
    Utilities.sleep(1500 * (k + 1));
  }
  return null;
}

function search_(params, maxPages) {
  const out = [];
  for (let p = 1; p <= (maxPages || 40); p++) {
    const q = Object.assign({}, params, { per_page: 25, page: p, etat_administratif: 'A' });
    const d = fetchJson_(CFG.RE + '?' + Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&'));
    Utilities.sleep(170);
    if (!d || !d.results || !d.results.length) break;
    out.push.apply(out, d.results);
    if (p >= (d.total_pages || 1)) break;
  }
  return out;
}

function elu_(r) {
  const ct = ((r.complements || {}).collectivite_territoriale) || {};
  const e = (ct.elus || []).find(x => x.fonction === 'Maire') || (ct.elus || []).find(x => /Président/.test(x.fonction || ''));
  return e ? ((e.prenoms || '') + ' ' + (e.nom || '')).trim() : '';
}

function annuaire_(sirens) {
  const out = {};
  for (let i = 0; i < sirens.length; i += 50) {
    const where = 'siren in (' + sirens.slice(i, i + 50).map(s => '"' + s + '"').join(',') + ')';
    const d = fetchJson_(CFG.ANN + '?limit=100&select=siren,telephone,adresse_courriel,url_service_public,pivot&where=' + encodeURIComponent(where));
    ((d && d.results) || []).forEach(r => {
      let tel = '';
      try { tel = (JSON.parse(r.telephone || '[]')[0] || {}).valeur || ''; } catch (e) { }
      const piv = r.pivot || '';
      const prev = out[r.siren];
      if (!prev || (/mairie/.test(piv) && !/annexe/.test(piv)) || (tel && !prev.tel)) {
        out[r.siren] = { tel, mail: r.adresse_courriel || '', url: r.url_service_public || '' };
      }
    });
  }
  return out;
}

function public_(dep, known) {
  const res = search_({ departement: dep, nature_juridique: Object.keys(PUBLIC_NJ).join(','), tranche_effectif_salarie: '12,21,22,31,32,41' });
  const fresh = res.filter(r => !known.has(r.siren) && (!(r.siege || {}).departement || r.siege.departement === dep));
  const ann = annuaire_(fresh.map(r => r.siren));
  const today = new Date();
  return fresh.map(r => {
    known.add(r.siren);
    const tr = r.tranche_effectif_salarie || '', nj = r.nature_juridique || '', s = r.siege || {}, a = ann[r.siren] || {};
    const prio = ({ '12': 40, '21': 30, '22': 20, '31': 15 }[tr] || 10) + ({ '7210': 20, '7346': 15, '7361': 10 }[nj] || 5) + (a.tel ? 5 : -20);
    return row_({ prio, cible: 'Public', nom: r.nom_complet, type: PUBLIC_NJ[nj] || nj, eff: TRANCHE[tr] || tr, dep, commune: s.libelle_commune || '',
      tel: a.tel || '', mail: a.mail || '', elu: elu_(r), lien: a.url || ('https://annuaire-entreprises.data.gouv.fr/entreprise/' + r.siren), siren: r.siren, today });
  });
}

function prive_(dep, sec, known) {
  const res = search_({ departement: dep, section_activite_principale: sec, tranche_effectif_salarie: '12,21,22,31' });
  const year = new Date().getFullYear(), today = new Date();
  return res.filter(r => {
    const nj = r.nature_juridique || '';
    return !known.has(r.siren) && !/^[7-9]/.test(nj) && (!(r.siege || {}).departement || r.siege.departement === dep);
  }).map(r => {
    known.add(r.siren);
    const tr = r.tranche_effectif_salarie || '', c = r.complements || {}, s = r.siege || {};
    let prio = SECTIONS[sec][1] + ({ '12': 25, '21': 20, '22': 15, '31': 10 }[tr] || 0);
    if (tr !== '12' && !c.egapro_renseignee) prio += 10;
    if (c.est_achats_responsables) prio += 5;
    if (c.est_ess || c.est_siae) prio -= 30;
    if (Number((r.date_creation || '1900').slice(0, 4)) > year - 5) prio -= 15;
    const q = encodeURIComponent((r.nom_complet || '') + ' ' + (s.libelle_commune || '') + ' téléphone standard');
    return row_({ prio, cible: 'Privé', nom: r.nom_complet, type: SECTIONS[sec][0], eff: TRANCHE[tr] || tr, dep, commune: s.libelle_commune || '',
      tel: '', mail: '', elu: '', lien: 'https://www.google.com/search?q=' + q, siren: r.siren, today });
  });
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
  const fresh = data.filter(r => r[C['Statut']] === 'À appeler' || r[C['Statut']] === '')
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
  s.appendRow([new Date(), 'Nouvelle', v('Nom'), v('Fonction'), v('Structure'), v('Code postal'), v('Téléphone'), v('email'), v('Créneau'),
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

function diagnostic() {
  const urls = [CFG.RE + '?q=oyonnax&per_page=1', CFG.RE + '?departement=01&nature_juridique=7210&per_page=2&page=1'];
  urls.forEach(u => [{}, { headers: { 'User-Agent': 'Mozilla/5.0' } }, { headers: { Accept: 'application/json' } }].forEach(o => {
    try { const r = UrlFetchApp.fetch(u, Object.assign({ muteHttpExceptions: true }, o)); Logger.log(r.getResponseCode() + ' ' + r.getContentText().slice(0, 80)); }
    catch (e) { Logger.log('ERR ' + e); }
  }));
}
