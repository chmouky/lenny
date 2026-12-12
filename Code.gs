/**
 * Bar-Mitsvah de Lenny — réception des réponses (RSVP)
 * ------------------------------------------------------
 * 1. Collez ce fichier dans Extensions > Apps Script d'un Google Sheet vide.
 * 2. Exécutez la fonction « installer » une fois (autorisez l'accès).
 * 3. Déployer > Nouveau déploiement > Application Web
 *      Exécuter en tant que : Moi   |   Accès : Tout le monde
 * 4. Copiez l'URL qui finit par /exec et envoyez-la à Claude.
 *
 * Onglet « Invités » (facultatif) : collez-y la liste copiée depuis la page
 * « Envoi des invitations ». L'e-mail du soir listera alors qui n'a pas répondu.
 */

const EMAIL_RECAP = 'chmtoledano@gmail.com';
const HEURE_RECAP = 21;              // heure de l'e-mail quotidien (heure de Paris)
const SECRET = 'fa6f36f5689dd1ea0fdbe97a3aa0aa06';         // même clé que la page d'envoi — ne pas modifier
const FEUILLE = 'Réponses';
const SYNTHESE = 'Synthèse';
const INVITES = 'Invités';
const ENTETES = ['Reçue le', 'Invitation', 'Nom saisi', 'Téléphone', 'Téfilines', 'Téf. adultes', 'Téf. enfants',
                 'Soirée', 'Soirée adultes', 'Soirée enfants', 'Mot pour Lenny', 'Modifiée', 'ID', 'Lien'];
const ENTETES_INV = ['ID', 'Nom', 'Téléphone', 'Invité à', 'Adultes max', 'Enfants max'];
// colonnes (base 0) de l'onglet Réponses
const C = { recue: 0, inv: 1, nom: 2, tel: 3, t: 4, ta: 5, tc: 6, s: 7, sa: 8, sc: 9, msg: 10, modif: 11, id: 12, lien: 13 };

/* ---------- Installation (à lancer une fois) ---------- */
function installer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Europe/Paris');
  const entete = (sh, cols) => sh.getRange(1, 1, 1, cols.length).setValues([cols])
    .setFontWeight('bold').setBackground('#001038').setFontColor('#ffffff');

  const sh = ss.getSheetByName(FEUILLE) || ss.insertSheet(FEUILLE, 0);
  entete(sh, ENTETES);
  sh.setFrozenRows(1);
  sh.setColumnWidth(2, 190); sh.setColumnWidth(3, 170); sh.setColumnWidth(11, 320);
  sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange('L:L').setNumberFormat('dd/MM/yyyy HH:mm');

  const inv = ss.getSheetByName(INVITES) || ss.insertSheet(INVITES, 1);
  entete(inv, ENTETES_INV);
  inv.setFrozenRows(1);
  inv.setColumnWidth(2, 200);
  inv.getRange('C:C').setNumberFormat('@');

  const sy = ss.getSheetByName(SYNTHESE) || ss.insertSheet(SYNTHESE, 2);
  sy.clear();
  const R = "'" + FEUILLE + "'!", I = "'" + INVITES + "'!";
  const lignes = [
    ['Synthèse en direct', ''],
    ['Familles invitées (onglet Invités)', '=COUNTA(' + I + 'A2:A)'],
    ['Familles ayant répondu', '=COUNTA(' + R + 'A2:A)'],
    ['Familles invitées sans réponse', '=SUMPRODUCT((' + I + 'A2:A<>"")*(COUNTIF(' + R + 'M2:M,' + I + 'A2:A)=0))'],
    ['', ''],
    ['MISE DES TÉFILINES — jeudi 8 avril, 8h30', ''],
    ['Familles présentes', '=COUNTIF(' + R + 'E2:E,"Oui")'],
    ['Familles absentes', '=COUNTIF(' + R + 'E2:E,"Non")'],
    ['Adultes', '=SUM(' + R + 'F2:F)'],
    ['Enfants', '=SUM(' + R + 'G2:G)'],
    ['Total personnes', '=B9+B10'],
    ['', ''],
    ['LA SOIRÉE — dimanche 11 avril, 19h30', ''],
    ['Familles présentes', '=COUNTIF(' + R + 'H2:H,"Oui")'],
    ['Familles absentes', '=COUNTIF(' + R + 'H2:H,"Non")'],
    ['Adultes', '=SUM(' + R + 'I2:I)'],
    ['Enfants', '=SUM(' + R + 'J2:J)'],
    ['Total personnes', '=B16+B17']
  ];
  sy.getRange(1, 1, lignes.length, 2).setValues(lignes);
  sy.getRange('A1').setFontSize(14).setFontWeight('bold');
  [6, 13].forEach(r => sy.getRange(r, 1).setFontWeight('bold').setFontColor('#1d5fd6'));
  [11, 18].forEach(r => sy.getRange(r, 1, 1, 2).setFontWeight('bold'));
  sy.setColumnWidth(1, 320);

  const vide = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1');
  if (vide && vide.getLastRow() === 0) ss.deleteSheet(vide);

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'rapportQuotidien')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rapportQuotidien').timeBased()
    .everyDays(1).atHour(HEURE_RECAP).inTimezone('Europe/Paris').create();

  PropertiesService.getScriptProperties().setProperty('dernierRapport', String(Date.now()));
  rapportQuotidien(); // e-mail de test immédiat
}

/* ---------- Lien personnel : vérification ---------- */
// format : i-<id>-<e><a><c>-<nom en hex>-<signature>
function lireLien_(g) {
  const m = /^i-([a-z0-9]{4,12})-([123])(\d)(\d)-([0-9a-f]{0,200})-([0-9a-f]{12})$/.exec(String(g || ''));
  if (!m) return null;
  const charge = m[1] + '-' + m[2] + m[3] + m[4] + '-' + m[5];
  const sig = Utilities.computeHmacSha256Signature(charge, SECRET)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('').slice(0, 12);
  if (sig !== m[6]) return { invalide: true };
  const octets = (m[5].match(/../g) || []).map(h => { const v = parseInt(h, 16); return v > 127 ? v - 256 : v; });
  const nom = octets.length ? Utilities.newBlob(octets).getDataAsString('UTF-8') : '';
  return { id: m[1], e: +m[2], a: +m[3], c: +m[4], nom: nom };
}

/* ---------- Réception d'une réponse ---------- */
// Envoi depuis la page (en arrière-plan) : renvoie du JSON
function doPost(e) {
  let p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (_) {}
  const r = enregistrer_(p);
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

// Secours : envoi par lien (ouvre une page « Merci »)
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.nom) return page_('Bar-Mitsvah de Lenny', '<p>Merci d\u2019utiliser le lien de l\u2019invitation pour répondre.</p>');
  const r = enregistrer_(p);
  const det = (v, a, c) => v === 'Oui'
    ? 'Présent(s)' + (a ? ' · ' + a + ' adulte' + (a > 1 ? 's' : '') : '') + (c ? ' · ' + c + ' enfant' + (c > 1 ? 's' : '') : '')
    : 'Absent(s)';
  const corps =
    '<p class="big">Merci ' + esc_(r.inv || r.nom) + '&nbsp;!</p>' +
    '<p>' + (r.maj ? 'Votre réponse a bien été mise à jour.' : 'Votre réponse a bien été enregistrée.') + '</p>' +
    '<div class="box">' +
    (r.t !== '—' ? '<div class="h">Mise des Téfilines</div><div>' + det(r.t, r.ta, r.tc) + '</div>' : '') +
    (r.s !== '—' ? '<div class="h">La Soirée</div><div>' + det(r.s, r.sa, r.sc) + '</div>' : '') +
    '</div><p class="small">Pour modifier votre réponse, revenez sur votre invitation et renvoyez-la.</p>';
  return page_('Merci !', corps);
}

function enregistrer_(p) {
  if (!p || !p.nom) return { ok: false, erreur: 'nom manquant' };
  const L = lireLien_(p.g);
  const perso = L && !L.invalide;
  const maxA = perso ? L.a : 10, maxC = perso ? L.c : 10;
  const invT = perso ? (L.e & 1) > 0 : true, invS = perso ? (L.e & 2) > 0 : true;
  const ev = (inv, v) => !inv ? '—' : (v === 'oui' ? 'Oui' : 'Non');

  const r = {
    inv: perso ? propre_(L.nom, 80) : '',
    nom: propre_(p.nom, 80),
    tel: propre_(p.tel, 30),
    t: ev(invT, p.t), s: ev(invS, p.s),
    msg: propre_(p.msg, 1000),
    id: perso ? L.id : propre_(p.id, 40),
    lien: perso ? 'Personnel' : (L && L.invalide ? '⚠ Lien modifié' : 'Générique')
  };
  r.ta = r.t === 'Oui' ? nb_(p.ta, maxA) : 0;
  r.tc = r.t === 'Oui' ? nb_(p.tc, maxC) : 0;
  r.sa = r.s === 'Oui' ? nb_(p.sa, maxA) : 0;
  r.sc = r.s === 'Oui' ? nb_(p.sc, maxC) : 0;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  r.maj = false;
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FEUILLE);
    const n = sh.getLastRow() - 1;
    const data = n > 0 ? sh.getRange(2, 1, n, ENTETES.length).getValues() : [];
    const cle = s => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, '');
    let idx = r.id ? data.findIndex(d => d[C.id] === r.id) : -1;
    if (idx < 0 && !perso) idx = data.findIndex(d => !d[C.inv] && cle(d[C.nom]) === cle(r.nom));

    const ligne = [new Date(), r.inv, r.nom, r.tel, r.t, r.ta, r.tc, r.s, r.sa, r.sc, r.msg, '', r.id, r.lien];
    if (idx >= 0) {
      ligne[C.recue] = data[idx][C.recue];
      ligne[C.modif] = new Date();
      sh.getRange(idx + 2, 1, 1, ENTETES.length).setValues([ligne]);
      r.maj = true;
    } else {
      sh.appendRow(ligne);
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true, maj: r.maj, inv: r.inv, nom: r.nom, t: r.t, ta: r.ta, tc: r.tc, s: r.s, sa: r.sa, sc: r.sc, lien: r.lien };
}

/* ---------- E-mail du soir ---------- */
function rapportQuotidien() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const depuis = Number(props.getProperty('dernierRapport') || 0);
  const sh = ss.getSheetByName(FEUILLE);
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, ENTETES.length).getValues() : [];

  const tot = { f: rows.length, tO: 0, tN: 0, ta: 0, tc: 0, sO: 0, sN: 0, sa: 0, sc: 0 };
  rows.forEach(d => {
    if (d[C.t] === 'Oui') { tot.tO++; tot.ta += +d[C.ta] || 0; tot.tc += +d[C.tc] || 0; } else if (d[C.t] === 'Non') tot.tN++;
    if (d[C.s] === 'Oui') { tot.sO++; tot.sa += +d[C.sa] || 0; tot.sc += +d[C.sc] || 0; } else if (d[C.s] === 'Non') tot.sN++;
  });

  const invSh = ss.getSheetByName(INVITES);
  const ni = invSh ? invSh.getLastRow() - 1 : 0;
  const invites = ni > 0 ? invSh.getRange(2, 1, ni, ENTETES_INV.length).getValues().filter(d => d[0]) : [];
  const repondu = new Set(rows.map(d => String(d[C.id])));
  const attente = invites.filter(d => !repondu.has(String(d[0]))).sort((a, b) => String(a[1]).localeCompare(String(b[1]), 'fr'));

  const quand = d => Math.max(new Date(d[C.recue]).getTime() || 0, d[C.modif] ? new Date(d[C.modif]).getTime() : 0);
  const nouvelles = rows.filter(d => quand(d) > depuis).sort((a, b) => quand(b) - quand(a));
  const nomDe = d => d[C.inv] || d[C.nom];
  const toutes = rows.slice().sort((a, b) => String(nomDe(a)).localeCompare(String(nomDe(b)), 'fr'));

  const pres = (v, a, c) => v === 'Oui'
    ? '<b style="color:#1d5fd6">Oui</b> · ' + a + ' ad.' + (c ? ' + ' + c + ' enf.' : '')
    : v === 'Non' ? '<span style="color:#9aa3b8">Non</span>' : '<span style="color:#c3c8d4">non invité</span>';
  const petit = t => '<br><span style="color:#8a93a8;font-size:12px">' + t + '</span>';
  const tableau = list => list.length ? '<table cellpadding="8" style="border-collapse:collapse;width:100%;font-size:14px">' +
    '<tr style="background:#001038;color:#fff;text-align:left"><th>Nom</th><th>Téfilines</th><th>Soirée</th><th>Mot pour Lenny</th></tr>' +
    list.map(d => '<tr style="border-bottom:1px solid #e3e8f4"><td><b>' + esc_(nomDe(d)) + '</b>' +
      (d[C.inv] && d[C.nom] && d[C.nom] !== d[C.inv] ? petit('saisi : ' + esc_(d[C.nom])) : '') +
      (d[C.tel] ? petit(esc_(d[C.tel])) : '') + (d[C.modif] ? petit('modifiée') : '') +
      (d[C.lien] !== 'Personnel' ? petit(esc_(d[C.lien])) : '') +
      '</td><td>' + pres(d[C.t], d[C.ta], d[C.tc]) + '</td><td>' + pres(d[C.s], d[C.sa], d[C.sc]) +
      '</td><td style="font-style:italic">' + esc_(d[C.msg]) + '</td></tr>').join('') + '</table>'
    : '<p style="color:#8a93a8">Aucune.</p>';

  const carte = (titre, sous, O, N, a, c) =>
    '<td style="background:#001038;color:#fff;padding:16px;border-radius:10px;width:50%;vertical-align:top">' +
    '<div style="font-size:12px;letter-spacing:2px;color:#8fc0ff">' + titre + '</div><div style="font-size:11px;color:#b9c9f2">' + sous + '</div>' +
    '<div style="font-size:30px;font-weight:bold;margin:8px 0 2px">' + (a + c) + ' pers.</div>' +
    '<div style="font-size:13px;color:#dbe6ff">' + a + ' adultes · ' + c + ' enfants<br>' + O + ' familles oui · ' + N + ' non</div></td>';

  const html =
    '<div style="font-family:Helvetica,Arial,sans-serif;max-width:680px;margin:auto;color:#14182b">' +
    '<h2 style="margin:0 0 4px">Bar-Mitsvah de Lenny — point du ' + Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM/yyyy') + '</h2>' +
    '<p style="margin:0 0 16px;color:#5a6480">' + tot.f + (invites.length ? ' / ' + invites.length : '') + ' famille' + (tot.f > 1 ? 's ont' : ' a') + ' répondu · ' +
    nouvelles.length + ' nouvelle' + (nouvelles.length > 1 ? 's' : '') + ' réponse' + (nouvelles.length > 1 ? 's' : '') + ' depuis le dernier point</p>' +
    '<table cellspacing="8" style="width:100%"><tr>' +
    carte('MISE DES TÉFILINES', 'jeudi 8 avril · 8h30', tot.tO, tot.tN, tot.ta, tot.tc) +
    carte('LA SOIRÉE', 'dimanche 11 avril · 19h30', tot.sO, tot.sN, tot.sa, tot.sc) +
    '</tr></table>' +
    '<h3 style="margin:22px 0 8px">Nouvelles réponses</h3>' + tableau(nouvelles) +
    (invites.length ? '<h3 style="margin:26px 0 8px">Pas encore répondu (' + attente.length + ')</h3>' +
      (attente.length ? '<p style="font-size:14px;line-height:1.7">' + attente.map(d => esc_(d[1]) + (d[2] ? ' <span style="color:#8a93a8">' + esc_(d[2]) + '</span>' : '')).join('<br>') + '</p>'
        : '<p style="color:#1d5fd6">Tout le monde a répondu&nbsp;!</p>') : '') +
    '<h3 style="margin:26px 0 8px">Toutes les réponses</h3>' + tableau(toutes) +
    '<p style="margin-top:20px;font-size:12px;color:#8a93a8"><a href="' + ss.getUrl() + '">Ouvrir le Google Sheet</a></p></div>';

  MailApp.sendEmail({
    to: EMAIL_RECAP,
    subject: 'Lenny · ' + tot.f + ' réponses · Soirée ' + (tot.sa + tot.sc) + ' pers. · Téfilines ' + (tot.ta + tot.tc) + ' pers.' +
             (nouvelles.length ? ' (+' + nouvelles.length + ')' : ''),
    htmlBody: html,
    name: 'Invitation Lenny'
  });
  props.setProperty('dernierRapport', String(Date.now()));
}

/* ---------- Outils ---------- */
function propre_(v, max) {
  let s = String(v || '').replace(/[\u0000-\u0009\u000B-\u001F]/g, '').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // évite qu'un texte soit lu comme une formule
  return s;
}
function nb_(v, max) { const n = parseInt(v, 10); return isNaN(n) ? 0 : Math.max(0, Math.min(max, n)); }
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
    .replace(/\n/g, '<br>');
}
function page_(titre, corps) {
  const html = '<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8">' +
    '<link href="https://fonts.googleapis.com/css2?family=Nunito+Sans:wght@300;400&display=swap" rel="stylesheet">' +
    '<style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#000a2a;' +
    'color:#eef4ff;font:300 17px/1.6 "Nunito Sans",system-ui,sans-serif;padding:20px;box-sizing:border-box;text-align:center}' +
    '.c{max-width:460px;width:100%;padding:36px 24px;border:1.5px solid rgba(61,139,255,.85);border-radius:3px;background:#001038;' +
    'box-shadow:0 0 6px #3d8bff,0 0 18px rgba(61,139,255,.45),inset 0 0 6px rgba(61,139,255,.5)}' +
    '.n{display:block;width:min(100%,300px);height:auto;margin:0 auto 14px}' +
    '.big{font-size:20px;letter-spacing:.14em;text-transform:uppercase;font-weight:400}' +
    '.box{border:1px solid rgba(143,192,255,.4);border-radius:12px;padding:12px 16px;margin:18px 0;text-align:left}' +
    '.h{font-size:12px;letter-spacing:.25em;text-transform:uppercase;color:#8fc0ff;margin-top:8px}.small{font-size:14px;color:#b9c9f2}</style></head>' +
    '<body><div class="c"><img class="n" alt="Lenny" src="data:image/webp;base64,' + IMG_LENNY + '">' + corps + '</div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(titre)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Image « Lenny » du carton ---------- */
const IMG_LENNY = 'UklGRoBeAABXRUJQVlA4IHReAACQSwGdASo/Ap8BPj0ejESiIaESa7UUIAPEsTd6F149NRH3VtkJlnP/b83yu/4X+2/5L/p/3L3F/8X7bvYjov/l/578p/e980/fv+f/hfyc+V3+o/53+C91/8i/xf/b/0H76fQJ/FP5r/xP7f/o/2s+KP9qPhB/bf9F/0f2H+EP9e/t//B/wX76fMB/zP+T/p/f1/YP9t/1P8Z/s/kA/qP91/9H5//Gf7I37p+wH+2n/u/6Pu0f6b/1/5//Uf///u/ZZ+zP/f/xv+o////j+w3+hf2X/lftF//f+V9AH7///r3AP+T////l7gH/R9afwP/5+h34d9yPEf8P+ufxP9x/bH++9SuI18i/G/7L+7fun8IfvU/ufkz+NeIR+M/yX/Cf1j9zP778HM7Nw176/aP+L/l/y0+Hqg54b9gD84ONvoBfqX1Xf6f/4/7fz3foP+h/9v+t+Az+bf3L/q/5DtW/uj///dXJLBX2LEvmGrAJf2cvRZVX0H7wYyXNwUbagBZXCha377e8irevMDUi+f6iipHGnWGDrzi1FG784dJkSPpbuV3ARyK5dpGSCwaVMHtmvIKY/7Glg3m4es1sUI07RDK+iXUUsxDVoW1jqtdH8WOszJ6qr9kVHGrcM9xM7UyvnyriGGIcaNH4FR0pXDQx+tpCINb9YR+DnlLsDYZgv/07Dv/p34e/HCoElQLChrHjHn8G+0gtN1GTAtH893z7DjhyrRXwGPDrcTFDwuZg5u+RkUg2tctD/4b6DTuYAgW7S70Vf/+e5XEP+9NDvJtT1gJgdznVUfoNRB9pRx6H5tBEnED1mmNR2cQsQ3SGqMfiywVwLvD0KoBzrzv1LgmEvJveIDGa0dRG1FSpC6eivVl8AXhKTOtHnAg9ZlFyJl95MLZzAkFGq/QpKHMcBG6CmQ/qJQvkBSKD8/HcJS7GOTpVu35Wus3GSyUMfQQCI2VSChW3z1wJTRK5t4RJ3gfuNkxN5AoZLVzk1aGDPNcR4r4YWI+JmqoAKpRY7DJNEeSHH8OIQp1dnDg69qPa2mgXpiP/ws3fWPzOlvjS8E3skCxVUaM6xfJIzFUj5G6vIxuB0cADtImvxnZaQnNHN7UsaGLLubU2/av5hqMTJislul1nIsdHdcxjW+AjbCB3czAOyR9vHd8MseugCiWguOUPyJqmPU6zhkUB7xPqSSlZo3Jg+GGjeuSYJJV5e58LWGQ8FpqGT4R44Epb4PYduXSctivl8D1dLjhRYcz6O7UXHo/rKyAuColEepYI8SHdPjtkdiQh2s93MGZJvwF3g1IM19ap6grZyfvVgjrxp6kFXkA5u6Cznxkl7wQELu647a52I/GCIyrd/x5g++OsPsb11HXg0BTEqh6SXqBTkLh8jqcexIRH8b39KZVeQPHa4b/ivyV6bdnrFDxLodXSUH0LK8DSGdcpc4fK8wxFDyh9NV8eH2ulwLLsHZVBfFV9hGEwhm8GvhKLXjT+Rcd9VZvsaV67vAv9i5BqRrB4wyKI4W1lJVLVQi7N/mvJWdiLTNlm/6LWscg4EdNy/JuCKV/zV9+YX6z4lPy5RkBvI1qPR1BOFvHGXVNBhgcuKpjFTSqeDYAtrwwkmCE8aK7n/w9OtVMnq0fy9efZh349EskNRqcZS0gL6JsUvooMdBaoE2aM9rYW8R85i4RW/B1Es3F4UfrTZnX8sPUxWzmWPUHciFqosq7hQloCq+GAzVN9Dmx8saa4MqaBCOxfUXZIvJuESZIJcgaboAXQ21G2nlRwGH0FUSHWG1+eD4hoDyd7/nC1kPEv/xIYlRtt51CwLatQ2uAiCipxLbHbp7t2B5af8CjYaZnE3am5662q5wRD6GuUMRony8tR2T1FjHOWPMA6TVSRHqry4YFzAYoIRPhPUKUthfNExlry5ULxYH0aya7dCgPbKaicyMDfkye1vMJxm599IE5Ly1Rvx/uqVRy5ZkblszH43IrzaFazakLmQiv3FTWYFto6Qzkrq7w/5XT7xfiOMNhHqS+YHPmomsIsUdSNRD4XWrhUwErJcTwmbz2SqM3NUBOwL/OtvySapzlKsn5JnueT6WwCEDXjxC1FluIZyIr3HQT+R5YCt3Mvw7C87xcvMfnRNMZUh/G41nv6r7gKlnb3mCaP2IjfwNBwE+X+rMur/ayZw/vkMBUzfs9se+62XivyR+cclfAJ44OaNVjKcUvIXx5ngtxMgekXW2Mpm/zT7TlApyMwyyxBQTQRofYdDmppbXV7r85CShtmj0e/VDniASFlpoZdTLXCiGVfseBiuDT3kr8LTHoInLdU6wfmKsM+EGCMt/BJjZ61f+8lN/OaWqeD6IbmmECalXXOz1rG5SVMn4XmquYcUNM0/OTs2wqvCLgP2sERLeMvuKtojQd13NTuVmtBx2tB0T19prrhfHmknGOyfQPMRoCW4ZRWnircqCVfxosBVhHC7qWjBIOqPKRZkPBQOr1gLPryWqX8pP/h/sCI7//ZH9hOjK79/OXfBTf+KY36yU6na2ROKOPv76AeANhNPkQ0bULLO60bUQz3114iFD+cek0njUTHUEjGVfhK2fUq4Bz0sAK5g47cAQZdAL7Iil8nqKVU9i6dlvXh7BcuB6fWoDeIBuOdio44QdFEOFiSPvXFWCWmbgz9USjes7VREP+0VDZoW1uPDnns2H9G/vqoGigmxURyC5SsdEpBy/18alfi7PbWDtoCesPccU78meoavK2C01pto2Kvq9Y6ic1RCFL8iDv1C6TKF//clHDXwao81sSZIBfGC71vfIPCogAM8DXCjMTj+ZFG/2Kun2UYXkMdfgjjrHzP6zUqQVxVJBoxdn93zh0mQDhfRY9u2l6i6sAvXAfcnVbUkLBKsqkJ6jlEq++ZI8Yfu2isdEPfttPZf0YnP+tuxqz3bMsy/x82MJIwlCTjAUgAmTtzNO5Xt9DvcbQr8u2qDNQyvxHYqfnyk8PavAXQN2+ebF1lF5Uk1c4+jEJl/xWZtEPSlvmcJGTSlrEuCC8tyHeY8u7xF8AdoP8ML8G9DbBtLrje5g8vhwMwOdMXKcnKUyZntksYpdiAo92C2UuxPu75lKDA++g8YdZRKdpTr9CCXIxdfC2lSfYOhZ7JhYrYKMK5w3VzfhjfwT343v2soIPudufF9J78hR6lzLfjm1l7ph4s8g8wueUwUaD+Y8ojBnL+s8nabKHuMJT30ODB7h97erd9LH8bYLuxYLa65MeU0i9AGG9xUEqeaCvCqI11eEVwO9c61Zh86ISWqVxrkrQ1dMIE6sJqyHGij8NQsdpPfIKLCMfJAyH/0XyzxzW7HInBflTHUR5zIO7XMGi+W9dYpJrJSnFUjZ31nypHcDSXAO/0AWyhuOAH/i8aXFcpj48PrfivxPmhpuXg5YGNacCduutw+9JPqD+LDl+ivylP/okVp1LpwLIScJg4ZOXCRIDvYVI8LbuCWNlfIOzhqI8OsNHy1qYAT4fjCPNB4EL778r9hY5ecgCw6GOEMV9AGMA8pL1mejO0WIo0/6k9PfGe7paesmsYECty1IAA/vwZF//hyf2r/wfx7/4d2VzQJR1z6i/r61Jn/l1YDMM5UJecF98wDzBdBOwFON8BjktC3O+Ruu+r5jtfwb9XO22+yZ6IhhMzgOgfHR04yEYRen8x51rxUkHGeZk7We8Y5aohpQ+x6zgZTcmv4V0OKse0fWAT5my9fmnNJMD/nytIROH00p6lrkeYSFB0NONRzfWBDv7ADgZln7Fgldus11BATPT4/Vs/S1TtQoSR1TpuFdwACCDYxpEGW0vZ7KOsLr3pQHsi5dEyOCntd8L4pZWNCgKLWDTukBG4HXU+lh1G0E4BHeLKDqTrCnkd2QOmqGejmsoUC+aM3QeKxFqBY/InSUopYiugWeEV/8SPTdpJyQclsQVulEMOJnD5f/KT/fOsL0gvMDxaTO6k9n3dZmABbpLWpvX3Q+n2SD+MNLBkuZxes645BsP0uPmwJ4fj8gGTuKoaLlhg7PztpIYNWw+cnm84nwSlzz07SI9IxuoyLklx0QPPzRA465crDh3ZQEeXT6ukm7xlR/bthe8XkSHjr3td2uhkhBfqe/BR4rA8P+KF3I79GPCjUYEPqCGJvxbYrN8RYk/y9zxnlD/rbpb9a0wFULNoRCCw/uOm5DWf7/PDHPtrKY0IH8dfy7oVuVcggRDOM4oFI/w3DPc2a4dpDqmw81CA0FsRQA6qkGe9W8b243hab2FKPmdjswsmqImK/rZrhsbQY/+1jVkCZzlmQR4Ev15dn9BkA8k4R1wBuqPO0jIUJD29t0/23nn84KsY29X11qmw809EmQaNWtGeOkXTmR/FFDMGvKkoePPLj4J144SCnfliLntLr4WUbIG8keuvIn07xb8LxY8KLcFYLt2UVDi9bu+R3JTP8min6Iih79hdxW0OVUMGBWNhue982OSX7TPLNrsSjM6CY3WzcfVg0D9H8XV3qXPIBDTwJNDWaidxBIjqlBYwijl7iheqQqoT/ykzwoq8zs5VJw/ZjnAFoV8GgNNNDHfcm7x+zzeSGcSVSPxThfy1qtga1V8gobupIyTvWxocJ3qCQQgRRqy69aIOniwTrb2mm5yDS6hH/YsaRiPOWH9j/3wfPcejEv5uEwPd/6hMPLT0AcuFJYAZC9SCV2WK+2GkREGjd+h5dkw66CQvvAfGJEGMszSSSRmaDWvgckwRUkNaGRs0KWHsL8HDUN5GHlIgG0kcGKhhB/HSy7P6QLGuMAAI8xK+dx2G1w909iG1OurRDLbMOh3nCrRA0OMu+oBEmRAwYtnDQ3UOHLfjcSopPX9j8jy+/d6PR4zQjR/43u+RmZ0Na8afgHSs1cNFwoa7TBjXRSL9yaZIsUwLYN37eUxXitgyvRe2UUqTAaZg3d+kPKR5kX+Lrx39IXKKsJIkVtO+bTPm5qdmfOd8d17/P4fUKHUzd60Rnlb/KtkLeaNDD8jDwpR1Iq7cgg11qch1CFWRnj16feEAZO7D7xN1Oc7s4aqZu+FpZi0ZHGa3ztCVBSB7LCf3okQOy0duz6MDZHPW1SrkuNXWVgG8KPK7eZG2nCxYNs6wzGgn/bi030SAbozQj93r1cKQRQRE/vUjIVzEYDZ+wZXJ6VjN5LA8TnfJIPYxdf7p4G8diU9qhJbLSAd5btEsUscJ2YafD56Xrk9bZ+FldHEphR19AYwhqTwBVELLuSwhu2MiBZwlap3uCVSAWWns3Z5e4rfPJOYLqMFzfkB2Cio/VvJUQy0o827UzxzKvEHpFgJhsBote1fnTwHKP9hqmYBnAqGxUMIwmC/pK6zIoNV/ZomOQ50RC3ptHArKCWf8OvT+iVp3MGW2bB14Jmtso2N4u+y8Uxqv3w+pvcayr0wuQoguysPdHmPazlC3HgYnDV0qQrR4O1ShJYU0nkxLWpQyM6XICva3WpuE7bsxv5rj+BLY5/7g93MgCUHkeJaHQwmx/OVh+dedgYAAMMU9+LERS/4Lff6i/1zswcyhV20YSewPoqyp4skQtx7iEuKrhBCnlw3St/vkTWXa8MMjT2VLYHAjXzoTYvr6UdSByb1cKS9Rk5EJt4gjarqEhDEkctTUJybjHKOJn27MbyzY2Ulc/kC+SRDf58g2kQpmwey/DUnjfN7Ap0IIMZHrh7cv98kWBXIOeelc22W367dTffX22Q3CJDWz+GaXC7G1d6GP1lRxyeLACD/MyafCU9PCReFlq8X1ZcEsfo1giMrbDezx5k3k8/++SrcceOQrogSACNRg9/yA6d044t5LmPxiSP5gjOcpAEGVeHX76vqOwoTBx/DTKPgm04wODsmZiewAJJLDiWoVJIm9H/ngWkPNpmid+kyzyo5A1jxHYDtoRVgYjEGb7J3lS/axrMONW/eDB1iXoMClaxNutVDuz94j8WF7P54m1S7MaIAEdZLqa1+63EnKCLjlNcIZnAWs21kF96pYo6Oz6+2KhEt1ij7fi5H7lnXe9GTG2J6tdBrnI4i4vTR2Jo5uUDx/7g1vfQoF3Ef9bpwcZ91OxXxqEygjqqxi7ZP7DoF5/l+v53188YIsbiDKuSCRNlP1muEIIlRL7TSn+KlVIsDyQ5E/y+PZO9l4T6WGm1gLHMwireXsNCFd4+n3Hb9OvpRvlbsMxK9UycDEsZWOgZhBnd4rpI7YGgjmFy6EJ24acDBHhUCKEXamkVRR+BmR87F3VftTsvtA84ezpfa6IhjqPiZ3ze6EmWFEEcdUhrCAyhYz1X1SeO6oj8Oe6Q37o9RYGqbdfk6R6qfBnArulPpzqLqiX8Kror01Z5gLEkvoWcAdcoV8L2nWQlmszudMxAAAC9n9gXPwJUKJUHbKjcIsxz2MTd9eW1G9zY0QUxKm9QjMH0Als+UzZmxeyO2oONzEc27prmxr+wIEH+ZkAzSuHikfiIxqJKQ/1rI4KbOoEL8XGQjEawgrXmvTlboelJA59xzzCeFkF+6e/U9IRhOU8JzmiMwg74QKPgWqFbwVZZbAdP2JJYbZYk47xBrJ/Nx6ipC4FKCaIb2fHtsLm25/HthNUkpMTVMSeDWu8cC88X5Ql+nrzsPkL3H6MYTGdUQjnfH6ahoy6LN15ZLrG1AW2nHdqOWfUYWlP28zBU0OHKPE0K1mtUJ/PvfNI3ZXjfzGM+tFKZAoFmtJAoFpNohfUjrTIocUFxy0ekI0hSfvUQdAVTrb5Utk7oJXy4sRfRfakJUkp2WhJqCisYvwvFRBNFW8DmXvDC3p4dziPWS2MXvpf4osUtlBn4jeFQZFOPboJU6nyJ4EDQHf/5f7XrmoXIVikM9Sp6C4q8t8vRSTvrqCdXFECAw4AC9ARWd31Q+cu3SwIaucgJC33H+mgfGj4ijWuRVnKn6e3gmiX2hsm8FesdQPqLr1FTgoO9jnbUhDaa4FpRCrM2YrCCCzYRnoIjVhuW8Qx0WLJzWCEHQ2oBi0xxDtJK/YORMHeAACcn7N5NKczcLa9PGP3FpBWffr3DRJQSJdCUA2Bpd05wrnZ9sUCZzP3gKObLw0vwd3FDYNc/Vcph9xSEsIQtt76C9PAOYkZ/IGwGo/HJGtvMBPCvTT2n+LzP2R9l3gXy7+1OnF8EzMwZalIj5o2k8w39BwFTQSILOoWF7CD/aTfZu5P896KR1e/FiA7mBauzZ0lnRoHVXqDUNTMNZv2Yc8OKP3ozcm6rKvof7OKg0ygku//CzjuUGH9iyDFDEApOoky+yd1E3Uau2CJBG1HJN4hmEpcbUvsEOrxw+O/Yue/yPjd8PSlq1F8yAbo1wcHkmfN/KvoWkaiPGQwZQbryFHCX3xtaCJJA9vLuZkK38OTn8o269SP2W3coGzIj3BKch64ZqpxPj5fDdvuTozyVWSXjCszCIW9UMNr+i2/ZwFZIdSmq+ZFCPKlinaQFkVMhIlEYnQpQEEGxV88yk47WzrRyqzAFDAjL+CmwFab5R23E+O8ja+AMCIuXgJyDhL+ayKnkQUQTo4LUZi2Es7hADrXFgAAAElFGBjyqjozFWcKPlQ6yM0kJCO3fM6NI2RhnYfmdQIuC9KO+GYuw01FI2TEwTqOC7ZTcxToVCETTN9UFzOCVIOtUN0OTizvQ6Wq6w5DqYLixzhfKvhFsok5z7OH+Eh0DkUUY/wLp4lUj5WGnOlm3qp0mnN324n6nB/TwlB2xHlVciUzmPzkwEDLSlywp//ZKn5qu9B+fD39DnPhgHwI3McAQddCs3tYMjedYg7ZlIzhFiNNr8xW7Rsh7p3Cub/85DROWL5CjItTx3TyS6s4tPJjeKrSLPZ3Vl2MWW7huMKw8XXauwaC1vJLViwQ39QSOXsu7IJ1mr8rxZlEs66mx5xKAzabXWVH46E4k25axthhBZ5brIVQxQi6GIkvfQDPm0/nayLsxZPECAu5KUNBen9TBOOLscI3MSWa+qD0d+m97Kr2agqFJ5KFlhT1ATepHF2Oev2s8prTI0swAJ62SZ9eF7WhTKYLxQf3E1ZNEQQ+8r6/yFstx/5uO8LoHMZbDWAb8PSNMuYMdOl0uoNO11fFc2y4hmmsKvVUvfXFUd5CS+gzL4/ubbZthb6cezIpV2RtxFuXGWjjuGbOhTbGXeVRvJtNunStYQ2G3VphbQ34y4yfBml4Ib/G7IKu4JLRzcggn5P2n4ChabfAx6sFJ3VS2ktT3PExj6/qUlJ2HBL2lXlfFgYAASguc8UR9vanHK73C1XWptO6dc5/oB2iFvaBbYeFSRMTt9OslaqtzGGynTlUonLkxZkQk9tyhRLMIwjvHn+GmRKxu3kNkSK90p6RapTZPcPkRIcsd0dXcPAFNXsLNGOw1k5aWcVtbyNdAHlOuqBZDo3WsmVnwwlPs6C0AvKd7X+OHhh9qGCU+9nHKt3dpzDZlVzIN4dctb4h+W1l9aC4N+gVqWqNzxnu4EbHQ+7MzoOpHELn0LrODmbyXQbHa8T0z1y0mYeCbzzB6ZXGf7CS6cZkEHMaQiZul4mQyOyjB4sjcplQlXe+Df3jBnBqOln5I6J0/IiiHTb5oDwsng+Xk7TU8R2iNX+rt60gFabs4+V0SfFrk3bt9spLhRnmG5n29QVAZNN69oKPRw4MHw+SSr5D0s8jmQihFMahhZqtnHqxkPimITljbhZcUKa3dd4pHinwsquQDiGosLvY+VCtf+X/icWhEaefrhPE5fOc9OLHfd1IM5zKAWQEQk2IlXlINZue4TTXywjr3Ky5VlcjnaZuh2OpL7EITQiJYXVsAxv2XhQt9+p0akJhx26JX3J4UTOy7Ooy6VpfyIBnKFtA4OIp1sQmk4RLdv0s5QQ0KuNnkYSj/DMXNa9cikN2ICc9J575xFCks0xoDKyM+r92LY0iOYURIF7gQrAC4IKCLKWTtdscQn8+VioNpvKzEzCLQ3gQH9oUDZg8YKv+K6o5P1mDFd2yYY8qowJhzNbNA5JdPmASJMzgVvDIX7GQrnvOR5K07sp6DvGyUApJpJ6OzAoAINAZ0A5Y8NQjTln+jz2R+Gck9XeWwFavWJ1fUamKqpZQi11VCU+rN2kiEjArE3THaxB7W9OS1or3WoRMa2ATQAAByv0mymQ4zgLBPEI5BGJ9wINEOVUpCuhTy1ErwQnNJnWXlxnUnb3cr3XwrrqLTsZ7YkUQccmWor/1iA/In6JyqC9SfluTxUMMrFBRwWs2IqADuB7xvPWabty8mYthANRihdK33Kk9/uNIKYko9kbp0DLyV8MnSH0htI1oL/eNpfFaNfAfKSF5el/eeU2U6buAG+JxEMa1jfBPEtWjZRBbK3AHj6hLqrA5JMiQtobJO9WUMGjVdQQBf94pLSMVUnm9z2Ji3yizm/1aH6ROMswRYpU71lkh190TiB+ISYZfCAiIirC7W6SixuKN0ISOKF94h/bwOFiUXQZLvqkYCKp1nMPq4By/wAM0+YiboZAsWefBk6jVLWC+TLACVMQBo72v7O8LfacQ/qLzld7h65U6EHWLGOzx2VfRpfe5CCBX3XkVv/k3ltDFYD2HRkJeeMohuNwMwWX4klKj+aCzUfklmNmqNjSXAQL/BI/cBvJgQXUnyo97zGy0Xr2mFY5LhctGm2UyeIaq3FAdldJCvICdTvtetCnQgmrjzroWDsu8qfwMTwxW3JOD3h+xTFSkXwzKd83Fg5F/V47YXmxSb9otQAdZCtofsh60tLu7CvYqGMxykCA+1+fHD+zyCbT77O9WMngSMPuvyhXvGowqEhHXwT3WwlPnap+ECp0byOxCU4m7Dt9aZu/LdUurPpCtJ5v6Uf8jBlc9CJFl++uQaMK/USkcKaej8WsU00I7GEnoCJDphWnuuQAMrnys3JyKUHjSzVU4HWVtNmTeqyvQDxL5ewvayWwjB40Rn0sNlue6BtZKYi+XxJSlk3m81lIh3vDTRZj5lgzZlhRi/f/uf0fkrjMXDRGsdAAAXLURJpAm+bs56RDDdXN+C5drYx/b6B5Mj/To83dYHXKVE82lePyzQZng38FldMoc7IlHf0UkSeEbIXpgDX0wahaL/QCejeYprleisRJd61fYVZBz9iOiC4+n3ErL8gCa1SGarI6PHeehnoCeX4jCObELK/slgxXPZUI6+yGrPFMJEXZ9opF0RhjhIU5xxdxVNppTWHxuzaRE8xuc2foHzyZJF/Oz9x3Sxar6gSr6ghqFbUIZL1dZg3/D1Mv47Qi0iVEsefawTQMIuxUAOHYnlaPBAtC5aY0zp4nZGv+qqrrhT55ZOCqmJnqaedRjloWeZ5g6Lab2o8KFM/mVmsg22UowVxyWNyMWQkUmI1hr6vcNCXyCoawslCOXRYnqw4hecINpCxNy7np4R53cnN/koqfqbkLaUyVTttTFpGevSK031YT+xrihbAGbgsz+Ixqcc1gPsU0TR7yXNq2fwQuDuW1Bo4eaIAAAAAAYZJTnfaiwAEvcnk8p4lFvt5ODlVqupNj+9+DW3opTFyhyOMbZUzoDU1dWemuwxE4DrNvrMdgOj8Xhr8w8GqiQFPvJFIdqkd7a3KNXLi1Uc6xXyxqSPmzyUHARQnDUSH0V21lDkCXad3CZaOoDRZmiZWJeKnltro3EVMWuDNjVJkO1LidMf96S8dTE1Nc2W/XjOrfofqjJKqGZZ+we1BuooY1ZV/cSGbzekCq9UhzzlXY9lhmxBwJ2mhSepklu0g31AuLZQAOjyGlpH6U6tC7z5VhkndxOI0fXJKylZO8Mms/75JLsdr+VAzQBDt3JuEHy8NLxetZgdwwntQAABxjg0jgDIIA4GdraSAS9sTo0GvXTSeuLGbS9INE1Opeu2HmnGAm+tVbaUQ/XMiP8Lc0i3WrDt++ghT8eUFTazKIzhFQDVe/UZSnYyCIJxfrx62vAdVO/40MbxXrmdR7THhskGnqhIwjJZPEZ2z494028gl1B0vV3bHe6OYLzMJS7biceHaPcTnlVTfa5WDDNdABmQ6C3w7b3K7N7VIHpkV3xs17wlAAB7O/Wus2BFRqyyjeybFaMByO7wGIkuYL4KBu7CybidMgZpCjgKhMQhRjbdNnvMbD20DnsEnvUTosn9P+yvNXx0Ps446A4K5Y2Ho/8Yebt6JEOApFDX71OVVA7t7NxRz+fkJxuDLTTO4+UNdvyucrW7LClseZOYyoFdd3sSvLRwrgmB3S0mihofCU7fakxoWIT3zIuUHEbGE1U6fyp8Hh3TgPg66Eapz+bPD4K63rNJm37GWt8qMI8/ujjU/pYk51BrOKl+jDkZ1X8JB9eTgjNofgyhUaTspFInRfDigXX6xjgMqcfJj27OB0wkjeC2rN+qLG7RaADxB+SgEhDSf0yYfK2+8oD/Qx6f/OqH7bsJvF67vfZVvQgAPCVZUJQ/9R81morXV0Z6hk2QbxGoMBjKRhsT3U3UrUXSpYNxEui2NVI7DTQ/mzb99dzo9oJbAHwXvFuu0ftc0Fg/py96wFftM5TSz8PQLDiL75a6VbcsAg+3u8Bc9qYl3rxUI5BAvWfBoepuC4lO2fFxCFpFnrcAjn5Vj+q3JHD6+YZ00d2GVdUISTdXxPRakM7oPbiBfcpJasjNQVoARaDZZk4AH+PxlL6Zq1qSgQHMdLENX8Wc5A9C03cL7o2as0Th6+4K7xe85uhN+b0pt1JAxf1DhoJsXqTrj2wMp/fZCld4nvJmWzX4LuY9teZ4mavMPHqQJRqJocD9Jdnah+0gw1M2m0tIu6V7h4iXa2qbPw9eG1ZUYP2xKXF4FDmFQADrjLq5zsKfnwn6E7XoXmPluIxsRTtZQE40XqSfqhWQJiacd5Mky/9YFsskj0IxsJp5Kk3iramhAE0TStwDIUibU6iI59wNVuSa39ub10GxQnwnZ3fS6rurSKWMpXUTnhjvQB+wh1xkeTdcLzeLxkfikhtdULMfg2MRhcjXMmhUteHzWW4Ik/lKmmDhNDeM56jf4KnBFsFWvm5eHBhHZsFXzS/IyF9WumQxfD3p/mJjzxL3sIAC+1gXL4oUr87jaf7hHD0NRZY7BcvP15Ptsuv4Kf/aF46iaV8VjWTotL2pdU5y+m9vbYDCX9IYh93Xu5bG4cTgmn3gxR5j18zo7e5EvY1plxif4Gp9x0omR3w9fwNbOtTuTlC/uqr0cNlepfwH+TGBpM8S/fkR/3GAzfk0fkxYvMfsBMgfP4hmyzXSMQw3yzMbtuzbBxtlZvMwmoIJXgYErFbZ8RSRN8reMxL7RDGx78UZeYN9JdEWY1haDhqy4gqiTVmGDRLG5LM99NYsIoksK5gHYS6hMvnxpsSagjfMFDmsYdeYZKDkU00QM8DKXgLQLJUHu+UdI+FCZtPMbBM8LtedJ6B0EZM/W3FJqe6NXfsZA27Jo5WC/8H0/E+4nCbZxHjq4Id/DW3yfh05mtOmbRTV2R/WdqSmY1+5BzcDVPPd09n+ldCFLf6T/3G0fUZX9lbvaQHZPpBCwB8zzSOWCA6KZ1kRUhnTlT4v4+Zp3OlX7nevoxKHhoZel5Hqllgi4wvxBeydJSlK1tCtMNEkan/9KObOnIo/hh3sBBeapP9hgp3fnkkVoK3W0ibXb8BPgObrkJQQHXjxK5cI0hnqsD1+rP6yz46260U/j8kWb38ulakx/JzVIbzC+oW9Tywle7EcWkq/UG8Mwdxpt7Zd4u1+9c/6Qq4xN4Og5jT2Aw87F2e+iSuP9VKXj6VFKb56cTxR80lbdLlsFv8rbyoI5SaUJlyvhvkm/hHH8zl+dMvff/rrsNXA9d96vmYNJODKa/3ysszVGfcpVWGPC8LpQuaRdBHEyEWM3YgZnaT2q+Zkoe60p7lvMAL0O/zPk5cLtwsSnwEWJeCPas026jhAmU5FDe46nPSdjWuP7WqnjH/AkwThRK9o12fc4Wgj/Td/0c+1xRY671TSlSangaXNo4VxLUCi5XOet7Tn2fwPCAL9PA/lQli4bH4Zy4JZDzsAMGcISb03mSCKrLR1jaSRNyd2vy6qOuUks9Xn5EmIxYDtege5JTn5NAzuM78daK6umqAAY4oAwu6R5QEJxyIrVzyUqfPsZ49NJp6ZOwremGduP2OxGuT6d82gChXW60j+U1NubTqhv9ge/KWPBadU0JWUU4udSsb63NYlGC6rOJ3aSqvOe5dAwAADfJzicJWRLAeTStHRc+cxl7iAjfUtGRc3KEHT8EvmqS6p5bfpdfvB2pejyvMdSMmRk76tsdW5vAGXo8lq6Rnfk3LC5XSIzmcUqNgCblQYetSoymftbQ09lWrA0m2RzZz3wZHD1627mqgWKN9JNV9ILew5FyhUkg+EODUQY7vIE0gwajfLMaHlHP7HrBK5Q+6gn2RRfSDDwj4dmp3hCI1wOeVu/HKeJe98bgnO+af2xXzXROb1MM29MimjZpSFppLfaE5Q1mMFltuHCs943kZ2IGX5QGGwtX3gT7lOK6wXJ0iqqxZWS9ow9Xk1JBU6hiWPEbYYQKqQDGI6iO5A+hAfEhYa9LuT45FEtE+97DTX5CjUDGjVqlaaL0k18ONwmBYrtILejDXKvUQBhydkmZugHftQOg4tguZ8/AUIHuKNvhe2a87mBlmTPSfBZCl9nntRW3VW3kVpQR0GoCQ332KhI8h/Cl5nR6O7Ta4Z8Km9jlUQ24mhC50fn+n49wEN7+zKrWoFNy5+4CtYFv7s/iTsInzNvcjBclnsG+R7fA8tlJwt3AB+cuAk5KJk93cFewDpGKN4nSR+hmK/rU1TaBNsza7cykFsbA6uGj0+s2XX6jhFCgswoaH9TgC6Ok+0HV+4xxdsGuYPpkoDekeQVvdYg6zXIVQYlT3mQlDtwQuCKHFHbN79hPpuW+wI8jrNa9P11UJsKMBOw+6p32xLPJ61my95BfP308mmVXMZDKO+IjKCOyAEov2xIQ8qXdAbmAWjf4g2U5to8Usv0Bz9wpvmFtnNODfcD64XJNjAD+i+8d4WZQu9zvC6/ErTV6P/c4tP0DvSkM7I+eI+DdKmWtQZX/z9pnhpZXSbEdO5NNd5k1ECDv7wszWP5XfsRzeVnVTe9qdGikR45xHGfQfAsem6BCdFFh8A8ZRepSGEdX298Z8qXFBzQlMjTRHrHlJxut/eaAtXd4IijDL4JXFxLIfnsIUZpPt1nP5dJ6esgl9dDrjbosLAeiiNyGL6hHGIM9sCi1lVrtrca+aHIHq6BOsu/N0bK8d8UmaL4sxuKMfrVRkNy+e1RFfNjFimBWPTy48o2y/CDV3SZjYzR7NSxDRhIuF+mpZZCxsyJ8qXWue2a8OGwW5bnXW/44kXEa29Ildy8H7cdV/bjAHtRVX/kMqUATmArS/G5x0vx3wAvfcflX/5LeJICBvaB8+NTiq5k2u6jGrmPDDEcRJAWls5dAWG+WNXbn1yfnwfVukn77WSa5MoQaXeskpDusAvEcISHswu2B6hqNoOusrxCLrK2T78ZwYoVEnn3LNsR7z+7GKZpl3EzPzqNUVMKisSHBrOvVpjkbvsxj1F46gD7WY5bXW+YlW6RiweiUfvaNvCeYkfdRf5KI0998JxoVtbXN2oAQuXyN0Cm2PZi4tLZCCePmo1eV2kQf8SIEn4lyazBMz9G4922QpLJf6ZElz+bOTYy0J2fSCpMi79G7vHEEepTF8OFuDolis2pczA/QQYxj1dEhdqF4XLVEe1pD9p5WxAIlQDnwDYB6MRQ3I5mLsomAqW3sD4hRe3pZnDBtD++pgqXgzzZvrXIaDovCaZ87fPPzPb5PewAf1P5rzO5oQSPH6wWZn91OpFYxvkntMbWabfW49LY3GZDdFFrcp/kZfpYAsF/nqz5eXum8ixcdV204/8MDD+HHpUvRicYPNJouts9El0g0X7qykW8En2zTTwixq+5/IEzKOwn9vF8Fm7bOvmvPE1+6K9myAV+KH4spiVAgX5wnHUqaJC0UPkxCMzBria3IaR3z2N+9EcqFjAsG1Q23jzvDyleQBsFfAEbJO101RhsXK7yiXD7fN7KfdmGQk9XouMvFItDte995sS8OvDrSTOSxvIn0R0oDz+kd5Tpr4v2lPuKSdwl9RCHr7M/A2OaAJ/yvBIrdwltuzYOJFNwx5b9nzrmJJf2bNAjW0UUa31smUGKQejNbblZq6CawbhJalluV2/+JCu2thWJu2mJhozvrS3kKw9KOQPqL6uw9sU/EP/0/S1TJqr3k+oh4Jzb/owls/PTXls4AAlUO9NS1hwVyRcGgwPKhWzxZGyERx7hLK9zvJmcY8pQFL2UU1F1jdkG8Zt0AtG95gQWdj9p+3dLlh1bAl7hvI4BlQGsi/MtxOeaBLzxTYxVsmdqTsrCfT2BNVo+HNG2O0xaJEww7rKfr2sBDQsmRmfD4KfY+e+IBSKoPb/tzC/hV+aSZo7jy/JbseApx2WILGHyYpS3HV0FWoJvzVYGNufrJMTMd1W5kcqTNO091H1UuOJkfnAg/dgyiLTws87x47AZxnVqcWDOrJaj663dX8rvcIXAzjQLLV/QzP8PSzwhNrFqpEt9GmuM0ph1taNMKtfuStSx3TjON8KIpW9ocTgm4W0lwrJ1NpcAY/J4YgTYw7Gu0cvsu0tVKWUBe/oWPGbHhSsxw0cKXHXKEFQtbDxcqIaV7mKNI77dFXFIllHuvMZs02Yjlq7lVdN1A9OewKhUZulGESvCDONg6e8nky7s1kwDnCCZnwh5pzVzAUpdS+28PC6W1KjxMxnbk1MjAe0ouxtHeRMJdd+midZHZoflseKjtlwv06JrFBoWEXaRnsQvJ6GFayENGMGMrizZ/zHfBQLJdQqkTUoZhWco43b1Rb8CtHHyyby4fv0DTa1cMyfqnnJUv1k/jCyPq9yQ7PkZyEBESAa94Nl4J3w/4CGyTch68LpK8n7YxuqURfF+D4fkbcFFQQP3ILN4TMvfR35D/jlPTPdVoH98h2nut8+d+Knm4pFYQclsOz9sMh6IVB/1FWWfL2/YmHn85HPa0GPgABMGusBteO3zJMl2TRoxW4VRVd6eJRNC7F8o/F/EXlOqmhSKi8lTUXWPuC1cY8cvR6fJUIy05u3VqtFfUBF8pAu+sVDjbCgg6R1bPI9TKgOhTy2bDfJN1TmzmXNWZJOmwoYLIbvX6iB2MjoneFCfSXdEU3pqVzrq716WePM8Eg2KjUIPiWTlFxw3BDNXtYEyDUGU9WC32E7qhiLeZ8EdDjzfM3g0MupOjxAqqlEsBuhv7Z6QaQJiX9tIKpjRzoEj8K3e+SgB+bbdOogvyu2aYZIGvLsOGzDbfLIn7XKryvUUwuUuNb66jiVnvv40JmIqxouQtLMO6KzqYzegDJ9MMlBpif4mFAdq+Xdxho6pm4jz06jv+rADj6ZExdk0bWJJ+0J7VUmo2sYkL81d0fw+YtoPde0k2iqdpyhiZQnqHGtmBnfNxmerTpEO2FcWZ5r1z48gsjnapRFhV+lDwXmWCMZ/yUHsnlH7etO3sLWoakwSpbA7aF2zn1rKo2FhiQavtJ2dBWEIK3wrpuZNAzO9/06W7zmk2rdxUFtpQegAbudJP7Tm+eIYTDWAHi+FxlqTRW7itcuG9G/L85/szI98yUawqjI9WTjtK/Vob7ESPJ70N3tFC8pTr+xhVUjd1/0QhGGfk9Gj5zMVrIaV1iqR2HzGTe4pkK3fRkp+/e9UNstxleg+eYMeaER2p6eN4TTxk7N/DRi2BhV3gOsD8Wy4u1d+lEM20prDCVk2hDGhvImh+4pmoyhhXcU4Mr24U67zojKIo3PnCwEHCfotvb7cF1JPJylkeXSlmtnJhPO6NBsM70ru3VFVzgTqe5Ap8dgviGZ+vepF9IXF0JP9jiD3kqwK+SGX981yG0i39xglGr10aBcbILyJ09l0a9f5DyBR9LKFOaIpTHQka2H/CJuwhVhyp3O7Uuc2WcMpfuqabQ9QOztjA8iBv63RfkLaQ/l6oHzS/Y7InLqstp2scmtWsgjDH9MxyYpG5AbkudcMcVs4DDrX62MkgYcmeu/us451DDuRZC4KaKQ0i1nSvleawKqNzNvNUtlNIv4H+OLMt6pt1hPTOA7JsC+xpys4fOkCghRODC0fN27JHgi44bywQ+GWvjYM4jN8LH2HyBrpoSl2l3u5iDslw9K8ODAwfvWJIwyJSzvA7p1I7rypwr3qDk4CPYChxIxlBYh+Zn9vBM7+bP0nbhx6MCXaVWaLyZXwXDM7TOVZxYWV4kKm0ewraNyAlIpt96lwlklSUBumXwvKUxqoJshhwWGf3V6FiWN1MuykqdzGPQf1UiLMwCJTKjJfnU5IXyVTC4EM+9ubsHWixCplTjNoEpf8luLXV6hUhFItOkAK+MceZ8G4atLug/ZJt/HecdqBWWTxi7R+mVxup+4HdWyPNP/IeOe5Te6g9dSvOAhy1voq1kqtT543GqLy6fvRGTRJLxC2HeOF1VBAix0Ea6MuuidIaYiqKn9yiVTZQePT+/4jqqR7rkB3WxVcbioNEDGvit460nM6hMcFBw/j0tXZ8O0/Mr4gJnCuKzQ2QD38+ne/FAl0nMbsvTxik86I/Um3zSpYMTrd1M0hFMBfXPtcNxRwgeUI56NTg4wCm9cibKBu9mL6mA9yBSQHbWHfyB31in2bQFM8yidQ+61YJueCtE/LV0JAs1Oc7DDcjVMmoiDgb3XIsUyjWuUsW1Y1JrMM7Xjr/zR0VJCBIfBq+8BhghWIUIXEUmR495Lcs7+RSPgm2G5NLKgeT1aznJcTn/YyjVu6KfgjagRHdobpm+Z4lTkrczPfQH8/JUX3zVTv8Rir5Cj4glv4ZM5qfrf8NBwqGHWgB1G++HyCDw4IF+tcf/+/pjTY9gZZ0v6gNEvWkd6OJw/vOSvqDMMGi2dujD67LqLgkI7xTexB0IZ0B2i0OtvhMGqSDo2EVSU1XkHs++M3QkpCI4AMWUCMsI9+n0v+Gv+f4mQ/zKmkADWG0ASX8iv9hWS2VdWrQ9Ni6BI702wdn9JhqQqhi6d8y7yM40OSQNpmzV0A2rhfu9voBVX4hCa2Wd7Dwc9mIe2ro5FdQq0wgpcza5/Jcjy8etnvrQZ99YdeIqc5Zh9ney9nLf35GyGRrA+VHWV952jnwv/H2I1bQyF8/0P5sB/9ZMayMdUUd4diOte5/xB8alDIBjuUw4CYYVK0A4htpEyrdls2+Qx3niCDFcTnUaOhwJufcdh0XHE+FZA8kEph4JqEdVvTOJnvv8wfV1ofpv1rhpBxnr3lnI7FCQsSxw48hm8Cdvm3N9SCzMSko3VqEPPf7jXBOKTNUlB3tfa1DTt42DVUF0l5oYOCNswqPc1zeai3OQ9Z9r67qqZUARIkCXx3U7AbVtfcC8WDWdddf9uXcwf5S0cDsVgiVwgBndrc7dF/yadDywouHTkSpYtfrkFCNcbiCJvSPQoyHxs9XnE/gx2/+N/Xnm9nmhmOgB2fp602mvK0U3tp+LxCHtD+ZXp2bSrv+iiCHfI/N6R6TeqFOE4Apd9317fhSbzbfbfgpFN8jIG8q8a5wHLIQ5FfTRRgbxHQ5NEYD/wuuDAlrLfZgOHOzt/ArZZB2u76aY8Bw4SmHdDc04Qo7YS1apBcQ3ZcEkMrqYCPI4WKEmIf7s4B/gT+whR7PwmJQGZ1T6RcrklcGGlOfrprOgCk5fYK8IrWL/2+E3xYXnSgmPdmDaC1LrNZUjnoWEbgd2h79W6aVgLeFzE2bWbVk3al0F59Sh5UycIT2TQhMYYKkt6fNwNZqwtoj5ViUJG/FlUXjGqSngdSt5f83L1Vi4757iSfvbDRLtTwE00815864/YYH4IuI6P4VRJWJfJ2smKfG7ft7oI7/VhKJhwKmKWs4pAcVRjY96KzlXbRTGU0lf3YCe+UP+/UEpqUy+qy0pP+iCuNv8GZG3oAnaSkYrQAkNPUOvHYCzYZpupzPS1KGPKqiVFub73c/qPcDIbtXMDi61r24FTm0MlnmOq0QzUSHx8n4ZjN4SEFxrfVuB4ojZAulG2FQP6ateuGsUxnw4KDclAV3BMVrv8Ee3D18du6S2El14DJWJRtFEruepUAkPx8X8VerdExkEMtIY3SttY6Z2KKAvO5dPQUHgESMw218IK7kjcomUOdtbFpNHqMDvYEK92sUhRX22ba6DzukelWVcB6yf1a2Pi6xNhcvVt50UahQiSV+qsQeDB8ekyokl1RJUVX/uF+/W2MV3uXzNWe/1v+ulW7OfEsHXFt7udIYLAQ/YASMZ8dAp7mgvKI6BvWoEZQYAsdhcgtvP0v1qn9ij0DRMX2Nfb9sOG6JLHBV9Wma6XX/ARzIydfd2EFLiJCVkgUBJ96Uw+kpdElWSWowC3BcD59XQyok80I+Mldd+g1CpNGxaA1GYjAiWsdHqbz7/x4zPWx4lnbBvv5FsNDTPJmewuDdOjjK/e8hhxk42bpaOs2OMzjFeZOcRswrgcTNp+QlsNJq0YAHaWQeq2eQ9Xi/VMMjvZdMeAoF6nqfnbIsDJpi8D0Em0C0t3nmw8zdWX7nhSGaYTbsceOlWuxBXGpm9j7y8fALwjHXpQiEXlcraFHhXNot8HCCedR+2LGTn66jZbObpzWv3K2t2iZm8Q6xFKbdp34+kLl2kryJ2KQlsdQN92qY2DJj7nRwaMopHqN5BzEm090x4uH1lcLfg6JlP19QrbRUl8VlH110s7RDx2nHu9f7AxqhGx3u0QZsUn/u7CoTnEnyuNQTT2I1l1VLyxLB1Ti2WnlOV6hwMKqZDGEJCVskLXV4OcTqG/xtFsF+M4e31ZCmAr9RbGgL+v3obpaE/TtelwQIihB5woqTDv1fq20bMZ+bdGP2wAs0VwEDpJNvpwXxr3m+V4y1VoPH7+B5Lr6TRIl2YiY9mrt6p9vwcSVGh1Y8oPkAu4diDHtlGAbGOTDzjoAczJcvZ/a5y7YWTOqtAyBLGUETUtwCiDB5KeW4hedcbvf3CKYiHDwlhEWw7PWCkkjAuu+rT4Jl7/OCWZzg2nOhSXNAZh1kxXazNgO2dbPutQsMKOlFofo4YplJ5AH3NE1kuX8jFg1vQrmRWr4mzgjVzJMHetYveRh92gJYSwYUXjUhs6uF8SN8DKREmE3So67tj1q1okBSVZbWOeXkD9aP36ebo6GaLNDit6Sr4F7U59RL3yBf8kWP+pZ9HEKbefUHpRxptjXJh08XKS8MEXo2BP2syDvIwapIwH7nj6bsP6wfzdbyukKE5q+GAhXnaYgkwoH6euS7F7WA25p2tW+ilukNLSFuYZGdksnZdLR1Bc1vkf1H/Ir/96+Pj4KxP1Of9jr9lluM28rERrX+lMvMWOxdwKrcutuebhC3V03g6jMTvPA7iE02v46gwcIsWXdAiRtdS0wyIWoy2IJoqcD1VHnc+kSa5AfpCOKwmWsord47Vm5XQ9qCSzwGtEySxIAewnuE3ayRcaVs10FCKi6Dr/RflbZc8DMs668aljkyIZ3adA/VWihym846KKVjx2M7XtlctjxYZtabEY487UfgVgooD5PJRamp76WCazrrpB3lV9BCmCHgKMYznKp6ylEImuEhKPPgfHBZpFN3HnMdiBuwBcLYktxg2RgBgreBwSDKLV9zjqxdTfWc2w+feD0LRJeLoRwKwFOcviRBoUpzVsoDP3JB/E1doWGTloxehiqPHVbdxV9nBxBVdWxtUqDT3BEcoIbDR4lsqoh3k4t07fuzwEUzAhnuEGPf2gPA3bIx/HCJXEWaiWB4VFVHVd5hcpEwQRE/qfrb+Eaci+ulOFIBiuBgMGE0/dqUEIqr33M1snVlRWah2fKXhhFqRC6roHGz97UNIB0HXxkGBFMShSc69bxhixTRu/x5IQvs45+cilAvA2S9WSnQB05/412NmYQfA26B9e90VHaAOKIqDcDjV61LZspQ43IgusxsTg+WpyJGUZAvNy/bEJIK8hShQdNbN4QEZnF7m56ECR1cBYeQu8GlA+dsFscwIZdgk81vdXHfzxFb7bBskmLqV190m5WwFo/0qC/FL4r/bo1PfWhAg0+mRv8xwPSGqz0vA2ZGsxOG81NwmlymdPyWKCj8COGMj5XoabA03IYifLom9Q9rHHL55plLYeW+wmD0PiQ5oQZSTl7sjRiYvGU6o6J6t1Ed28BIC2QT6w8YEKNFAGtoaFWsfebkl49NinYyG5uFpYGgYWGsBZ8XZAWhR63u5JsrW4MKDN6IkJj6ZsHJ0VgxqlDxpjey9RBP6jET2hOic50MOKQtzt18rKBKUS6Drd/jDtjvKkp1Pj7Ha7zlW2FQlbMA/kCRoZQRKRJjBooT1WyDZCv0UvnF5R1dQMUpiDBFDdaRjyxMZxgyPEsPvP7qR1ihVW8RoyOfM4nv7EUQOzKiODA/5m6JaNP+4t7a5qFkKyw86VU3UNhDhkuvVnM2FGrfAGq8v06N/v9kjihhXbmaItNhrOoscXu9NmKxhVG2wcSiuSgI8HYsNgi90CD1JPVzD1IHViGwRcVI3S9GXLRNhgF460zfzgOPIaYIVV99nDLS+92qlt1ePmpyXB7mzWGJLNqzt8rEVWnSiLX9jIfIUt8MFZ3gOCTgup2TYCCMcEb0skxlq6249VDB+DfSbIJkEAPoVgpfMSIeyQB78y69Q+y0EcsTHppJP824yL3wQMBr/BvjZsXgbD5wHmYKXAUrxRhFQQRJ2928+TH5/dRGRbl3PMvLbiQBub0rmM4WElSn0+0asypzm52cbswjMH4NrMMYdGXX6gv1wADyBdaW7LHyef0U3UlGwiHuL6OZE39+lknx+WeetsSuyaJ0lXQsx1KyabIBk0qDJSj9DOasyBOIiVYHsFne8P7VA4eLeacS62Y0R5G9/wHsBUO32t+e506dLYVzqar0jLUPHPgCbFcjNiIv/BFOrQ3C1FSf13g52POKn9Keb59PE7FRrs04DW2debE9WMC3XDscWotqqwAFOTymXTR7GvnLlAGhy7+DvhLfTKmc6VvFcsEtVgwTKEOQ2WjCZt7hWs5kThYAHUUZppU8P2zyOk/NUTQmq6NqJGlpZBKZ8JlLPkf1KXFwVTovs4ThFyXwqkTbm7Kh4rPAcBMDP1KCJrDK19u5iTcpsr9hNHYxbTnCn4ED0si8fT2FvwvD4RjXiZ6kdtPmG8DtcWRkjyvthYAHuV/l0iPLEVYge0sSMID3bRLE3v3HvJxnwSdVqmX14KinQ7EV1v4yXlpffgIXo0AFOdlZ4oKyDJK6N4wpp3337fSwKk3BwCEekjpKg5V6B6DKTnEnAiMjf2xygDBiQLobgB9Ou20uPyNQSSlj6k+vBQevR8zyzRVZz6AlFqjRpE/MoXZMgZAvAfILe5WxIFl4GZwkFINpZjkv1SjONvzJfXHuJHldXg1K+HqEH79IJy4fxmJevMjDrzFfjny9aHklS5se5rn+TVwW/fzyAqlhlbeqhh7v+3ZQS8maWeaJ3W4JpaHF501Qoz4YefhBgM7+i4/2d2iLfIv85650dFHavYBm5Ak/M0Cs2Ldu/WOPFhGbjUG9h2nmRy4qnP3bybfZV3bZ/8TUrRgbY7gJ4OaOqskF+Qr3dBsUHlx/Yk+1fdOQHafAZiCrb+clrWvS9uHrbmAVw1Ik6tE9MVMRPSx0ihRZPD24harGPUB/AehFqquIt7Crs7JJKojGTaJlKVAm1RHuUBelWhhZCk5NWUPPpyN8Ym5wMUDoizvrOamRU+hMgQbuAk4r2dQ5UEGGTuM1GqOFlXqx5v830o8zhJGD1d4s+XiWXnERtWJnCkdYo8yHsCGwNrWmVXPl61XOl2Fg4ojfcJi27VGL7neFko3noxYLHqqzSoXNZZHjsKsKh2rNDHrC9WAtnFihK98/DQ3cnKUg9xWocRKFxRuOHKIN+6ZLvvNJ+XFuvkEoQZ0W6R4tKJs/jMsu7FD5WmyvWVD+S+RPwkE1KzazgrUWVNEqzsczgAkCuFviu1mVfMfhKXVBSKyqj3wf+wfqbqFC6odd9zNXcH/57zy2VHeTHkmtjQZwZF44yQLJ0euLAZ5VwhyAiD3pHYv1BhBhIEbZoP+maFoczpG1RUKX4ssjVV3ioUjUlo3a4ZGaL+epMgVYsAkl7e9+odzii1p3aDEOS3JhgIaE9lfjzbropcJ23qhPhm94znENwyuTbrSWoU0WJ4O2ZBh3un6woM+dd2vYU7TL/O7o8rRbNMbHy5W/e/7jNrdMWepA2Pwf0FGbj3DOcrejuoV3qkj8mN+IcSIYqhyAaHRpRtin9NE52J+LnI1be6Thpm8BN6pXhqQwbs8W+25hL7DXted0h7OCIXGUsorpyPEjxOeG1yv/EaVG3ZBupDJsFhIXG92uHxSnImd+awpmRe0M+OYajNduh1GTpM1AyMEJ6LmlAL/Geaiqy8X7o9GPfb9WCCQV5aOEnC9D05M2LaH6y50LzNXsEZzSZDzsPc7OB2OZbgp2zy2f0MQMG0TwCKSHdrxxDPa2vK88HZZLSfqWN9WQP+t6LMtJcYc5VnTnxF37HRBhHKC51Ao84xbJy2vR274UhYFvBt/J9C44RDd+qLjoAFnbXDqxvwnc5OeWcY/FipK9cNosuE7fSQkAan0yxWbmgNNXV6J0foTlZMTtZVrlHFIl4/bMkDxHGQwOqZ3dDU1yYhzgqRjQIOqAPfUjmQAFabQrBUcJzXpvYfnup0JpXEhyYoYwDbqw6eYJx6EkJW2nqyM91+nxc83J/+vVFjuc3PMsUuT2NQDXFHrxJNv8HBsX/5jM7EOQ0bMrjrKszcTjTcobX1ZajXjAtqGrfZMMD0QBlGgWs1A0uv4eU+sQ+ebZ0VF2NKpW59qaZuTnQogYVNuqwXDZeXc6MF8z9e4ei+YS1cihjRBRSDlzQEoRipYOILqAMndyAVKl2D4MuHzWboi5O3yqYMxhu50ecEZg5ij/SfJQ8j8OqnGCr+jX7zxZshx4309kbYxV+3ko2OGfd8BFxyUjE5MhTnoC1qYOT/ZCqoFP+Z7+3LUuVBUHG6p7HRQ8huO6Ewglkt3VFEdK++U3LqhCwrJEv+fQn4+V8euYi1PSPNKrz7y2dLQ2zX91p0Em1DAzBTr6hEyLQmGxcC6eS0fj9YeM5fuLIeE+mO8dqRqlEqSklFLRKsBLibzTMsNgQ7IXOmKqz874E9HmwAjyQzMzbPiC55fEVSw0GuCwAjNOkmZLcA3WgyFdABAlKhMjkvxeaPukgX22LSS36R4fCblh+yqZyiyNUT/PDHI6tapCPrdr7V7EGM8dSJgLKzB+oqVRiUKBgDRK8NdJeYoO8dKiy4fBFP01RuCK0bKC1zwdFiUUk+a+yhHAp3IMdcuTxmI7YbOm+uzfsilqh+TNmlneoE/fZB1vDfltVIvta+WINN4iYZv8/nrXlZfhc2Se6GdRkmI7SgdO2qxA/TUWRwTv16NdIXNMQj8a/MeXkA3vafnjfCc11o6Z8O6r1f3Em6qdIVHM8wl3hJRSIULUf1uCyAawRSK1qF14jYDCOGiwcO0rSioVw341NL3LI+NTNZ4IPYhyAQo4avBk5mKShwX71Wd8ANA3PjlhYPIJ/a73+0MId77NVwSDFPGt4weIKFkG1G/ycSo0GxHPVmC1Drhs56OXJxNCX7aWhggvOMtjpX709QcUGGlgNAhns2pmx2/+SWhdEr+gz+3shIqN/MFLoakQ1umXIGhYEVce8jUbUyVAg7xAQmMUS9CSS8KPj7QLmZCVxY9XG8a2ZENtdA1lvktcgi6izhrxX5xh150fVkmjnXhLV6zC1IxDCwpxiStBNUjRQMdGo6ircvjiznSCLfcXFasjB87m7FpfZqFSYggx1KUaytX4YlpKyk2hQUOWqcc1VjvAeQfkbuY+ZJxdRgfQ7x3BB9NPss3aTAGlTJCoLhOas9GFNlGtgB+wiH1ngv9VDfv5bxvFvBggiSN91NgBWsTSHC2V9q9z/mOo/tpn0dpMGrsXkgrte9A4W0KS4NHgITzy2KjYQ5dh4sJXZtMMUvN1fdD5x07uGSt/+/J10JaYbfy3lqCDtjdznCd4nQHA2wrtzz9UU5yt2kl/4J+yGHsy/58eDuGHuIymtebON1lfqv8XnKQfiulDEnc6dVXjxqhFLqr1AHC1ApO/FclBucaWt4u1v+pIVVJqasutS46qxb+AIxk0xk3KV8JSXzibbv8TYba/W1YyB4zDE9H/J85zyow9N3n0x7QwaFd4u5PQODewDXT4M4AFqzIc3MZoN8JlYbfEEmr8zQmMF+1lSzFLa6SwlipFeGwLmF3LP9sMPBorjHXJDgLWtktzZwtAv+MiFHvywfDjHeWhM6iFCOutr7U7TgGgom59FOTHfsde6eugHu9jPusEMDuHBJoXKYpTzHY5fuVscUuPxfSRfuhj4gz+iNGi8LeQQEnGrSGcg4ryI9hxWK9osTAmKQeSezuMsbZMrVdDsZGmXEcwxw3VGTmN0RTveth9wUrLGm+xVL8rqSePaJY72O+1GPaXfFaXYltSn4I1zedEe9MolntRNEitNflfeap3o1i6hAuF8pWRtsCnciCLJLtOYTtr5VbZQxsYlboCEHlGYWGD5tGt4209/sK9TnZ+dYPKjyxzS6kwfr8a32/Tl+sJP7f+RUCgPj5Cc7svHnQLifceP1diMuw2t1XKMA7yZ6DkOms6SZL84xWHYws6jHQ8vo8YfCh+z1sJShxwTrxqD/c/JSX4teMcZw+7wQOtTWCIBgq9U2T6Wo9A2KFyf5mGOF6ljclkAIo7rfVqXwKL97HhVb6dAEF2YB3gL3A28HvOyutVwj2jMJa4GRETfG77u1EpQyc/iDceL1SlEc9ctThUbYHlB+udBL9beHbr3VSgAcLS2AM6I0q1rqY3xC1cx1+vex2NhxdIA5e0Z+dndU66gw7Ie7iwOFTevS9VqgEXJpofFNKC64EIPaAUE3lP0QJkTx5M5H4gyyZ//xg08GwwvWo3VM1t2d0Wm+b17d3iPEtYc5gS+EJXyofqIddtCxzMFr4AwYWJf7iVv9/+y9tMwvLvjAzy3FbYv6+Z9tS7EmDeED6fWFsCTS3k8Incgw3+yc2Iq3dlGGh6DsMv2W2EILYRLshhFFWZ+1Btxs0rTIeShqQw7xvlyiezxk3i8FdCKGnr7Q3zgUz+HCPiicAQ1HNj50fmGJ6zIfo5mWxiXuzNVvYj8H/6GiqZ04r1THLl1PiD2smJiW9VuLZ/h3hgNe9/ZAcia5PSBniOWrezyoAAHN3oOA81x/NpQkOXPGPio6qmdThq2EnXqdW/dewaRAi4tYH2SujfQMBv2G2OFBMnOYQ1nCyw8Gq3aSjno79J64uGb4K9OYS70xUd744r8a3m14Tww6jp4Sh82hDkpeOnrLiK5154cuVG9dhmUu+Qlv521rHzfHd3vmooQ6phpkdHFerwxybZjA5bzdvCbtJ5pOD4KQikqw9Hlj+6xD1xHO6tecSgVrEpjJ5HjJ1XeeGL83EEEFhzKbwfhOE+P2DjHiyB4EyFXjdR+SRShXFyjc6zlEgPSothUpZX6MLGbMrYT87w9sWdqHMmDtW52H3Hk1N0RIfJpXKh6uhTHPzcel0dFCQVf+TImwq7ahY760kQ7mYN94KqDbO87zm5S4VFNo4vCcgcMs2jcZtolAx6m21HqXsLYBGJ45W4r6dcAQziykqW9DZ4Dupt916UEy+97qLdXe3OwApQd9E5ssado48jyD08gULc7WszmglYo1xOiUC1/dbcDwQd5tPQYw57fL9D6VjcsdAMI3lAACfgAAC9DbnRGmp5p7XEHe6aWu7hB9xd/Rvj6rf6MdAxDDESikwaXieYw5zcTiOTtM38+xHqVaPhV3ZxCmpuUkEt04hgOVF8c9+snTfCTddkZFrJbKfPm/Wi/Jzg89yZH/FhGBUGUjaJqz0vcbvyeBOlrmLJ1GgFnJYBlLj2CVlTOKWwSWEg/gcdfIr0MyXHVjQxl48Qf/X1YzHmRId9yV/Aqi98vSREU03ypyVTrHGxYiyXsgcx4bMGU6nJG/pVUk1pABwhZ0TKWmUzNcxxXHkSeahVFS7QBoHlEQEkh4yDvPbl0l6MH8Oxu4divG0Auw/UKtzlPfYC57Dw6433MGgLPOyS2ww/fNVgUNt0VVwobJ8IFbuD6yxrhiA3+JGRceN9fTcI4PkJmMleIA3L3YBt8m6vD4kxOvRu9mITj2clpN6JTQ8nagR0/7JRPI7NixhJGMA20wU3AzMFXWcAF1/k0CNwuMAn3Odn2psZWIRYgjJK2pscsnqlUWnuQlwH5WcmBGugQVcfw2Is0AXMiLOGLhAdjAPpGtLvGgfC4bjwriSeW2ao8SCeoKwI5x3TNGKKKVwgMNmo4YqxmyTCO5ndNFcFkvNoafg92YERtkp5dQu4knEG/EsWU6fKfZcTVs45tiOR6Xp6lWWQzPYPKDGw+njtSuQ7YA92TTJW5ccw4m/fR7q4HRum6ion57SKYAL2ZtPw3Fu428ZZROpHOA+2xYGSUomIdfGT8GgWNO/tjkBlPhNFJHoEu6HX/3lAqxrYGBB1UP8qp5i33srU0m58UvQsS3O9OxOMEyO12vEu7SdaaaMyP6xxOC1sC7oEFUS7jF+/jnBIVLIGkMwdKWVsuLXLunf4eAxJRCe20NtUgsIdDtZAwf9fj3hjG5LJnnmBdcYJ2PG9K7hKofLGUkQABuoJ6D9ybWqmndieCPMqQahdaB12MzFD69IcquunHbHdSQ7CosGw+KhM4BdkDYQcvuGpMdLq34o7zcyD0rNt8YmA0lpeK5p/hMVA2R/Ec+vRy8FmaWwT7J9OmuZm3GcT8H2jC9yKvQepaOXsu0MqpWeK+uIdGjq8sR/99LL6gN4Vswu5PS8XLbIfCOlKkrVJCHSPm++RuBujxDqSp9R7+wxOm2NMbXo1mZz0B+Q59/lQ4aDDaE2z6POKLqT+15uNWUDlLOO/0ayqvcGVyUHjHdFR7xBdFvOcNVV3y4Kq8jbXKlEmeA7T8/Og+i1j54Ynp9VXPukVuHEZ5bHR5+zZqpGoiRg78WE9B0ZOp3SPXvsy8JbDDD5bcWVJdLrzkCmmUPegG9kM7KqConz0F5gp4x/JdkySwTpVZD/B2DZSqVAIqBCaZO0wAePMzG+aygL/gp4JY1R3qWrufpcyTxJUUM1jFg3J7jC8ni7cNRelL+eBn15AAENTVWKUS4AlU6+r/CyEgOPmITLTYe30FzJqHVQLWQUNQH9i8uwWbpqEHKFs+4cQ4prohJ09BFUnHkVyrFgX2BBltKeujkta/W6MC0gM/eqvWEHxjbkOHWovUE1UYTPh+sGCKd/VooJzE7VBStbCV+R62uaFafgnuh6gsusuFKvKAbY+9oipw3G1KeFz7zS6GgYrqPZBtNHXz2/B9rud5cvUsyA8btWeq2b6cQLpUlNcrbvAk5tTg6XC2tqUmjmFQdoUaLJNTsm2SbhnFfJMK3YzCtq3U/VRmW5yOdrZxg9pW4nMjf6aq/5/tM0TSgYqbkzYUtKfOYynuLKZY17j9U6u832HlygHODNHmrKwDwN6v4v7A/1TEDNXFrTu698NnNI2MkkXiYBHGgXCNeuraanuFXPBkqrLN860nH/f9SFBaU/6JQexFH1opB0O8hGcJ1uyKUfSas+nDCVRD/DIbRvy9n8D6wH8yMUPBxPErKLQkGrl/1PyGIEAg3tOmAmMz8+vtH//Sv2BzqGBVBNFtro+O8NnfE1vgyqslWIp3nGRYUBNxYbfCYXJEvvu1/lto5x1k05oz/AZiuQRR98je/Zn4sploXwKRp0YIPSXoR5aLPuG1ADVLtcTxb3be8s7oW5AyLuvwvvagGPdObtjFSY7L63c0N3+TbKpgew7gnm/yKcCLLWi+W0vIDKVLwWMEdLXWJ1TZUDD79c8FfDb47+oJ98KtsX+VYXnKWVfm5xik+P5F9sbBoCT7D2EKNsYK1ZqRmVpCFSUI3l2XGVfI9BffT/Fz+1WZI5F+ItMG/ExpEZ4l7ryt64PedlqTz5RJtQW+/QBthUrpXV09nGS5F/kNttO7N/jF3xQ4E++hlA8pT+ESZXRQ+GG8rb17gKoeByqZxRYVjr18yw/bl+oNxHmAIsa+LsQkiLw1B//lt9r9KrCdRcIgj8Yviv5XwLd+EQyLT86sTxmGlKTT78Q0X++JNH5PCIp/2n4knZd4WcbWGqqBLTdaaM1nyHz5QMXZh3sAaF/NeseuHkTGtAQHJk/Q6DlH0KPgy/MARUrXeno/9M/wdeb/MW7/UJexoy0BDMcXIc8gBlgYRElhNFjmEVunTmeFIHJilgcqPkMnJdnP89QQO+Ivdt3XRGCX/J/3ceA8qDpAAx5IOlO/airvuqNV1bwvD4eCl4UInXoZV2doq0PjoI1x8nWW6kyJBIP5yKzcRo0gmlM2+Dqqo/Q2tc/aJUoRyvy50Ai2Mc/RdHDeBGl/HxUJveWuRKnUA4HryOgg5FcAU2qll+E+YKkv/m+J8X9iWb/M53yxuKCUZ+01GsHrUXBO8oysB8KAFHOfPcCPXngwo4gCBS0LCgVbe8mqDV6NFsi37F4nCEaLSjwtif6oHxGetH0wEAHh9TQrREFXPQL8U9SFzfr6FejupEXOEABTZE94F+z7j6+HASUXkx04tgFR5d+cMXO8z4tetSG02OYGcLiwdEd1mvbY2/MerI4yz/8jRe7zFhhTfcvk6ZKfGvHncZ/kYKasOt2h1hBeLqkeRVosy+G01QNqQyQz0awQsEUemOKAlN/6kf7/w++Gl8U8hS5bZ3P7DPQhFDjNEsKgPAhPjYmKA4HvhxQ5I7BiBiP2+qSXWaWsk3L4Npvghxoz+Klf7DURBFig3NRKKJziygUYAIeMOfEKX3LtgFR05dQg/byR+XBaI9S85keqq3kfPBgW/HBc5QfbSJPmOHp9wdPTGLmvJWyFA/WyR3ENMi2+a90r5qGsiAofAYtVk4mBbbK4qHuTvg5LG8vjcGhdhwHUMZVoJKmSK8Iv/peqYPBK2DkO+RvOi+Q5/WVaMuIEUNOHrQVIr4yqBOXDpTb9MMoxclu+m/7Bx5ALsZ2y27GtDdeE/UJj5Aclmvrfahk/xNwF0dF6wkwT0KRL7AnjYT5/ibDT3px5LbT+DxCPJB1n8VmVk92nhsaRpeF2cMS6oOYPuJ31YltC8Ijzm9HSdQIvIXvhYL84uPuHf/wYj0pu4L3Nswjw9X6NTK/ezekBDJStJpBbthfdjsv/JIkiJwJYWpU0iZrPTCsH5LfeIrTilX/hojQzNRb0WjWSQ+KkHjSBpVFboRat7cZY2C2FZpXOsRfhTIcsrvSjQcNcxMR+EBtXFl4v8npcYmgFFaFD3x6W1aHC9gS0T5V7dHAAhmb/VAC6Z4N+NO7a/HA9i310H6LsSThQ7OUVBa+UPc1OY8LpWFi54jf4eg++GWMIyvuRMi3daLVabxeuu8/tgBpvuV//pvlXx5+caeROZKPrCiqdoov3MSFlaVQ8GMhy3nMMlIu1lF2vaPQdlp60NKR7pHJG0uzHAUW8mshIKQj718M/wy1VBg0irgA6bXoRyH+anBEpMr1MB0UyDL4HYehgdfeVWDB703eP1snbKvGOIlc1Q+IQzzhphITOv/+f+IZAkyxX24xlj6YcBt/uHvgbhvEQnbm2LoyOehZOAwmry+yH+TSTw25aQrdtHN7/+ILhSZNLEjI8g3X/zwVm1NC6dbVy3uyolQ56JBWkHn+d0Z9vjf++w3/gkfpzXF/Vb0/x24iNLP+rNdhk1WLL2KFcy9O+KQmd1owQPgZr7KhkmdOyZImIrKbIO0sz45u8hae2CHzeokgmiT1d2+4hfWVC8m4Ld1MU6qx6FTnkYYrfEHBb07CtT3D42t4S8W6QRbx9LbfZNpFXlr2Z39pkIrj8qLRLHRVoLJ/ybFV00V/mhQuJHrVrT7buLDdlCxs8fywILAgEbRJwlrRFKv7UhQz2XXrTrkV9uOa+L6ZQeK6bukU+s8dDo6IM4yWdFQvkrBKqWAAA4/kCvxh/FTPPGU3Clzptx2gVCWicwjveiu3FIcwXCZyc+/wxH+XD2/48se2E06+C/PG5rjJ0QEPb4XcH5u0QWNtmB1Gs/3as94YZrscrrrkxnL0cifXCPqMGNi6BgUtSxHunOU0n3WdTEzxfpwLwf9yX7y/IlaBFoieFEGejOTumdpkKABNQMCglZOcRTbro06RQDldudbTsSfbHfbK9aqf9D6Rw0GeW4SRhqo/Cmr1plFFcbpC55FTGLZ19dnYwE6Iky2SKNKXK3J/tpAcG+PK0QYKuqQ3slSSbPKixxZEjiWxUPhKE6V+NDop9mWE4+/mp4ySo9kW0YaCbm7IR9fUtaHOaDy1YfNGoaO1k1ZLycrxf+W26OvTVJ0DeJCcfGnKYFGRsA6/rptUlhJiqN1TIoSSXRSMAFOzWnWpJGkxAVBLJsQmuex64ZAgw+VfC7XTnU+190NRHGqCoZa0ZUsmFByL6/T2cZv7qSdwcpA3dvkJLHCJoOVLLdETpk+hbZgxMfvJ0yDW2pgK7qax0baGYaPbZw0hZr/3QtWmkHlz+B/A7qtXMVHOuu8naazWwAZ3d086gTuUrrDjY2PV4Zagia5EuZTnwzPOdcJakGLPHEK8LFwv24fYKuDBdaNU8a0FBVKz8vSx9GqTsxCMGKOTng36TPKpwC1t8l2ilmtgv5XHGIebqRyKqGRvDmPzMT8YrxF0PJJ9KZz9mQwQgG3Djt0/CYKr4TXsslcdFcdTF8btWd1FddS5scUB0SqWx55kzv7D7vasKk6PEXQnF14E6yZyp/1FkbzLwshSgAxeu2gBqYtMJOSd3l3k8msejyfbz7thy1LgmSJ35xszkp5gxC9hNVZ8hh+GTJLyvZGt4DSqIcEutorirj4MYebfgTWP76R3+ukCIj5x4eBNXT/Za68sBXgY4vsbOw5RJhoVrNgOWgqPMlrNQzW0OVyi77xsXQ/psZ/gIdvqrNIs++XAn5FN6UR6p8mqU+fxL/OK5GRkmwx3n8PU5TUZ7mfX9sOGYo0zgfht2iPZJwIclCqS4YIZMnxUNI5LurxJp4/Rm/xuu68BsVfno53dcHs+jyVTuC+UHiosNBmpkvaclnpsYhswbCsJGFXcyMKEuA5nr+k7394c3rrRaUi9CD3HtUFroVaaeRdN5qbs+ml0w62d3stBB1XzuR5o00bMOtU1bbjSZJpzz/OYL4K7KnKiArYabNRBA3x/PEKSB43R9kjhxrmAAAA=';
