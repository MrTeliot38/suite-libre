// Captures d'écran des fiches du Microsoft Store, en français et en anglais, par Chrome sans fenêtre.
// node outils/captures-windows.mjs APP DOSSIER_TEMPORAIRE [ADRESSE] → docs/microsoft-store-images/APP-LANGUE-N.png
// SPDX-License-Identifier: MPL-2.0
import { spawn } from 'node:child_process';
import fs from 'node:fs';
const [APP, TMP, BASE = `https://mrteliot38.github.io/suite-libre/${APP}/`] = process.argv.slice(2);
const OUT = 'docs/microsoft-store-images', PORT = { texte: 9361, tableur: 9362, diapo: 9363 }[APP];
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const proc = spawn('C:/Program Files/Google/Chrome/Application/chrome.exe', ['--headless=new', `--remote-debugging-port=${PORT}`, `--user-data-dir=${TMP}/cap-${APP}-${Date.now()}`, '--no-first-run', '--hide-scrollbars', 'about:blank'], { stdio: 'ignore' });
setTimeout(() => { console.log(APP, 'trop long'); proc.kill(); process.exit(1); }, 90000).unref();
let t; for (let i = 0; i < 80 && !t; i++) { try { t = (await (await fetch(`http://127.0.0.1:${PORT}/json`)).json()).find((x) => x.type === 'page'); } catch { await sleep(200); } }
const ws = new WebSocket(t.webSocketDebuggerUrl); await new Promise((r) => ws.addEventListener('open', r));
let id = 0; const pend = new Map();
ws.addEventListener('message', (e) => { const m = JSON.parse(e.data); pend.get(m.id)?.(m); pend.delete(m.id); });
const send = (method, params = {}) => new Promise((r) => { pend.set(++id, r); ws.send(JSON.stringify({ id, method, params })); });
const js = async (x) => { const r = await send('Runtime.evaluate', { expression: `(async()=>{const S=(ms)=>new Promise(r=>setTimeout(r,ms));const B=(t)=>[...document.querySelectorAll('button,[role=tab]')].filter(b=>b.offsetParent&&b.textContent.trim().includes(t));${x}})()`, awaitPromise: true, returnByValue: true }); if (r.result?.exceptionDetails) throw new Error(JSON.stringify(r.result.exceptionDetails).slice(0, 600)); return r.result?.result?.value; };
await send('Emulation.setDeviceMetricsOverride', { width: 1440, height: 810, deviceScaleFactor: 2, mobile: false });
let L = 'fr', n = 0;
const T = (fr, en) => (L === 'fr' ? fr : en);
const shot = async () => { await js(`document.querySelectorAll('.ui-toast').forEach(t=>t.remove())`); await sleep(700); const r = await send('Page.captureScreenshot', { format: 'png' }); fs.writeFileSync(`${OUT}/${APP}-${L}-${++n}.png`, Buffer.from(r.result.data, 'base64')); console.log(`${APP}-${L}-${n}`); };
async function open(tpl, theme = 'light') {
  await send('Storage.clearDataForOrigin', { origin: new URL(BASE).origin, storageTypes: 'all' });
  await send('Page.navigate', { url: BASE }); await sleep(1500);
  await js(`localStorage.setItem('suite.lang','${L}');localStorage.setItem('suite.theme','${theme}');localStorage.setItem('suite.install.hide','1')`);
  await send('Page.reload'); await sleep(500);
  for (let i = 0; i < 60 && !(await js(`return !!window.__${APP}&&!!document.querySelector('.ribbon-tab')`).catch(() => 0)); i++) await sleep(200);
  await sleep(900);
  await js(`B(${JSON.stringify(T('Fichier', 'File'))})[0].click();await S(400);B(${JSON.stringify(T('Nouveau', 'New'))})[0]?.click();await S(300);B(${JSON.stringify(tpl)}).at(-1).click();await S(1000)`);
}
const tab = (name) => js(`B(${JSON.stringify(name)})[0].click();await S(400)`);
const run = {
  async texte() {
    await open(T('Compte rendu de réunion', 'Meeting minutes'));
    const rows = T([['Réserver la salle de la prochaine réunion', 'Claire', '15 janvier'], ['Relire et imprimer le tract', 'Karim', '18 janvier'], ['Préparer le budget du trimestre', 'Sophie', '22 janvier']], [['Book the room for the next meeting', 'Claire', '15 January'], ['Proofread and print the leaflet', 'Karim', '18 January'], ['Prepare the budget for the quarter', 'Sophie', '22 January']]);
    const h = T(['Compte rendu de réunion', 'Date :', '8 janvier 2027', 'Lieu :', 'salle des fêtes', 'Présents :', 'Claire, Karim, Sophie, Julien', 'Ordre du jour', 'Bilan de l’année écoulée', 'Préparation de l’assemblée générale', 'Échanges et décisions', 'La fréquentation des permanences a augmenté depuis septembre. Le bureau décide d’en ouvrir une deuxième, le jeudi soir.', 'Actions à mener', 'Action', 'Responsable', 'Échéance'], ['Meeting minutes', 'Date:', '8 January 2027', 'Place:', 'village hall', 'Present:', 'Claire, Karim, Sophie, Julien', 'Agenda', 'Review of the past year', 'Preparing the general meeting', 'Discussion and decisions', 'More people have come to the drop-in sessions since September. The committee decides to open a second one, on Thursday evenings.', 'Action items', 'Action', 'Owner', 'Due date']);
    const html = `<h1>${h[0]}</h1><p><strong>${h[1]}</strong> ${h[2]}<br><strong>${h[3]}</strong> ${h[4]}<br><strong>${h[5]}</strong> ${h[6]}</p><h2>${h[7]}</h2><ol><li><p>${h[8]}</p></li><li><p>${h[9]}</p></li></ol><h2>${h[10]}</h2><p>${h[11]}</p><h2>${h[12]}</h2><table><tr><th><p>${h[13]}</p></th><th><p>${h[14]}</p></th><th><p>${h[15]}</p></th></tr>${rows.map((r) => `<tr>${r.map((c) => `<td><p>${c}</p></td>`).join('')}</tr>`).join('')}</table><p></p>`;
    await js(`window.__texte.editor.commands.setContent(${JSON.stringify(html)});await S(900);window.__texte.editor.commands.setTextSelection(3)`); await shot();
    await open(T('Convocation (publipostage)', 'Meeting invitation (mail merge)')); await tab(T('Publipostage', 'Mailings')); await shot();
  },
  async tableur() {
    await open(T('Trésorerie de section', 'Branch accounts'));
    const c = T(['Cotisations', 'Déplacements', 'Subventions', 'Fournitures', 'Formation', 'Communication'], ['Membership fees', 'Travel', 'Grants', 'Supplies', 'Training', 'Communication']);
    const l = T(['Cotisations de février', 'Train pour la formation régionale', 'Subvention du comité', 'Papeterie et enveloppes', 'Cotisations de mars', 'Formation des élus', 'Affiches pour la mobilisation'], ['February membership fees', 'Train to the regional training', 'Grant from the committee', 'Stationery and envelopes', 'March membership fees', 'Training for representatives', 'Posters for the campaign']);
    const d = ['03/02', '10/02', '18/02', '25/02', '04/03', '12/03', '21/03'].map((x) => x + '/2027');
    const rows = [[0, 980, null, 'R-002'], [1, null, 142.4, 'F-003'], [2, 600, null, 'R-003'], [3, null, 38.9, 'F-004'], [0, 1010, null, 'R-004'], [4, null, 250, 'F-005'], [5, null, 64, 'F-006']].map((r, i) => [d[i], l[i], c[r[0]], r[1], r[2], null, r[3]]);
    await js(`const T=window.__tableur,d=T.cur.doc;${JSON.stringify(rows)}.forEach((row,i)=>row.forEach((v,c)=>{if(v!==null)d.input(6+i,c,String(v)${L === 'fr' ? ".replace('.',',')" : ''})}));d.input(1,2,'1520');await S(300);T.grid.select(4,0);T.grid.refresh()`); await shot();
    await js(`const T=window.__tableur;B(${JSON.stringify(T('Synthèse', 'Summary'))}).at(-1).click();await S(400);T.cur.doc.addChart({id:'c1',kind:'col',data:"'${T('Synthèse', 'Summary')}'!$A$3:$C$12",title:${JSON.stringify(T('Recettes et dépenses par catégorie', 'Income and expenses by category'))},legend:'bottom',x:580,y:40,w:640,h:350});T.grid.select(14,1);T.grid.refresh()`); await shot();
  },
  async diapo() {
    await open(T('Réunion d’information syndicale', 'Union information meeting')); await js(`window.__diapo.cur.deck.go(1)`); await shot();
    await js(`window.__diapo.cur.deck.go(0);window.__diapo.cur.deck.change('x',p=>{p.slides[0].notes=${JSON.stringify(T('Accueillir les collègues, rappeler la durée de la réunion et faire circuler la feuille de présence.', 'Welcome everyone, say how long the meeting will last and pass round the attendance sheet.'))}});document.body.focus();document.body.dispatchEvent(new KeyboardEvent('keydown',{key:'F5',altKey:true,bubbles:true,cancelable:true}));await S(1500)`); await shot();
  },
};
for (L of ['fr', 'en']) { n = 0; await run[APP](); }
await send('Browser.close'); await sleep(500); proc.kill(); process.exit(0);
