/* End-to-end test van de add-in met een nagebootste Outlook.
 * Gebruik:  node test/run.js [map-voor-schermafbeeldingen]
 * Start zelf een webserver op poort 8765 in de hoofdmap (bijv. python3 -m http.server 8765). */
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const BASE = 'http://localhost:8765/';
const SHOTS = process.argv[2] || null;
const MOCK = fs.readFileSync(path.join(__dirname, 'mock-office.js'), 'utf8');
const ME = { displayName: 'Test Gebruiker', emailAddress: 'test.gebruiker@voorbeeld.nl' };
const JAN = { displayName: 'Jan de Vries', emailAddress: 'j.devries@leverancier.nl' };
const MASTER = [['Opmerking', 'Preset0'], ['Actie', 'Preset1'], ['Wacht op info', 'Preset3'], ['Gedelegeerd', 'Preset7'], ['Antwoord verwacht', 'Preset8'], ['Afgerond', 'Preset4'], ['Afgerond (pin)', 'Preset19']].map(([displayName, color]) => ({ displayName, color }));
const SANNE = { displayName: 'Sanne Bakker', emailAddress: 's.bakker@bedrijf.nl' };

let failures = 0, passes = 0;
function check(cond, msg) { if (cond) { passes++; console.log('  ✓ ' + msg); } else { failures++; console.log('  ✗ ' + msg); } }
const iso = (offsetMin = 0) => new Date(Date.now() + offsetMin * 60000).toISOString();
function dstr(n) { const d = new Date(); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); }
function workdays(n) { const d = new Date(); let c = 0; while (c < n) { d.setDate(d.getDate() + 1); if (d.getDay() % 6) c++; } const p = x => String(x).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; }

(async () => {
  const browser = await chromium.launch();
  /* De meeste tests gaan uit van standaard deadlines (sinds 1.14 standaard uit; test 19 controleert dat). */
  const NEW_CTX = browser.newContext.bind(browser);
  browser.newContext = async (o, autoDl = true) => { const c = await NEW_CTX(o); if (autoDl) await c.addInitScript(() => { if (localStorage.getItem('mijnOpvolging.autoDeadline') == null) localStorage.setItem('mijnOpvolging.autoDeadline', 'true'); }); return c; };
  const ctx = await browser.newContext({ reducedMotion: 'reduce', acceptDownloads: true, locale: 'nl-NL', deviceScaleFactor: Number(process.env.SCALE || 1), viewport: { width: 360, height: 820 } });
  await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: BASE });
  await ctx.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
  const errors = [];

  async function open(mode, item, extra = '', viewport, more) {
    const page = await ctx.newPage();
    if (viewport) await page.setViewportSize(viewport);
    page.on('pageerror', e => errors.push(e.message));
    page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
    page.on('dialog', d => d.accept());
    await page.addInitScript(cfg => { window.__MOCK = cfg; }, Object.assign({ me: ME.emailAddress, item, master: MASTER, theme: process.env.THEME }, more || {}));
    await page.goto(`${BASE}app.html?mode=${mode}${extra}`);
    await page.waitForSelector('#app .topnav');
    await page.waitForTimeout(150);
    return page;
  }
  /* keuzelijst (eigen onderdeel) kiezen */
  const pick = async (scope, label, value) => {
    const pg = scope.page ? scope.page() : scope;
    if (await scope.locator(`[role=tablist][aria-label="${label}"], [role=group][aria-label="${label}"], [role=radiogroup][aria-label="${label}"]`).count()) {
      await scope.locator(`[aria-label="${label}"] [data-value="${value}"]`).first().click(); await pg.waitForTimeout(80); return; }
    await scope.locator(`button.dd[aria-label="${label}"]`).first().click(); await pg.locator(`.popover [role=option][data-value="${value}"]`).click(); await pg.waitForTimeout(80); };
  const ddVal = async (p, label) => { const g = p.locator(`[role=tablist][aria-label="${label}"], [role=group][aria-label="${label}"], [role=radiogroup][aria-label="${label}"]`); if (await g.count()) return g.first().getAttribute('data-value'); return p.locator(`button.dd[aria-label="${label}"]`).first().getAttribute('data-value'); };
  const mark = async (pg, key) => { await pg.click(`.qs[data-status="${key}"]`); await pg.waitForTimeout(250); };
  const plusDays = (str, n) => { const d = new Date(str + 'T12:00:00'); d.setDate(d.getDate() + n); const q = x => String(x).padStart(2, '0'); return `${d.getFullYear()}-${q(d.getMonth() + 1)}-${q(d.getDate())}`; };
  const okModal = async p => { await p.locator('.overlay [data-ok]').click(); await p.waitForTimeout(120); };
  const data = p => p.evaluate(() => JSON.parse(localStorage.getItem('mijnOpvolging.v1') || '{"items":{}}'));
  const items = async p => Object.values((await data(p)).items);
  const shot = async (p, name) => { if (SHOTS) await p.screenshot({ path: path.join(SHOTS, name) }); };

  /* 1. Mail schrijven ------------------------------------------------ */
  console.log('1. Mail schrijven met "Antwoord verwacht"');
  let p = await open('compose', { compose: true, subject: 'Offerte project Zonnepark', to: [JAN] });
  check(await p.locator('.check.on').count() === 1, 'vinkje "Opvolgen" staat standaard aan');
  check(await ddVal(p, 'Status') === 'antwoord', 'standaardstatus is Antwoord verwacht');
  check(await p.locator('.chip.on', { hasText: '3 werkdg' }).count() === 1, 'standaard deadline is 3 werkdagen');
  check(await p.locator('.pills .pl.on i').evaluate(e => getComputedStyle(e).backgroundColor) === 'rgb(135, 100, 184)', 'statuskleur uit jouw Outlook-categorie (Antwoord verwacht = paars)');
  await p.fill('textarea', 'Offerte nodig vóór MT-overleg van donderdag.');
  await shot(p, '01-schrijven.png');
  check(await p.locator('button:has-text("Opslaan")').count() === 0, 'geen Opslaan-knop meer nodig');
  const t0 = Date.now(); await p.waitForSelector('.csaved.ok', { timeout: 4000 }).catch(() => {}); console.log('    (opslaan duurde ' + (Date.now() - t0) + ' ms extra)');
  check(await p.locator('.csaved.ok').count() === 1, 'automatisch opgeslagen (groene melding)');
  let its = await items(p);
  check(its.length === 1 && its[0].type === 'antwoord', 'item "Antwoord verwacht" aangemaakt');
  check(its[0].deadline === workdays(3), 'deadline = 3 werkdagen (' + its[0].deadline + ')');
  check(its[0].note && its[0].note.text.startsWith('Offerte nodig'), 'opmerking staat in het opmerkingenveld');
  const calls = await p.evaluate(() => window.__CALLS);
  check(calls.some(c => c[0] === 'props' && c[2].moKey === its[0].id), 'concept gekoppeld via eigen eigenschap');
  check(calls.some(c => c[0] === 'cat+' && c[1][0] === 'Antwoord verwacht'), 'jouw categorie "Antwoord verwacht" gezet');
  check(!calls.some(c => c[0] === 'master+' && c[1].includes('Antwoord verwacht')), 'bestaande categorie niet opnieuw aangemaakt');
  check(/deadline/.test(await p.evaluate(() => window.__NOTICE) || ''), 'melding boven de mail');
  await p.close();

  p = await open('read', null);
  await p.evaluate(() => { const s = JSON.parse(localStorage.getItem('__mockProps')); s['sent-1'] = s['draft']; localStorage.setItem('__mockProps', JSON.stringify(s)); });
  await p.close();

  /* 2. Verzonden mail openen ---------------------------------------- */
  console.log('2. Verzonden mail openen');
  p = await open('read', { itemId: 'sent-1', conversationId: 'conv-1', subject: 'Offerte project Zonnepark', from: ME, to: [JAN], date: iso(1), categories: ['Antwoord verwacht'] });
  its = await items(p);
  check(its[0].mainItemId === 'sent-1' && its[0].conversationId === 'conv-1', 'verzonden mail gekoppeld (id + gesprek)');
  check(await ddVal(p, 'Status') === 'antwoord', 'paneel toont "Antwoord verwacht"');
  check(await p.locator('.curnote textarea').inputValue() === 'Offerte nodig vóór MT-overleg van donderdag.', 'opmerkingenveld toont huidige opmerking');

  /* 3. Antwoord + opmerking bijwerken -------------------------------- */
  console.log('3. Antwoord ontvangen en opmerking bijwerken');
  await p.evaluate(() => localStorage.setItem('mijnOpvolging.replyAct2', 'true'));   /* automatisch omzetten staat standaard uit; hier aan */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'reply-1', conversationId: 'conv-1', subject: 'RE: Offerte project Zonnepark', from: JAN, to: [ME], date: iso(5), categories: ['Antwoord verwacht'] });
  await p.waitForTimeout(300);
  check(await p.locator('.bar.ok', { hasText: 'antwoord waarop je wachtte' }).count() === 1, 'melding "dit is het antwoord waarop je wachtte"');
  check((await items(p))[0].seenReplies.includes('reply-1') && (await items(p))[0].log.every(e => e.kind === 'note'), 'antwoord onthouden, maar niet in het logboek (alleen opmerkingen)');
  its = await items(p);
  check(its[0].type === 'actie' && its[0].deadline === workdays(1) && its[0].replyPending, 'antwoord binnen: status naar Actie met deadline 1 werkdag');
  check(await p.locator('.bar.ok', { hasText: 'Status is nu Actie' }).count() === 1, 'melding noemt de nieuwe status');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'cat+' && c[1][0] === 'Actie'), 'antwoordmail krijgt categorie Actie');
  await p.click('.topnav .tab:has-text("Overzicht")'); await p.waitForTimeout(150);
  check(/Antwoord binnen/i.test((await p.locator('.grp').allInnerTexts())[0] || '') && await p.locator('.it:has-text("Offerte project Zonnepark")').count() === 1, 'overzicht: groep "Antwoord binnen" bovenaan (ook in Postvak IN)');
  await shot(p, '17-antwoord-binnen.png');
  await p.click('.topnav .tab:has-text("Deze mail")'); await p.waitForTimeout(150);
  check(await p.locator('.curnote button').count() === 0, 'geen knop Bijwerken meer: opmerking slaat zichzelf op');
  await p.fill('.curnote textarea', 'Prijs is 8% hoger dan vorig jaar — navragen bij inkoop.');
  await p.waitForTimeout(1300);
  check(await p.locator('.nsaved.ok').count() === 1, 'opmerking automatisch opgeslagen (groen vinkje)');
  await p.locator('.curnote textarea').blur(); await p.waitForTimeout(500);
  await p.fill('.curnote textarea', 'Sanne akkoord, besteld');
  await p.waitForTimeout(1300);
  await p.fill('.curnote textarea', 'Sanne akkoord, besteld bij Jan.');
  await p.keyboard.press('Control+Enter'); await p.waitForTimeout(150);
  await p.locator('.curnote textarea').blur(); await p.waitForTimeout(500);
  its = await items(p);
  check(its[0].note.text === 'Sanne akkoord, besteld bij Jan.', 'opmerkingenveld bevat de nieuwste opmerking');
  check(its[0].log.filter(e => e.kind === 'note').length === 2 && its[0].log.some(e => e.kind === 'note' && e.text.startsWith('Offerte nodig')) && !its[0].log.some(e => e.text === 'Sanne akkoord, besteld'), 'vorige opmerkingen staan in het logboek (geen tussenstanden)');
  check(await p.locator('.logbox .lx').count() === 0 && await p.locator('.logbox .ev.note').count() === 2, 'logboek altijd open, zonder inklappen: toont de eerdere opmerkingen');
  await shot(p, '02-antwoord-ontvangen.png');
  await p.locator('.ev.note .acts button[title="Bewerken"]').first().click();
  await p.locator('.ev textarea').fill('Prijs is 8% hoger (bevestigd).');
  await p.click('.ev button:has-text("Opslaan")'); await p.waitForTimeout(100);
  check(await p.locator('.loghead input[type=checkbox]').count() === 0 && await p.locator('.ev.sys, .ev.reply').count() === 0 && await p.locator('.ev.note').count() >= 1, 'logboek: alleen opmerkingen, geen vinkje meer');
  check((await items(p))[0].log.some(e => e.kind === 'note' && e.edited && e.text.includes('bevestigd')), 'eerdere opmerking bewerkt');
  { const before = (await items(p))[0]; const cur = before.note.text; const oldE = before.log.find(e => e.kind === 'note' && e.edited);
    await p.locator('.ev.note', { hasText: 'bevestigd' }).locator('button[title="Terugzetten als huidige opmerking"]').click(); await p.waitForTimeout(150);
    const after = (await items(p))[0];
    check(after.note.text === oldE.text && after.log.some(e => e.kind === 'note' && e.text === cur) && !after.log.some(e => e.id === oldE.id), 'eerdere opmerking terugzetten: wordt de huidige, de oude huidige gaat naar het logboek');
    await p.locator('.ev.note', { hasText: cur }).locator('button[title="Terugzetten als huidige opmerking"]').click(); await p.waitForTimeout(150);
    check((await items(p))[0].note.text === cur, 'en weer terug'); }
  await p.evaluate(d => window.__selectItem(d), { itemId: 'reply-1', conversationId: 'conv-1', subject: 'RE: Offerte project Zonnepark', from: JAN, to: [ME], date: iso(5), categories: ['Antwoord verwacht'] });
  await p.waitForTimeout(200);
  check((await items(p))[0].seenReplies.filter(x => x === 'reply-1').length === 1, 'antwoord niet dubbel verwerkt');

  /* 4. Inboxmail: direct status kiezen ------------------------------ */
  console.log('4. Nieuwe mail in Postvak IN markeren');
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-2', conversationId: 'conv-2', subject: 'Planning Q1', from: SANNE, to: [ME], date: iso(-60) });
  await p.waitForTimeout(200);
  check(await p.locator('.qs:not(.del)').count() >= 4 && await p.locator('.qs.on').count() === 0, 'niet-gemarkeerde mail toont statusknoppen');
  check(await p.locator('.qs:not(.del)').count() === 4 && await p.locator('.qs[data-status="done"]').count() === 1 && await p.locator('.qs[data-status="opmerking"]').count() === 0 && await p.locator('button:has-text("Opslaan")').count() === 0, 'drie statusknoppen + Afgerond (geen status Opmerking meer)');
  await shot(p, '03-nieuwe-mail.png');
  await mark(p, 'antwoord');
  let pl = (await items(p)).find(i => i.subject === 'Planning Q1');
  check(pl && pl.type === 'antwoord', 'één klik: mail staat als "Antwoord verwacht" in overzicht');
  check(await p.locator('.toast .tact', { hasText: 'Ongedaan maken' }).count() === 1, 'melding met Ongedaan maken');
  await p.fill('.curnote textarea', 'Feedback geven op versie 1.'); await p.locator('.curnote textarea').blur(); await p.waitForTimeout(500);
  pl = (await items(p)).find(i => i.subject === 'Planning Q1');
  check(pl.note && pl.note.text === 'Feedback geven op versie 1.', 'opmerking daarna toegevoegd');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'cat+' && c[1][0] === 'Antwoord verwacht'), 'categorie "Antwoord verwacht" gezet');
  await pick(p, 'Status', 'actie'); await p.waitForTimeout(200);
  pl = (await items(p)).find(i => i.subject === 'Planning Q1');
  check(pl.type === 'actie' && pl.deadline === workdays(3), 'status Actie krijgt standaard deadline');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'cat-' && c[1].includes('Antwoord verwacht')), 'oude categorie verwijderd bij statuswissel');

  /* 4b. Gedelegeerd met "aan wie" ----------------------------------- */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-3', conversationId: 'conv-3', subject: 'Storing printer 2e verdieping', from: SANNE, to: [ME], date: iso(-30) });
  await p.waitForTimeout(200);
  await mark(p, 'gedelegeerd');
  await p.fill('input[placeholder="Naam van de collega"]', 'Kees (IT)'); await p.press('input[placeholder="Naam van de collega"]', 'Tab'); await p.waitForTimeout(200);
  const del = (await items(p)).find(i => i.subject.startsWith('Storing printer'));
  check(del && del.type === 'gedelegeerd' && del.delegatedTo === 'Kees (IT)' && del.deadline === workdays(3), 'Gedelegeerd aan Kees met deadline');

  /* 4b2. Ongedaan maken */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-9', conversationId: 'conv-9u', subject: 'Per ongeluk gemarkeerd', from: SANNE, to: [ME], date: iso(-15) });
  await p.waitForTimeout(200); await mark(p, 'actie');
  check((await items(p)).some(i => i.subject === 'Per ongeluk gemarkeerd'), 'gemarkeerd');
  await p.click('.toast .tact'); await p.waitForTimeout(250);
  check(!(await items(p)).some(i => i.subject === 'Per ongeluk gemarkeerd') && await p.locator('.qs:not(.del)').count() === 4, 'Ongedaan maken haalt de mail weer weg');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'cat-' && c[1].includes('Actie')), 'categorie weer van de mail gehaald');

  /* 4b3. Eén mail verwijderen met de rode knop (net als bij meerdere mails) */
  check(await p.locator('.qs.del').count() === 1, 'losse mail (nog niet in overzicht): rode knop Verwijderen');
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-9b', conversationId: 'conv-9b', subject: 'Eén mail weg', from: SANNE, to: [ME], date: iso(-15) });
  await p.waitForTimeout(200); await mark(p, 'actie');
  check(await p.locator('.b.del').count() === 1 && await p.locator('.b.del').evaluate(e => e.getBoundingClientRect().top) > await p.locator('.b.done.pri').evaluate(e => e.getBoundingClientRect().top), 'losse mail in overzicht: rode knop Verwijderen onder Afgerond');
  const nCalls = (await p.evaluate(() => window.__CALLS)).length;
  await p.click('.b.del'); await p.waitForTimeout(150);
  check(await p.locator('.overlay:has-text("Weet je het zeker")').count() === 1, 'losse mail verwijderen: eerst "Weet je het zeker?"');
  await okModal(p); await p.waitForTimeout(400);
  check(!(await items(p)).some(i => i.subject === 'Eén mail weg') && (await p.evaluate(() => window.__CALLS)).slice(nCalls).some(c => c[0] === 'cat-' && c[1].includes('Actie')) && await p.locator('.qs:not(.del)').count() === 4, 'losse mail verwijderd: uit overzicht en categorie van de mail');

  /* 4b3. Mail zonder status direct op Afgerond */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-10', conversationId: 'conv-10', subject: 'Al geregeld', from: SANNE, to: [ME], date: iso(-12) });
  await p.waitForTimeout(200); await mark(p, 'done');
  const ag = (await items(p)).find(i => i.subject === 'Al geregeld');
  check(ag && ag.status === 'afgerond' && ag.doneAt && !ag.deadline, 'mail zonder categorie direct op Afgerond');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'cat+' && c[1][0] === 'Afgerond'), 'categorie Afgerond op de mail gezet');

  /* 4c. Snelle stap in Outlook: categorie gewijzigd buiten de add-in */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-3', conversationId: 'conv-3', subject: 'Storing printer 2e verdieping', from: SANNE, to: [ME], date: iso(-30), categories: ['Afgerond'] });
  await p.waitForTimeout(250);
  check((await items(p)).find(i => i.id === del.id).status === 'afgerond', 'categorie "Afgerond" via snelle stap wordt overgenomen');
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-4', subject: 'Budget 2027', from: SANNE, to: [ME], date: iso(-20), categories: ['Wacht op info'] });
  await p.waitForTimeout(200);
  check(!(await items(p)).some(i => i.subject === 'Budget 2027'), 'standaard: klikken op een mail met categorie zet hem NIET vanzelf in het overzicht');
  check(await p.locator('.qs.on[data-status="antwoord"]').count() === 1, 'oude categorie "Wacht op info" telt als Antwoord verwacht');
  await p.evaluate(() => localStorage.setItem('mijnOpvolging.autoCat', 'true'));
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-4', subject: 'Budget 2027', from: SANNE, to: [ME], date: iso(-20), categories: ['Wacht op info'] });
  await p.waitForTimeout(250);
  const bud = (await items(p)).find(i => i.subject === 'Budget 2027');
  check(bud && bud.type === 'antwoord' && bud.log.every(e => e.kind === 'note'), 'categorie gezet in Outlook (lint/rechtermuisklik): mail staat vanzelf in het overzicht');
  check(await ddVal(p, 'Status') === 'antwoord' && await p.locator('.curnote').count() === 1, 'paneel toont de mail met status Antwoord verwacht');
  { const cw = await p.evaluate(() => window.__CALLS); check(cw.some(c => c[0] === 'cat-' && c[1].includes('Wacht op info')) && cw.some(c => c[0] === 'cat+' && c[1][0] === 'Antwoord verwacht'), 'mail krijgt categorie Antwoord verwacht i.p.v. Wacht op info'); }
  /* categorie kiezen terwijl de mail al open staat: paneel pakt het op zonder opnieuw te klikken */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'in-5', subject: 'Verhuizing archief', from: SANNE, to: [ME], date: iso(-10) });
  await p.waitForTimeout(200);
  check(await p.locator('.qs.on').count() === 0 && await p.locator('.qs:not(.del)').count() >= 4, 'mail zonder categorie: nog niet in het overzicht');
  await p.evaluate(() => Office.context.mailbox.item._cats.push('Actie'));
  await p.waitForTimeout(3500);
  const arch = (await items(p)).find(i => i.subject === 'Verhuizing archief');
  check(arch && arch.type === 'actie' && await ddVal(p, 'Status') === 'actie', 'categorie via het lint terwijl de mail open staat: verschijnt binnen enkele seconden');
  await p.evaluate(() => { const c = Office.context.mailbox.item._cats; c.splice(0, c.length, 'Afgerond'); });
  await p.waitForTimeout(3500);
  check((await items(p)).find(i => i.subject === 'Verhuizing archief').status === 'afgerond', 'categorie Afgerond via het lint: mail wordt afgerond');
  await p.evaluate(() => localStorage.removeItem('mijnOpvolging.autoCat'));
  await p.evaluate(id => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); for (const k of Object.keys(d.items)) if (['Budget 2027', 'Verhuizing archief', 'Al geregeld'].includes(d.items[k].subject)) { delete d.items[k]; (d.deleted = d.deleted || {})[k] = new Date(Date.now() + 1000).toISOString(); } localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('#app .topnav');

  /* 5. Verzonden mail achteraf markeren ------------------------------ */
  console.log('5. Verzonden mail achteraf markeren');
  await p.evaluate(d => window.__selectItem(d), { itemId: 'sent-9', conversationId: 'conv-9', subject: 'Aanvraag toegang SharePoint', from: ME, to: [{ displayName: 'Servicedesk', emailAddress: 'servicedesk@bedrijf.nl' }], date: iso(-1440) });
  await p.waitForTimeout(200);
  await mark(p, 'antwoord');
  await p.click('.chip:has-text("1 week")'); await p.waitForTimeout(200);
  const sp = (await items(p)).find(i => i.subject === 'Aanvraag toegang SharePoint');
  check(sp && sp.type === 'antwoord' && sp.deadline === dstr(7) && sp.direction === 'verstuurd', 'verzonden mail achteraf op "Antwoord verwacht" met deadline');

  /* 6. Overzicht (smal) ---------------------------------------------- */
  console.log('6. Overzicht in het paneel');
  await p.evaluate(({ dstr0, dstrm3, dstrm1, dstr7 }) => {
    const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1'));
    const mk = (id, type, subject, dir, who, deadline, note, extra) => {
      const now = Date.now();
      d.items[id] = Object.assign({ id, type, status: 'open', subject, direction: dir, contacts: [who], mailDate: new Date(now - 86400000 * 5).toISOString(), deadline,
        conversationId: 'c-' + id, itemIds: ['m-' + id], mainItemId: 'm-' + id, note: note ? { id: id + 'n', ts: new Date(now - 3600000).toISOString(), text: note } : null, delegatedTo: '', log: [],
        created: new Date(now - 86400000 * 5).toISOString(), updated: new Date(now - 3600000).toISOString() }, extra || {});
    };
    mk('x1', 'antwoord', 'Contract leverancier', 'verstuurd', { name: 'Piet Jansen', email: 'p.jansen@x.nl' }, dstrm3, 'Bellen als er niks komt');
    mk('x2', 'wachtinfo', 'Factuur 2026-118', 'ontvangen', { name: 'Administratie', email: 'adm@x.nl' }, dstrm1, 'Wacht op ordernummer');
    mk('x3', 'opmerking', 'Parkeren vanaf januari', 'ontvangen', { name: 'Facilitair', email: 'fac@x.nl' }, null, 'Pas aanvragen vóór 20 dec');
    mk('x4', 'opmerking', 'Kerstborrel 18 december', 'ontvangen', { name: 'HR', email: 'hr@x.nl' }, null, 'Aangemeld met partner');
    mk('x5', 'actie', 'Kerstpakketten bestellen', 'ontvangen', { name: 'Inkoop', email: 'ink@x.nl' }, dstr7, 'Aantal: 42');
    mk('x6', 'gedelegeerd', 'Jaarplanning 2027', 'ontvangen', { name: 'Directie', email: 'dir@x.nl' }, dstr0, null, { delegatedTo: 'Sanne' });
    mk('x7', 'actie', 'Beoordeling stagiair', 'ontvangen', { name: 'Linda Smit', email: 'l.smit@x.nl' }, null, 'Formulier ingevuld en verstuurd', { status: 'afgerond', doneAt: new Date().toISOString() });
    localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d));
  }, { dstr0: dstr(0), dstrm3: dstr(-3), dstrm1: dstr(-1), dstr7: dstr(6) });
  await p.click('.topnav .tab:has-text("Overzicht")'); await p.waitForTimeout(100);
  await p.close();
  p = await open('read', { itemId: 'reply-1', conversationId: 'conv-1', subject: 'RE: Offerte project Zonnepark', from: JAN, to: [ME], date: iso(5), categories: ['Antwoord verwacht'] });
  check(await p.locator('.topnav .tab.on', { hasText: 'Overzicht' }).count() === 1, 'laatst gekozen tabblad wordt onthouden');
  check(await ddVal(p, 'Filter op map') === 'in', 'mail uit Postvak IN: overzicht start in Postvak IN');
  await pick(p, 'Filter op map', '');
  check(/2 te laat/.test(await p.locator('.topnav .tab', { hasText: 'Overzicht' }).innerText()), 'tabblad toont "Overzicht · 2 te laat"');
  const groups = await p.locator('.grp').allInnerTexts();
  check(/te laat/i.test(groups[0]), 'eerste groep is "Te laat"');
  check(await p.locator('.it').count() === 9, 'alle 9 open mails in de lijst');
  check((await items(p)).find(i => i.subject === 'Factuur 2026-118').type === 'antwoord' && !(await data(p)).statuses.some(x => x.key === 'wachtinfo'), 'oude status "Wacht op info" omgezet naar Antwoord verwacht');
  check(await p.locator('.it .ln', { hasText: 'Bellen als er niks komt' }).count() === 1, 'huidige opmerking zichtbaar in de lijst');
  { const subj = async () => (await p.locator('.it .s').allInnerTexts());
    const first = await subj();
    await p.click('button.dd[aria-label="Sorteren"]'); await p.click('.popover .ddo[data-value="ontvangen"]'); await p.waitForTimeout(150);
    const byDate = await subj();
    const exp = (await items(p)).filter(i => i.status !== 'afgerond').sort((x, y) => (y.mailDate || y.created || '').localeCompare(x.mailDate || x.created || '')).map(i => i.subject.replace(/^\s*(re|aw|antw|fw|fwd)\s*:\s*/i, ''));
    check(await p.locator('.grp').count() === 0 && byDate.length === 9 && JSON.stringify(byDate) === JSON.stringify(exp), 'sorteren op datum ontvangen: nieuwste bovenaan, zonder groepen');
    await p.click('button.dd[aria-label="Sorteren"]'); await p.click('.popover .ddo[data-value="deadline"]'); await p.waitForTimeout(150);
    check(await p.locator('.grp').count() > 0 && JSON.stringify(await subj()) === JSON.stringify(first), 'sorteren op prioriteit: weer groepen en dezelfde volgorde als eerst'); }
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(120);
  await p.locator('input[aria-label="Opmerking tonen in de lijst van het zijpaneel"]').uncheck(); await p.waitForTimeout(100);
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(150);
  check(await p.locator('.it .ln').count() === 0 && await p.locator('.it').count() === 9, 'instelling uit: geen opmerkingen in de lijst van het paneel');
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(120);
  await p.locator('input[aria-label="Opmerking tonen in de lijst van het zijpaneel"]').check(); await p.waitForTimeout(100);
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(150);
  check(await p.locator('.it .ln', { hasText: 'Bellen als er niks komt' }).count() === 1, 'instelling weer aan: opmerking weer zichtbaar');
  check(await p.locator('.it:has-text("Contract leverancier") .due.late span').innerText() === '3 dg te laat', 'deadline rood met "3 dg te laat"');
  check(await p.locator('.it:has-text("Jaarplanning 2027") .due.today b').innerText() === 'Vandaag', 'deadline vandaag oranje: "Vandaag"');
  check(/^over \d+ dg$/.test(await p.locator('.it:has-text("Kerstpakketten") .due span').innerText()), 'ruim op tijd: "over 6 dg"');
  check(await p.locator('.it:has-text("Jaarplanning 2027") .c').innerText() === 'Directie → Sanne', 'rij: alleen de naam, gedelegeerd met pijl');
  await p.evaluate(d => window.__selectItem(d), { itemId: 'm-x1', conversationId: 'c-x1', subject: 'Contract leverancier', from: ME, to: [{ displayName: 'Piet Jansen', emailAddress: 'p.jansen@x.nl' }], date: new Date().toISOString() });
  await p.waitForTimeout(250);
  check(await p.locator('.topnav .tab.on', { hasText: 'Deze mail' }).count() === 1 && await p.locator('.curnote textarea').inputValue() === 'Bellen als er niks komt', 'paneel springt mee naar de gekozen mail');
  await p.click('.topnav .tab:has-text("Overzicht")'); await p.waitForTimeout(100);
  check(await ddVal(p, 'Filter op map') === 'sent', 'verzonden mail: overzicht opent in Verzonden items');
  await pick(p, 'Filter op map', '');
  await shot(p, '04-overzicht-paneel.png');
  await p.click('.filter:has-text("Te laat")');
  check(await p.locator('.it').count() === 2, 'filter Te laat: 2 mails');
  await p.click('.filter:has-text("Open")');
  await p.click('.chf.note'); await p.waitForTimeout(80);
  check(await p.locator('.it').count() === Number(await p.locator('.chf.note em').innerText()) && await p.locator('.it:has-text("Parkeren vanaf januari")').count() === 1, 'filter Opmerking: mails met een opmerking');
  await p.click('.chf.note'); await p.waitForTimeout(80);
  check((await items(p)).find(i => i.subject === 'Parkeren vanaf januari').type === 'actie', 'oude status Opmerking omgezet naar Actie');
  await pick(p, 'Filter op status', 'gedelegeerd');
  check(await p.locator('.it').count() === 1, 'filter Gedelegeerd: 1 mail');
  await pick(p, 'Filter op status', '');
  check(await p.locator('.segs .sg', { hasText: 'Afgerond' }).count() === 0, 'tabblad Afgerond is weg');
  await p.fill('.search input', 'directie');
  check(await p.locator('.it').count() === 1, 'zoeken vindt op naam');
  await p.fill('.search input', '');
  await p.click('.it:has-text("Contract leverancier")');
  check(await p.locator('h2', { hasText: 'Contract leverancier' }).count() === 1, 'detail geopend');
  await p.click('button:has-text("Open mail")');
  check((await p.evaluate(() => window.__OPENED)) === 'm-x1', 'Open mail opent de juiste mail');
  await p.waitForTimeout(300);
  check(/m-x1/.test(await p.locator('iframe.mailframe').evaluate(f => f.contentDocument.body.innerText)) && await p.locator('button:has-text("Openen in Outlook")').count() === 0, 'paneel: mailvoorbeeld staat standaard aan, zonder dubbele knop Openen in Outlook');
  { await p.evaluate(() => localStorage.setItem('mijnOpvolging.panePreview', 'false')); await p.click('.back'); await p.click('.it:has-text("Contract leverancier")'); await p.waitForTimeout(150);
    const uit = await p.locator('iframe.mailframe').count() === 0 && await p.locator('.reader').count() === 0;
    await p.evaluate(() => localStorage.removeItem('mijnOpvolging.panePreview')); await p.click('.back'); await p.click('.it:has-text("Contract leverancier")'); await p.waitForTimeout(300);
    check(uit && await p.locator('iframe.mailframe').count() === 1, 'instelling "Mailvoorbeeld tonen in het zijpaneel": uit = geen voorbeeld, aan = voorbeeld'); }
  { /* instelling: klik op een mail in het overzicht opent hem ook in Outlook (standaard uit) */
    await p.click('.back'); await p.evaluate(() => { window.__OPENED = null; });
    await p.click('.it:has-text("Contract leverancier")'); await p.waitForTimeout(100);
    const uit = await p.evaluate(() => window.__OPENED);
    await p.click('.back'); await p.evaluate(() => { localStorage.setItem('mijnOpvolging.openOnClick', 'true'); });
    await p.click('.it:has-text("Contract leverancier")'); await p.waitForTimeout(100);
    check(uit === null && await p.evaluate(() => window.__OPENED) === 'm-x1' && await p.locator('h2', { hasText: 'Contract leverancier' }).count() === 1, 'instelling "klik opent mail in Outlook": standaard uit; aan = mail opent in Outlook en detail blijft in het paneel');
    await p.evaluate(() => { localStorage.removeItem('mijnOpvolging.openOnClick'); }); }
  await p.click('button.b.done:has-text("Afgerond")'); await p.waitForTimeout(100);
  check((await items(p)).find(i => i.id === 'x1').status === 'afgerond', 'Afgerond werkt');
  await p.click('button:has-text("Heropenen")'); await p.waitForTimeout(100);
  check((await items(p)).find(i => i.id === 'x1').status === 'open', 'Heropenen werkt');
  await p.click('.back');
  await p.click('button[title="Groot venster"]');
  check(/mode=dialog/.test(await p.evaluate(() => window.__DIALOG) || ''), 'groot venster wordt geopend');
  await p.waitForFunction(() => window.__DLG_HANDLERS && window.__DLG_HANDLERS.dialogMessageReceived, null, { timeout: 3000 });
  { const send = (origin, itemId) => p.evaluate(([o, id]) => { window.__OPENED = null; window.__DLG_HANDLERS.dialogMessageReceived({ message: JSON.stringify({ type: 'open', itemId: id }), origin: o }); }, [origin, itemId]);
    await send('https://kwaadwillend.test', 'vreemd-1'); await p.waitForTimeout(100);
    const vreemd = await p.evaluate(() => window.__OPENED);
    await send(await p.evaluate(() => location.origin), 'eigen-1'); await p.waitForTimeout(100);
    check(vreemd === null && await p.evaluate(() => window.__OPENED) === 'eigen-1', 'groot venster: berichten van een vreemde herkomst worden genegeerd, van de eigen site niet'); }
  await p.close();

  /* 7. Groot venster -------------------------------------------------- */
  console.log('7. Groot venster (dialoog)');
  p = await open('dialog', null, '', { width: 1240, height: 780 });
  /* het venster heeft eigen opslag: maak die leeg, en geef de gegevens van het "paneel" mee */
  const pd = await p.evaluate(() => { const d = localStorage.getItem('mijnOpvolging.v1'); localStorage.removeItem('mijnOpvolging.v1'); return d; });
  await p.addInitScript(d => { window.__PANEL_DATA = d; window.__PANEL_COLORS = { 'Actie': 'Preset8', 'Gedelegeerd': 'Preset3' }; try { localStorage.removeItem('mijnOpvolging.v1'); localStorage.removeItem('mijnOpvolging.catColors'); } catch (e) {} }, pd);
  await p.reload(); await p.waitForSelector('.it');
  check(await p.locator('.it').count() >= 9, 'groot venster haalt gegevens op bij het paneel (eigen opslag leeg)');
  check(await p.locator('.chf[data-value="actie"] i').evaluate(e => getComputedStyle(e).backgroundColor) === 'rgb(135, 100, 184)' && await p.locator('.chf[data-value="gedelegeerd"] i').evaluate(e => getComputedStyle(e).backgroundColor) === 'rgb(242, 200, 17)', 'groot venster gebruikt jouw categoriekleuren uit het paneel');
  await p.click('.it:has-text("Offerte project Zonnepark")');
  check(await p.locator('.detcol h2', { hasText: 'Offerte project Zonnepark' }).count() === 1, 'lijst en details naast elkaar');
  await p.waitForTimeout(300);
  const fr = async () => p.locator('.detcol iframe.mailframe').evaluate(f => f.contentDocument.body.innerText);
  check(/reply-1/.test(await fr()), 'leesvenster toont de mail (standaard het antwoord)');
  await p.click('.detcol .segb:has-text("Jouw mail")'); await p.waitForTimeout(300);
  check(/sent-1/.test(await fr()), 'wisselen naar je eigen verzonden mail');
  const yNote = await p.locator('.detcol .curnote').evaluate(e => e.getBoundingClientRect().top), yRead = await p.locator('.detcol .reader').evaluate(e => e.getBoundingClientRect().top), yLog = await p.locator('.detcol .logbox').first().evaluate(e => e.getBoundingClientRect().top);
  check(yNote < yLog && yLog < yRead, 'opmerking, status en logboek bovenaan, leesvenster onderaan');
  check(await p.locator('.dlgnav .kpibar .k').count() === 4 && await p.locator('.dlgnav .search').count() === 1, 'groot venster: tellers en zoekbalk in de bovenbalk');
  check(await p.locator('.dwh .tb button:has-text("+1 dag")').count() === 1 && await p.locator('.logbox .lx').count() === 0, 'alles op één regel, logboek zonder inklapknop');
  check((await p.locator('.it:has-text("Offerte project Zonnepark") .c').innerText()).startsWith('Jan de Vries'), 'rij toont alleen de naam');
  await p.locator('.detcol .reader').scrollIntoViewIfNeeded(); await shot(p, '20-leesvenster.png');
  await shot(p, '05-overzicht-groot.png');
  await p.click('.detcol button:has-text("Open in Outlook")');
  const mp = (await p.evaluate(() => window.__CALLS)).filter(c => c[0] === 'messageParent').map(c => JSON.parse(c[1]));
  check(mp.some(m => m.type === 'open' && m.itemId === 'sent-1'), 'Open mail vanuit groot venster gaat via Outlook');
  await p.click('.detcol button.b.done:has-text("Afgerond")'); await p.waitForTimeout(150);
  const back = JSON.parse(await p.evaluate(() => window.__PANEL_DATA));
  check(Object.values(back.items).find(i => i.subject === 'Offerte project Zonnepark').status === 'afgerond', 'wijziging in groot venster gaat terug naar het paneel');
  check(await p.locator('button[title="Back-up en herstel"]').count() === 0, 'back-up alleen in het paneel');
  await p.close();
  p = await open('read', null, '&tab=overzicht');
  await p.evaluate(d => localStorage.setItem('mijnOpvolging.v1', d), JSON.stringify(back));
  await p.reload(); await p.waitForSelector('.it');

  /* 8. Back-up en herstel -------------------------------------------- */
  console.log('8. Back-up en herstel');
  const total = (await items(p)).length;
  await p.click('button[title="Back-up en herstel"]');
  await p.click('button:has-text("Back-up downloaden")'); await p.waitForTimeout(150);
  check(await p.locator('.overlay:has-text("bedrijfsgegevens")').count() === 1, 'back-up: eerst waarschuwing over bedrijfsgegevens');
  const [dl] = await Promise.all([p.waitForEvent('download'), okModal(p)]);
  const bpath = path.join(require('os').tmpdir(), dl.suggestedFilename());
  await dl.saveAs(bpath);
  const backup = JSON.parse(fs.readFileSync(bpath, 'utf8'));
  check(dl.suggestedFilename().startsWith('mijn-opvolging-backup-') && Object.keys(backup.data.items).length === total && backup.format === 3, `back-upbestand met alle ${total} mails`);
  check(!!(await data(p)).lastBackup, 'datum laatste back-up opgeslagen');
  await p.click('button:has-text("Kopiëren")'); await p.waitForTimeout(150); await okModal(p); await p.waitForTimeout(200);
  check((await p.evaluate(() => navigator.clipboard.readText())).includes('"app": "mijn-opvolging"'), 'back-up gekopieerd naar klembord');
  check(await p.locator('button:has-text("Exporteren")').count() === 0 && !/Excel/.test(await p.locator('#app').innerText()), 'Excel-export is verwijderd');
  await shot(p, '06-backup.png');
  await p.waitForTimeout(1800);
  await p.evaluate(() => localStorage.removeItem('mijnOpvolging.v1'));
  await p.reload(); await p.waitForSelector('#app .topnav'); await p.waitForTimeout(400);
  check((await items(p)).length === total, 'opslag van deze pc kwijt: overzicht komt terug uit je mailbox');
  await p.evaluate(() => { localStorage.removeItem('__mockRoam'); const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); d.items = {}; localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('.it, .empty');
  check(await p.locator('.it').count() === 0, 'gegevens kwijt (gesimuleerd)');
  await p.click('button[title="Back-up en herstel"]');
  await p.setInputFiles('input[type=file]', bpath); await p.waitForTimeout(200);
  check(await p.locator('.preview', { hasText: `${total} mails` }).count() === 1, 'voorbeeld toont inhoud van de back-up');
  await shot(p, '07-herstellen.png');
  await p.click('button:has-text("Vervangen")'); await okModal(p); await p.waitForTimeout(100);
  check((await items(p)).length === total, 'herstel (vervangen) zet alles terug');
  const snaps = await p.evaluate(() => JSON.parse(localStorage.getItem('mijnOpvolging.snapshots') || '[]'));
  check(snaps.some(s => s.reason === 'Voor herstel'), 'momentopname gemaakt vóór herstel');
  await p.evaluate(() => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); delete d.items['x5']; localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('.it');
  await p.click('button[title="Back-up en herstel"]');
  await p.fill('textarea.ta', JSON.stringify(backup)); await p.click('button:has-text("Controleren")');
  await p.click('button:has-text("Samenvoegen")'); await p.waitForTimeout(200);
  check((await items(p)).length === total, 'samenvoegen vult ontbrekende mail aan');
  { /* Gemanipuleerd back-upbestand: gevaarlijke sleutel en kapotte onderdelen worden overgeslagen */
    const bad = JSON.parse(JSON.stringify(backup));
    const good = Object.values(bad.data.items)[0];
    bad.data.items = JSON.parse('{"__proto__": {"id": "__proto__", "subject": "x", "polluted": true}}');
    bad.data.items[good.id] = Object.assign({}, good, { log: 'geen lijst', contacts: 5, deadline: '<b>morgen</b>' });
    bad.data.items['kapot'] = { id: 'anders', subject: 7 };
    bad.data.statuses = [{ key: 'actie', label: 'Actie', cat: 'Actie', color: 'red;background:url(https://evil.test/x)', days: 999 }, { key: '<script>', label: 'x', cat: 'x' }];
    if (!(await p.locator('textarea.ta').count())) { await p.click('button[title="Back-up en herstel"]').catch(() => {}); await p.waitForTimeout(100); }
    await p.fill('textarea.ta', JSON.stringify(bad)); await p.click('button:has-text("Controleren")'); await p.waitForTimeout(200);
    const preview = await p.locator('.preview').innerText().catch(() => '');
    check(/1 mail/.test(preview) && await p.locator('.toast:has-text("overgeslagen")').count() === 1 && await p.evaluate(() => ({}).polluted === undefined), 'back-upcontrole: gevaarlijke en kapotte onderdelen overgeslagen, met melding');
    await p.click('button:has-text("Annuleren")').catch(() => {}); await p.waitForTimeout(150);
    if (await p.locator('.back').count()) { await p.click('.back'); await p.waitForTimeout(150); } }
  await p.click('button[title="Back-up en herstel"]');
  check(await p.locator('.snap').count() >= 1, 'momentopnamen zichtbaar');
  await p.fill('textarea.ta', '{"hallo":1}'); await p.click('button:has-text("Controleren")');
  check(await p.locator('.toast.err').count() === 1, 'ongeldige back-up wordt geweigerd');
  await p.close();

  /* 9. Vinkje uitzetten ---------------------------------------------- */
  console.log('9. Vinkje uitzetten');
  p = await open('compose', { compose: true, subject: 'Test zonder antwoord', to: [JAN], conversationId: 'conv-t' });
  await p.waitForTimeout(900);
  check((await items(p)).some(i => i.subject === 'Test zonder antwoord'), 'markering automatisch aangemaakt');
  await p.click('.check'); await p.waitForTimeout(600);
  check(!(await items(p)).some(i => i.subject === 'Test zonder antwoord'), 'vinkje uit verwijdert de markering');
  await p.close();

  /* 10. Antwoord herkennen op onderwerp ------------------------------- */
  console.log('10. Antwoord herkennen op onderwerp');
  p = await open('compose', { compose: true, subject: 'Vraag over levertijd', to: [JAN] });
  await p.waitForTimeout(900); await p.close();
  p = await open('read', { itemId: 'r-77', conversationId: 'conv-77', subject: 'Antw: Vraag over levertijd', from: JAN, to: [ME], date: iso(10) });
  await p.click('.topnav .tab:has-text("Deze mail")'); await p.waitForTimeout(100);
  check(await p.locator('.bar.ok').count() === 1, 'antwoord herkend op onderwerp + afzender');
  await p.close();

  /* 11. Migratie van oude gegevens ------------------------------------ */
  console.log('11. Bestaande gegevens omzetten');
  p = await open('read', null);
  await p.evaluate(() => {
    localStorage.setItem('mijnOpvolging.v1', JSON.stringify({ items: { old1: { id: 'old1', type: 'wacht', status: 'open', subject: 'Oud', direction: 'verstuurd', contacts: [], mailDate: new Date().toISOString(), deadline: null, itemIds: [], log: [
      { id: 'a', ts: '2026-11-02T10:00:00Z', kind: 'note', text: 'nieuwste' }, { id: 'b', ts: '2026-11-01T10:00:00Z', kind: 'note', text: 'oudste' }, { id: 'c', ts: '2026-11-01T11:00:00Z', kind: 'reply', text: 'Antwoord ontvangen van X', ref: 'm-old' }, { id: 'd', ts: '2026-11-01T12:00:00Z', kind: 'type', text: 'Status gewijzigd' }], created: '2026-11-01T09:00:00Z' } } }));
  });
  await p.reload(); await p.waitForSelector('#app .topnav'); await p.waitForTimeout(100);
  const mig = (await items(p))[0];
  check(mig.type === 'antwoord' && mig.note.text === 'nieuwste' && mig.log.length === 1 && mig.seenReplies.includes('m-old'), 'oude "wacht" wordt "Antwoord verwacht", nieuwste opmerking naar het veld, systeemregels uit het logboek');
  check((await p.evaluate(() => JSON.parse(localStorage.getItem('mijnOpvolging.snapshots') || '[]'))).some(s => s.reason.startsWith('Voor update')), 'momentopname vóór de omzetting');
  await p.close();

  /* 12. Donker thema -------------------------------------------------- */
  console.log('12. Donker thema');
  p = await open('read', null, '', null, { theme: 'dark' });
  check(await p.evaluate(() => document.documentElement.dataset.theme) === 'dark', 'paneel volgt het donkere thema van Outlook');
  check(await p.evaluate(() => getComputedStyle(document.body).backgroundColor) !== 'rgb(255, 255, 255)', 'donkere achtergrond');
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(100);
  await pick(p, 'Thema', 'light');
  check(await p.evaluate(() => document.documentElement.dataset.theme) === 'light', 'thema handmatig op licht (Instellingen)');
  await pick(p, 'Thema', 'dark');
  check(await p.evaluate(() => document.documentElement.dataset.theme) === 'dark', 'thema handmatig op donker');
  await pick(p, 'Thema', 'auto');
  check(await p.locator('text=Versie 1.31.0').count() === 1, 'versienummer zichtbaar in Instellingen');
  /* taal */
  await pick(p, 'Taal', 'en');
  check(await p.locator('h3', { hasText: 'Settings' }).count() === 1 && await p.locator('button.dd[aria-label="Language"]').count() === 1, 'taal Engels: instellingen in het Engels');
  await p.click('.topnav .tab:has-text("Overview")'); await p.waitForTimeout(100);
  await p.evaluate(() => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); const now = Date.now();
    d.items.en1 = { id: 'en1', type: 'antwoord', status: 'open', subject: 'English test', direction: 'verstuurd', contacts: [{ name: 'Piet', email: 'p@x.nl' }], mailDate: new Date(now).toISOString(), deadline: null, itemIds: [], mainItemId: 'm-en1', note: null, delegatedTo: '',
      log: [{ id: 'l1', ts: new Date(now).toISOString(), kind: 'note', text: 'Eigen opmerking blijft staan' }], created: new Date(now).toISOString(), updated: new Date(now).toISOString() };
    localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('#app .topnav'); await p.waitForTimeout(150);
  check(await p.locator('.filter', { hasText: 'Overdue' }).count() === 1 && await p.locator('.grp', { hasText: 'No deadline' }).count() === 1, 'overzicht in het Engels');
  await p.click('.it:has-text("English test")'); await p.waitForTimeout(100);
  check(await p.locator('.loghead b', { hasText: 'Log' }).count() === 1 && await p.locator('.ev.note', { hasText: 'Eigen opmerking blijft staan' }).count() === 1, 'logboek in het Engels, eigen tekst ongewijzigd');
  check(await p.locator('.it, h2', { hasText: 'English test' }).count() >= 1 && await p.locator('button:has-text("Done")').count() >= 1, 'knoppen in het Engels, eigen tekst ongewijzigd');
  await p.click('button[aria-label="Settings"]'); await p.waitForTimeout(100);
  await pick(p, 'Language', 'nl');
  check(await p.locator('h3', { hasText: 'Instellingen' }).count() === 1, 'terug naar Nederlands');
  await p.close();

  /* 12b. Lintknop Groot overzicht */
  p = await open('read', null, '&tab=overzicht&open=dialog');
  await p.waitForTimeout(600);
  check(/mode=dialog/.test(await p.evaluate(() => window.__DIALOG) || '') && await p.locator('.topnav .tab.on', { hasText: 'Overzicht' }).count() === 1, 'knop Groot overzicht opent direct het grote venster');
  await p.close();

  /* 13. Statussen beheren ------------------------------------------- */
  console.log('13. Statussen beheren');
  p = await open('read', { itemId: 'st-1', conversationId: 'conv-st1', subject: 'Offerte kozijnen', from: SANNE, to: [ME], date: iso(-5) });
  await p.click('.topnav .tab:has-text("Deze mail")'); await p.waitForTimeout(100);
  await mark(p, 'actie');
  await p.click('.topnav .tab:has-text("Overzicht")'); await p.waitForTimeout(100);
  await p.click('button[aria-label="Instellingen"]'); await p.waitForTimeout(100);
  await p.click('.setlink:has-text("Statussen beheren")'); await p.waitForTimeout(100);
  check(await p.locator('.strow').count() === 4, 'drie statussen + Afgerond in het beheerscherm');
  /* bestaande status hernoemen */
  await p.locator('.strow').nth(0).locator('button[aria-label="Bewerken"]').click(); await p.waitForTimeout(100);
  const actieRow = p.locator('.strow').nth(0);
  await actieRow.locator('input.inp').fill('Actie nodig'); await actieRow.locator('input.inp').press('Tab'); await p.waitForTimeout(150);
  let d13 = await data(p);
  const actieSt = d13.statuses.find(x => x.key === 'actie');
  check(actieSt.label === 'Actie nodig' && actieSt.cat === 'Actie nodig' && actieSt.oldCats.includes('Actie') && actieSt.color === 'Preset1', 'hernoemen: naam en categorie lopen mee, kleur blijft');
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'master+' && c[1].includes('Actie nodig')), 'nieuwe categorie direct aangemaakt in Outlook');
  check(await p.locator('.toast', { hasText: 'De oude categorie "Actie"' }).count() === 1, 'melding: oude categorie staat nog in Outlook');
  /* verwijderen kan niet als hij in gebruik is */
  check(await actieRow.locator('button[aria-label="Verwijderen"]').isDisabled(), 'status in gebruik kan niet verwijderd worden');
  /* verbergen */
  await p.locator('.strow').nth(1).locator('button[aria-label="Bewerken"]').click(); await p.waitForTimeout(100);
  await p.locator('.strow').nth(1).locator('button[aria-label="Verbergen"]').click(); await p.waitForTimeout(100);
  check((await data(p)).statuses.find(x => x.key === 'gedelegeerd').hidden === true, 'status verborgen');
  /* nieuwe status */
  await p.click('button:has-text("+ Status toevoegen")'); await p.waitForTimeout(100);
  const newRow = p.locator('.strow').nth(3);
  await newRow.locator('input.inp').fill('Bellen'); await newRow.locator('input.inp').press('Tab'); await p.waitForTimeout(100);
  await pick(newRow, 'Standaard deadline', '2'); await p.waitForTimeout(100);
  check(await newRow.locator('.pal .pc').count() >= 8, 'kleur kiezen voor de nieuwe categorie');
  await newRow.locator('.pal .pc').nth(4).click(); await p.waitForTimeout(100);
  await p.locator('.strow').nth(3).locator('button:has-text("Klaar")').click(); await p.waitForTimeout(250);
  check((await p.evaluate(() => window.__CALLS)).some(c => c[0] === 'master+' && c[1].includes('Bellen')), 'bij Klaar: categorie "Bellen" aangemaakt in Outlook');
  /* kleur van een bestaande categorie aanpassen */
  await p.locator('.strow').nth(0).locator('button[aria-label="Bewerken"]').click().catch(() => {}); await p.waitForTimeout(100);
  const gdRow = p.locator('.strow:not(.compact)');
  await gdRow.locator('.pc[data-preset="9"]').click(); await p.waitForTimeout(250);
  const cc = await p.evaluate(() => window.__CALLS);
  check(cc.some(x => x[0] === 'master-' && x[1].includes('Actie nodig')) && (await p.evaluate(() => JSON.parse(localStorage.getItem('mijnOpvolging.catColors'))['Actie nodig'])) === 'preset9', 'kleur van bestaande categorie aangepast in Outlook');
  await gdRow.locator('button:has-text("Klaar")').click(); await p.waitForTimeout(100);
  d13 = await data(p);
  const bel = d13.statuses.find(x => x.label === 'Bellen');
  check(bel && bel.cat === 'Bellen' && bel.days === 2 && d13.statuses[d13.statuses.length - 1].key === 'done', 'nieuwe status "Bellen" met 2 werkdagen, vóór Afgerond');
  await shot(p, '08-statussen.png');
  /* overzicht toont nieuwe naam */
  await p.click('.back'); await p.waitForTimeout(100);
  check(await p.locator('.it:has-text("Offerte kozijnen") .bar4[title="Actie nodig"]').count() === 1, 'overzicht toont de nieuwe naam bij bestaande mail');
  /* mail met oude categorie openen: categorie gaat mee */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'st-1', conversationId: 'conv-st1', subject: 'Offerte kozijnen', from: SANNE, to: [ME], date: iso(-5), categories: ['Actie'] });
  await p.waitForTimeout(300);
  let c13 = await p.evaluate(() => window.__CALLS);
  check(c13.some(c => c[0] === 'cat-' && c[1].includes('Actie')) && c13.some(c => c[0] === 'cat+' && c[1][0] === 'Actie nodig'), 'bij openen krijgt de mail de nieuwe categorie');
  check((await items(p)).find(i => i.subject === 'Offerte kozijnen').type === 'actie', 'mail houdt zijn status na hernoemen');
  /* nieuwe status gebruiken; verborgen status niet in de lijst */
  await p.evaluate(d => window.__selectItem(d), { itemId: 'st-2', conversationId: 'conv-st2', subject: 'Terugbellen klant', from: SANNE, to: [ME], date: iso(-2) });
  await p.waitForTimeout(200);
  const opts = await p.locator('.qs .ql').allInnerTexts();
  check(opts.includes('Bellen') && !opts.includes('Gedelegeerd') && !opts.includes('Wacht op info'), 'nieuwe status als knop, verborgen status niet');
  await mark(p, bel.key);
  check((await items(p)).find(i => i.subject === 'Terugbellen klant').deadline === workdays(2), 'standaard deadline van nieuwe status (2 werkdagen)');
  c13 = await p.evaluate(() => window.__CALLS);
  check(c13.some(c => c[0] === 'cat+' && c[1][0] === 'Bellen'), 'categorie "Bellen" op de mail gezet');
  check(c13.filter(c => c[0] === 'master+' && c[1].includes('Bellen')).length === 1, 'categorie niet dubbel aangemaakt');
  /* status met categorie die niet in Outlook bestaat: wordt bij eerste gebruik aangemaakt */
  await p.evaluate(() => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); d.statuses.find(x => x.key === 'antwoord').cat = 'Bestaat niet'; localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('#app .topnav'); await p.waitForTimeout(200);
  await p.evaluate(d => window.__selectItem(d), { itemId: 'st-3', conversationId: 'conv-st3', subject: 'Losse notitie', from: SANNE, to: [ME], date: iso(-2) });
  await p.waitForTimeout(200); await mark(p, 'antwoord');
  c13 = await p.evaluate(() => window.__CALLS);
  check(c13.some(c => c[0] === 'master+' && c[1].includes('Bestaat niet')) && c13.some(c => c[0] === 'cat+' && c[1].includes('Bestaat niet')), 'ontbrekende categorie wordt bij eerste gebruik aangemaakt');
  await p.evaluate(() => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); d.statuses.find(x => x.key === 'antwoord').cat = 'Antwoord verwacht'; localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); });
  await p.reload(); await p.waitForSelector('#app .topnav');
  const [dl13] = await Promise.all([p.waitForEvent('download'), (async () => { await p.click('.topnav .tab:has-text("Overzicht")'); await p.click('button[title="Back-up en herstel"]'); await p.click('button:has-text("Back-up downloaden")'); await p.waitForTimeout(150); await okModal(p); })()]);
  const b13 = JSON.parse(fs.readFileSync(await dl13.path(), 'utf8'));
  check(b13.data.statuses.some(x => x.label === 'Bellen'), 'statussen gaan mee in de back-up');
  await p.close();

  /* 14. Zachte overgangen (met animaties aan) ------------------------ */
  console.log('14. Overgangen');
  {
    const actx = await browser.newContext({ locale: 'nl-NL', viewport: { width: 360, height: 820 } });
    await actx.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const ap = await actx.newPage(); const aerr = [];
    ap.on('pageerror', e => aerr.push(e.message));
    await ap.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: { itemId: 'an-1', subject: 'Animatietest', from: SANNE, to: [ME], date: iso(-3) }, master: MASTER });
    await ap.goto(`${BASE}app.html?mode=read`); await ap.waitForSelector('#app .topnav'); await ap.waitForTimeout(300);
    await ap.click('.qs[data-status="actie"]'); await ap.waitForTimeout(500);
    await ap.click('button.dd[aria-label="Status"]'); await ap.waitForTimeout(40);
    const anim = await ap.locator('.popover').evaluate(e => getComputedStyle(e).animationName);
    check(anim === 'popIn', 'keuzelijst opent met fade-in (' + anim + ')');
    await ap.keyboard.press('Escape'); await ap.waitForTimeout(40);
    check(await ap.locator('.popover.leave').count() === 1, 'keuzelijst sluit met fade-out');
    await ap.waitForTimeout(350);
    check(await ap.locator('.popover').count() === 0, 'na de fade is de keuzelijst weg');
    await ap.click('button.dd[aria-label="Deadline"]'); await ap.waitForTimeout(250);
    check(await ap.locator('.popover .cal .day').count() >= 28, 'kalender in Outlook-stijl');
    check(await ap.locator('.popover .cal .wn').count() >= 5, 'weeknummers in de kalender');
    check(await ap.locator('.popover').evaluate(e => e.scrollWidth <= e.clientWidth + 1), 'kalender past in het venster (geen horizontale schuifbalk)');
    const colW = await ap.locator('.popover .cal .grid').evaluate(e => getComputedStyle(e).gridTemplateColumns.split(' ').map(parseFloat));
    check(Math.max(...colW.slice(1)) - Math.min(...colW.slice(1)) < 2, 'alle dagkolommen even breed');
    await ap.screenshot({ path: SHOTS ? path.join(SHOTS, '09-kalender.png') : path.join(require('os').tmpdir(), 'k.png') });
    await ap.click(`.popover .day[data-date="${workdays(5)}"]`); await ap.waitForTimeout(350);
    check(await ddVal(ap, 'Deadline') === workdays(5), 'datum gekozen in kalender');
    await ap.click('button.dd[aria-label="Status"]'); await ap.waitForTimeout(150);
    check(await ap.locator('.popover [role=option][data-value="done"]', { hasText: 'Afgerond' }).count() === 1, 'Afgerond staat in de statuslijst');
    await ap.locator('.popover [role=option][data-value="done"]').click(); await ap.waitForTimeout(400);
    check((await items(ap)).find(i => i.subject === 'Animatietest').status === 'afgerond', 'Afgerond kiezen in de statuslijst rondt de mail af');
    await ap.click('.topnav .tab:has-text("Overzicht")'); await ap.waitForTimeout(400);
    check(await ap.locator('.topnav .tab.on', { hasText: 'Overzicht' }).count() === 1, 'tabwissel met overgang werkt');
    check(aerr.length === 0, 'geen fouten met animaties aan' + (aerr.length ? ': ' + aerr.join(' | ') : ''));
    await actx.close();
  }

  /* 15. Mapfilter en synchronisatie tussen apparaten ---------------- */
  console.log('15. Mapfilter en synchroniseren via de mailbox');
  {
    const dev = async () => { const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 900, height: 820 } });
      await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK })); return c; };
    const openOn = async (c, item, more) => { const pg = await c.newPage(); pg.on('pageerror', e => errors.push(e.message));
      await pg.addInitScript(cfg => { window.__MOCK = cfg; }, Object.assign({ me: ME.emailAddress, item, master: MASTER }, more || {}));
      await pg.goto(`${BASE}app.html?mode=read`); await pg.waitForSelector('#app .topnav'); await pg.waitForTimeout(200); return pg; };
    const A = await dev();
    let a = await openOn(A, { itemId: 'cc-1', conversationId: 'c-cc', subject: 'Ter info: budget', from: SANNE, to: [JAN], cc: [ME], date: iso(-90) });
    await mark(a, 'actie');
    await a.evaluate(d => window.__selectItem(d), { itemId: 'to-1', conversationId: 'c-to', subject: 'Vraag over factuur', from: JAN, to: [ME], date: iso(-80) });
    await a.waitForTimeout(200); await mark(a, 'antwoord');
    await a.evaluate(d => window.__selectItem(d), { itemId: 'snt-1', conversationId: 'c-snt', subject: 'Contract verlenging', from: ME, to: [JAN], date: iso(-70), categories: ['Antwoord verwacht'] });
    await a.waitForTimeout(300); await mark(a, 'antwoord');
    const roles = Object.fromEntries((await items(a)).map(i => [i.subject, i.role]));
    check(roles['Ter info: budget'] === 'cc' && roles['Vraag over factuur'] === 'to' && roles['Contract verlenging'] === 'sent', 'map herkend: CC, Postvak IN, Verzonden (' + JSON.stringify(roles) + ')');
    await a.click('.topnav .tab:has-text("Overzicht")'); await a.waitForTimeout(200);
    check(await ddVal(a, 'Filter op map') === 'sent', 'verzonden mail geselecteerd: overzicht opent in Verzonden items');
    check(await a.locator('text=Contract verlenging').count() === 1 && await a.locator('text=Vraag over factuur').count() === 0, 'alleen verzonden mails zichtbaar');
    await a.evaluate(d => window.__selectItem(d), { itemId: 'to-1', conversationId: 'c-to', subject: 'Vraag over factuur', from: JAN, to: [ME], date: iso(-80) });
    await a.waitForTimeout(250); await a.click('.topnav .tab:has-text("Overzicht")'); await a.waitForTimeout(200);
    check(await ddVal(a, 'Filter op map') === 'in', 'mail uit Postvak IN geselecteerd: overzicht opent in Postvak IN');
    check(await a.locator('text=Vraag over factuur').count() === 1 && await a.locator('text=Ter info: budget').count() === 1 && await a.locator('text=Contract verlenging').count() === 0, 'Postvak IN toont aan mij + CC, geen verzonden');
    await a.click('button[title="Groot venster"]'); await a.waitForTimeout(200);
    const durl = await a.evaluate(() => window.__DIALOG || '');
    check(/folder=in/.test(durl), 'groot venster opent ook in Postvak IN (' + durl.split('?')[1] + ')');
    const rows = () => a.locator('.ovlist .row, .list .row, [data-id]').count();
    const all = await a.locator('.ovrow, .row').count();
    await pick(a, 'Filter op map', 'sent');
    check(await a.locator('text=Contract verlenging').count() === 1 && await a.locator('text=Ter info: budget').count() === 0, 'filter Verzonden items toont verzonden mail');
    await shot(a, '15-mapfilter.png');
    await pick(a, 'Filter op map', '');
    check(await a.locator('text=Vraag over factuur').count() === 1 && await a.locator('text=Contract verlenging').count() === 1, 'Alle mappen toont alles weer');
    /* snelle knoppen in de lijst */
    const row = n => a.locator(`.it:has-text("${n}")`);
    const dl = async n => (await items(a)).find(i => i.subject === n);
    await row('Ter info: budget').hover(); await a.waitForTimeout(200);
    check(await row('Ter info: budget').locator('.qa').evaluate(e => getComputedStyle(e).opacity) === '1', 'snelle knoppen verschijnen bij aanwijzen');
    await shot(a, '18-snelle-knoppen.png');
    const before = (await dl('Ter info: budget')).deadline;
    await row('Ter info: budget').locator('.qab[aria-label="1 week uitstellen"]').click(); await a.waitForTimeout(200);
    check((await dl('Ter info: budget')).deadline === plusDays(before, 7), '+1 week schuift deadline een week op');
    await a.click('.toast .tact'); await a.waitForTimeout(200);
    check((await dl('Ter info: budget')).deadline === before, 'uitstellen ongedaan gemaakt');
    const vb = (await dl('Vraag over factuur')).deadline;
    const nextWork = d => { let x = d; do { x = plusDays(x, 1); } while ([0, 6].includes(new Date(x + 'T12:00:00').getDay())); return x; };
    await row('Vraag over factuur').hover(); await row('Vraag over factuur').locator('.qab[aria-label="1 werkdag uitstellen"]').click(); await a.waitForTimeout(200);
    check((await dl('Vraag over factuur')).deadline === (vb ? nextWork(vb) : workdays(1)), '+1 dag: één werkdag later (of morgen zonder deadline)');
    await row('Vraag over factuur').hover(); await row('Vraag over factuur').locator('.qab[aria-label="Afgerond"]').click(); await a.waitForTimeout(200);
    check((await dl('Vraag over factuur')).status === 'afgerond' && await row('Vraag over factuur').count() === 0, 'afronden vanuit de lijst');
    await a.click('.toast .tact'); await a.waitForTimeout(200);
    check((await dl('Vraag over factuur')).status === 'open', 'afronden ongedaan gemaakt');
    await a.waitForTimeout(1900);
    const roam = await a.evaluate(() => window.__ROAM);
    check(roam && typeof roam['mo.sync'] === 'string' && roam['mo.sync'].length < 32000, 'overzicht opgeslagen in je mailbox (' + (roam && roam['mo.sync'] ? roam['mo.sync'].length : 0) + ' tekens)');
    await a.click('.topnav button[title="Instellingen"]'); await a.waitForTimeout(200);
    check(await a.locator('text=Laatst opgeslagen in je mailbox').count() === 1, 'synchronisatiestatus zichtbaar in Instellingen');
    await shot(a, '16-sync-instellingen.png');

    /* Apparaat B (bijv. Outlook op het web): lege opslag, zelfde mailbox */
    const B = await dev();
    const b = await openOn(B, null, { roaming: roam });
    await b.waitForTimeout(400);
    const bi = await items(b);
    check(bi.length === 3 && bi.some(i => i.subject === 'Ter info: budget' && i.type === 'actie'), 'ander apparaat krijgt het overzicht (' + bi.length + ' items)');
    /* B wijzigt een opmerking, A krijgt die bij opnieuw openen */
    const id = bi.find(i => i.subject === 'Vraag over factuur').id;
    await b.evaluate(id => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); const it = d.items[id]; it.note = { id: 'nb1', text: 'Op web bijgewerkt', ts: new Date().toISOString() }; it.updated = new Date().toISOString(); localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); }, id);
    await b.reload(); await b.waitForSelector('#app .topnav'); await b.waitForTimeout(200);
    await b.evaluate(() => window.MO_SYNC.push()); const roam2 = await b.evaluate(() => window.__ROAM);
    /* verwijderen op B gaat ook mee */
    const delId = bi.find(i => i.subject === 'Contract verlenging').id;
    await b.evaluate(id => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); delete d.items[id]; (d.deleted = d.deleted || {})[id] = new Date().toISOString(); localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d)); }, delId);
    await b.reload(); await b.waitForSelector('#app .topnav'); await b.waitForTimeout(200);
    await b.evaluate(() => window.MO_SYNC.push()); const roam3 = await b.evaluate(() => window.__ROAM);
    await a.close(); await A.close();
    const A2 = await dev();
    const a2 = await openOn(A2, null, { roaming: roam3 });
    await a2.waitForTimeout(300);
    await a2.evaluate(() => 0);
    const ai = await items(a2);
    check(ai.some(i => i.id === id && i.note && i.note.text === 'Op web bijgewerkt'), 'wijziging van het andere apparaat komt binnen');
    check(!ai.some(i => i.id === delId), 'verwijderen op het andere apparaat gaat mee');
    void roam2; void rows; void all;
    await A2.close(); await B.close();
  }

  /* 16. Meerdere mails tegelijk een status geven ------------------- */
  console.log('16. Meerdere mails tegelijk');
  {
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } });
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const m1 = { itemId: 'mm-1', conversationId: 'cm-1', subject: 'Notulen MT', from: SANNE, to: [ME], date: iso(-50) };
    const m2 = { itemId: 'mm-2', conversationId: 'cm-2', subject: 'Uitnodiging training', from: JAN, to: [ME], date: iso(-40) };
    const m3 = { itemId: 'mm-3', conversationId: 'cm-3', subject: 'Offerte schoonmaak', from: ME, to: [JAN], date: iso(-30) };
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message));
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: m1, master: MASTER });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    await mark(q, 'antwoord');
    await q.evaluate(d => window.__selectMany(d), [m1, m2, m3]); await q.waitForTimeout(250);
    check(await q.locator('text=3 mails geselecteerd').count() === 1 && await q.locator('text=1 staan al in je overzicht').count() === 1, 'paneel: "3 mails geselecteerd · 1 staan al in je overzicht"');
    check(await q.locator('.mrow').count() === 3, 'lijst met de geselecteerde mails');
    await shot(q, '19-meerdere-mails.png');
    await q.click('.qs[data-status="actie"]'); await q.waitForTimeout(700);
    const mi = await items(q);
    check(mi.length === 3 && mi.every(i => i.type === 'actie' && i.deadline === workdays(3)), 'alle 3 mails op Actie met standaard deadline');
    check(mi.find(i => i.subject === 'Offerte schoonmaak').direction === 'verstuurd' && mi.find(i => i.subject === 'Uitnodiging training').contacts[0].email === JAN.emailAddress, 'afzender en richting goed overgenomen');
    check(mi.find(i => i.subject === 'Notulen MT').log.every(e => e.kind === 'note'), 'bestaande mail: statuswissel niet in logboek');
    const loaded = await q.evaluate(() => window.__LOADED);
    check(['mm-1', 'mm-2', 'mm-3'].every(id => (loaded[id] || []).includes('Actie') && !(loaded[id] || []).includes('Antwoord verwacht')), 'categorie Actie op alle geselecteerde mails gezet');
    const calls = await q.evaluate(() => window.__CALLS);
    check(calls.filter(x => x[0] === 'load').length === 3 && calls.filter(x => x[0] === 'unload').length === 3, 'elke mail netjes geladen en weer vrijgegeven');
    check(await q.locator('.toast', { hasText: '2 toegevoegd, 1 gewijzigd' }).count() === 1, 'melding: 2 toegevoegd, 1 gewijzigd');
    /* verwijderen bij meerdere mails (rode knop, met bevestiging) */
    await q.evaluate(d => window.__selectMany(d), [m1, m2]); await q.waitForTimeout(250);
    check(await q.locator('.qs.del').count() === 1 && await q.locator('.qs.del').evaluate(e => e.getBoundingClientRect().top) > await q.locator('.qs.done').evaluate(e => e.getBoundingClientRect().top), 'rode knop Verwijderen onder Afgerond');
    await q.click('.qs.del'); await q.waitForTimeout(150);
    check(await q.locator('.overlay', { hasText: 'Weet je het zeker?' }).count() === 1, 'bevestiging "Weet je het zeker?"');
    await q.locator('.overlay button:has-text("Annuleren")').click(); await q.waitForTimeout(150);
    check((await items(q)).length === 3, 'annuleren: niets verwijderd');
    await q.click('.qs.del'); await q.waitForTimeout(150); await okModal(q); await q.waitForTimeout(500);
    const after = await items(q); const ld2 = await q.evaluate(() => window.__LOADED);
    check(after.length === 1 && after[0].subject === 'Offerte schoonmaak' && !(ld2['mm-1'] || []).includes('Actie') && !(ld2['mm-2'] || []).includes('Actie'), 'verwijderd uit overzicht en categorie van de mails gehaald');
    await q.evaluate(d => window.__selectMany(d), [m1, m2, m3]); await q.waitForTimeout(250); await q.click('.qs[data-status="actie"]'); await q.waitForTimeout(700);
    /* Outlook geeft alleen "andere mail geselecteerd" door (geen selectie-seintje): toch meerdere mails */
    await q.evaluate(d => { window.__SELECTED = d; window.__selectItem(null); }, [m1, m3]); await q.waitForTimeout(300);
    check(await q.locator('text=2 mails geselecteerd').count() === 1, 'ook zonder selectie-seintje: paneel ziet de meerdere mails');
    await q.click('button[aria-label="Instellingen"]'); await q.waitForTimeout(150);
    check(await q.locator('text=Meerdere mails tegelijk werkt nog niet').count() === 0, 'Instellingen: geen waarschuwing als meerdere mails werkt');
    await q.click('button[aria-label="Instellingen"]'); await q.waitForTimeout(150);
    await q.evaluate(d => window.__selectMany(d), [m2]); await q.waitForTimeout(300);
    check(await q.locator('.curnote').count() === 1 && await ddVal(q, 'Status') === 'actie', 'terug naar één mail: gewone weergave');
    await c.close();
  }

  /* 17. Afgerond = uit de add-in, categorie blijft ------------------- */
  console.log('17. Afgerond: uit de add-in, categorie Afgerond blijft');
  {
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } });
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const d1 = { itemId: 'af-1', conversationId: 'ca-1', subject: 'Klaar zetten', from: SANNE, to: [ME], date: iso(-50) };
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message));
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: d1, master: MASTER, purge: true });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    await mark(q, 'actie');
    await q.click('button.b.done:has-text("Afgerond")'); await q.waitForTimeout(300);
    check((await items(q)).some(i => i.subject === 'Klaar zetten' && i.status === 'afgerond'), 'eerst afgerond (nog even terug te draaien)');
    await q.waitForTimeout(7600);
    check(!(await items(q)).some(i => i.subject === 'Klaar zetten'), 'daarna uit de add-in (scheelt opslag)');
    check((await q.evaluate(() => window.__CALLS)).some(x => x[0] === 'cat+' && x[1][0] === 'Afgerond'), 'mail houdt de categorie Afgerond in Outlook');
    check(await q.locator('text=heeft al de categorie').count() === 0 && await q.locator('.qs:not(.del)').count() === 4, 'mail staat weer als "nog niet in je overzicht"');
    /* afronden vanuit het overzicht (andere mail): categorie via de mailbox, dan weg */
    await q.evaluate(() => { const d = JSON.parse(localStorage.getItem('mijnOpvolging.v1')); const now = new Date().toISOString();
      d.items.p2 = { id: 'p2', type: 'actie', status: 'open', subject: 'Uit overzicht afronden', direction: 'ontvangen', contacts: [{ name: 'Jan', email: 'j@x.nl' }], mailDate: now, deadline: null, conversationId: 'cp2', itemIds: ['m-p2'], mainItemId: 'm-p2', note: null, delegatedTo: '', log: [], created: now, updated: now, catSynced: 'actie', mailCats: { 'm-p2': 'actie' } };
      d.items.p3 = Object.assign({}, d.items.p2, { id: 'p3', subject: 'Laden mislukt', conversationId: 'cp3', itemIds: ['m-p3'], mainItemId: 'm-p3', mailCats: { 'm-p3': 'actie' } });
      localStorage.setItem('mijnOpvolging.v1', JSON.stringify(d));
      window.__MAILS = { 'm-p2': { itemId: 'm-p2', subject: 'Uit overzicht afronden', from: { displayName: 'Jan', emailAddress: 'j@x.nl' }, body: '<p>Logo: <img id="lg" src="cid:image001.png@01DB1234"></p>', attachments: [{ id: 'at1', name: 'image001.png', isInline: true, contentType: 'image/png' }] } }; });
    await q.reload(); await q.waitForSelector('#app .topnav');
    let pixelHits = 0; await q.route('**/track.example/**', r => { pixelHits++; r.fulfill({ status: 200, contentType: 'image/gif', body: '' }); });
    await q.evaluate(() => { window.__MAILS = { 'm-p2': { itemId: 'm-p2', subject: 'Uit overzicht afronden', from: { displayName: 'Jan', emailAddress: 'j@x.nl' }, body: '<p>Logo: <img id="lg" src="cid:image001.png@01DB1234"><img id="lg2" src="cid:image001.png@01DB1234"><img id="lg3" src="cid:logo.png@01DB9"><img src="https://track.example/p.gif"></p><div style="background:url(https://track.example/bg.png)">x</div><table id="sig" style="background:#ffffff"><tr><td id="sigt" style="color:#000000">Groet</td></tr></table><a id="lk1" href="https://example.com/x" ping="https://track.example/ping">web</a><a id="lk2" href="javascript:alert(1)">js</a><a id="lk3" href="ms-msdt:/id x">prog</a><a id="lk4" href=" java&#9;script:alert(1)">verstopt</a><a id="lk5" href="mailto:a@b.nl">mail</a>', attachments: [{ id: 'at1', name: 'image001.png', isInline: true, contentType: 'image/png' }, { id: 'at2', name: 'logo.png', isInline: false, contentType: 'application/octet-stream' }] } }; });
    await q.click('.topnav .tab:has-text("Overzicht")'); await pick(q, 'Filter op map', ''); await q.waitForTimeout(150);
    await q.click('.it:has-text("Uit overzicht afronden")'); await q.waitForTimeout(500);
    check(await q.locator('iframe.mailframe').count() === 1, 'paneel (overzicht): mailvoorbeeld staat aan');
    /* het leesvenster staat alleen in het grote venster: eigen pagina met eigen opslag, gegevens komen van het "paneel" */
    const pdata = await q.evaluate(() => localStorage.getItem('mijnOpvolging.v1'));
    const c2 = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 1240, height: 780 } });
    await c2.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const w = await c2.newPage(); w.on('pageerror', e => errors.push(e.message));
    await w.route('**/track.example/**', r => { pixelHits++; r.fulfill({ status: 200, contentType: 'image/gif', body: '' }); });
    await w.addInitScript(([cfg, d]) => { window.__MOCK = cfg; window.__PANEL_DATA = d; }, [{ me: ME.emailAddress, item: null, master: MASTER, theme: process.env.THEME }, pdata]);
    await w.goto(`${BASE}app.html?mode=dialog`); await w.waitForSelector('.it'); await w.waitForTimeout(200);
    await w.evaluate(() => { window.__MAILS = { 'm-p2': { itemId: 'm-p2', subject: 'Uit overzicht afronden', from: { displayName: 'Jan', emailAddress: 'j@x.nl' }, body: '<p>Logo: <img id="lg" src="cid:image001.png@01DB1234"><img id="lg2" src="cid:image001.png@01DB1234"><img id="lg3" src="cid:logo.png@01DB9"><img src="https://track.example/p.gif"></p><div style="background:url(https://track.example/bg.png)">x</div><table id="sig" style="background:#ffffff"><tr><td id="sigt" style="color:#000000">Groet</td></tr></table><a id="lk1" href="https://example.com/x" ping="https://track.example/ping">web</a><a id="lk2" href="javascript:alert(1)">js</a><a id="lk3" href="ms-msdt:/id x">prog</a><a id="lk4" href=" java&#9;script:alert(1)">verstopt</a><a id="lk5" href="mailto:a@b.nl">mail</a>', attachments: [{ id: 'at1', name: 'image001.png', isInline: true, contentType: 'image/png' }, { id: 'at2', name: 'logo.png', isInline: false, contentType: 'application/octet-stream' }] } }; });
    await w.click('.it:has-text("Uit overzicht afronden")'); await w.waitForTimeout(600);
    { /* afbeeldingen uit de mail zelf worden in het paneel opgehaald en meegestuurd naar het grote venster */
      await q.click('button[title="Groot venster"]'); await q.waitForFunction(() => window.__DLG_HANDLERS && window.__DLG_HANDLERS.dialogMessageReceived);
      await q.evaluate(() => { window.__CHILD = []; window.__DLG_HANDLERS.dialogMessageReceived({ message: JSON.stringify({ type: 'body', itemId: 'm-p2' }) }); });
      await q.waitForFunction(() => (window.__CHILD || []).some(m => { try { const o = JSON.parse(m); return o.type === 'chunk' && o.i === o.n - 1; } catch (e) { return false; } }), null, { timeout: 4000 });
      const html = await q.evaluate(() => { const parts = {}; for (const m of window.__CHILD) { const o = JSON.parse(m); (parts[o.id] = parts[o.id] || [])[o.i] = o.part; } const full = JSON.parse(Object.values(parts).map(a => a.join('')).find(t => /"body"/.test(t)) || '{}'); return (full.body && full.body.html) || ''; });
      const n = (html.match(/src="data:image\/png;base64,/g) || []).length;
      check(n >= 1 && /id="lg" src="data:image\/png;base64,/.test(html), 'afbeelding uit de mail zelf (cid) wordt in het paneel opgehaald en meegestuurd');
      check(n === 3 && !/src="cid:/.test(html), 'zelfde plaatje twee keer en plaatje zonder afbeeldingstype worden ook meegestuurd'); }
    check(pixelHits === 0 && await w.locator('.extbar').count() === 1, 'leesvenster: externe afbeeldingen standaard geblokkeerd, met melding');
    { const L = await w.locator('.detcol iframe.mailframe').evaluate(f => { const d = f.contentDocument, g = id => d.getElementById(id); return { l1: g('lk1').getAttribute('href'), rel: g('lk1').getAttribute('rel'), ping: g('lk1').hasAttribute('ping'), l2: g('lk2').hasAttribute('href'), l3: g('lk3').hasAttribute('href'), l4: g('lk4').hasAttribute('href'), l5: g('lk5').getAttribute('href'), ref: !!d.querySelector('meta[name=referrer][content=no-referrer]') }; });
      check(L.l1 === 'https://example.com/x' && /noreferrer/.test(L.rel) && !L.ping && L.l5 === 'mailto:a@b.nl' && L.ref, 'leesvenster: gewone links blijven werken, zonder herkomst en zonder ping');
      check(!L.l2 && !L.l3 && !L.l4, 'leesvenster: javascript-, programma- en verstopte links worden onklikbaar'); }
    { const sig = await w.locator('.detcol iframe.mailframe').evaluate(f => { const d = f.contentDocument, cs = e => getComputedStyle(d.getElementById(e)); return { th: document.documentElement.dataset.theme, bg: cs('sig').backgroundColor, fg: cs('sigt').color, filt: getComputedStyle(d.documentElement).filter }; });
      const fgR = parseInt((sig.fg.match(/\d+/) || ['0'])[0], 10);
      if (sig.th === 'dark') check(sig.bg === 'rgba(0, 0, 0, 0)' && fgR > 180 && sig.filt === 'none', 'leesvenster donker: witte handtekening wordt niet zwart, donkere tekst wordt licht (' + JSON.stringify(sig) + ')');
      else check(sig.bg === 'rgb(255, 255, 255)' && fgR === 0, 'leesvenster licht: kleuren van de mail blijven ongewijzigd'); }
    { await w.evaluate(() => window.__fire('dialogParentMessageReceived', { message: JSON.stringify({ type: 'theme', theme: 'dark' }) })); await w.waitForTimeout(500);
      const sig = await w.locator('.detcol iframe.mailframe').evaluate(f => { const d = f.contentDocument, cs = e => getComputedStyle(d.getElementById(e)); return { bg: cs('sig').backgroundColor, fg: cs('sigt').color }; });
      check(sig.bg === 'rgba(0, 0, 0, 0)' && parseInt(sig.fg.match(/\d+/)[0], 10) > 180, 'leesvenster: na wisselen naar donker thema wordt de mail opnieuw gekleurd, wit vlak wordt niet zwart (' + JSON.stringify(sig) + ')');
      await w.evaluate(t => window.__fire('dialogParentMessageReceived', { message: JSON.stringify({ type: 'theme', theme: t }) }), process.env.THEME === 'dark' ? 'dark' : 'light'); await w.waitForTimeout(300); }
    check(await w.locator('button:has-text("Toch tonen")').count() === 0 && await w.locator('.extbar button').count() === 0 && await w.locator('.detcol button:has-text("Open in Outlook")').count() === 1, 'leesvenster: externe afbeeldingen kunnen niet geladen worden en er is maar één knop Open in Outlook');
    await q.waitForTimeout(300); check(pixelHits === 0, 'leesvenster: ook daarna geen verzoek naar buiten');
    await c2.close();
    await q.click('.back'); await q.waitForTimeout(150);
    await q.locator('.it:has-text("Uit overzicht afronden")').hover(); await q.locator('.it:has-text("Uit overzicht afronden") .qab[aria-label="Afgerond"]').click();
    await q.evaluate(() => { window.__LOAD_FAIL = false; });
    await q.locator('.it:has-text("Laden mislukt")').hover(); await q.evaluate(() => { window.__FAIL_NEXT = true; });
    await q.evaluate(() => { const orig = Office.context.mailbox.loadItemByIdAsync; Office.context.mailbox.loadItemByIdAsync = (id, cb) => id === 'm-p3' ? setTimeout(() => cb({ status: 'failed', error: { message: 'niet ondersteund' } }), 0) : orig(id, cb); });
    await q.locator('.it:has-text("Laden mislukt") .qab[aria-label="Afgerond"]').click();
    await q.waitForTimeout(7800);
    const left = await items(q);
    check(!left.some(i => i.id === 'p2'), 'afgerond vanuit overzicht: categorie gezet via mailbox, uit de add-in');
    const p3 = left.find(i => i.id === 'p3');
    check(p3 && p3.status === 'afgerond' && p3.purgePending, 'kon de categorie niet zetten: blijft in Afgerond staan tot je de mail opent');
    await q.evaluate(d => window.__selectItem(d), { itemId: 'm-p3', conversationId: 'cp3', subject: 'Laden mislukt', from: JAN, to: [ME], date: iso(-5), categories: ['Actie'] });
    await q.waitForTimeout(7800);
    check(!(await items(q)).some(i => i.id === 'p3'), 'mail geopend: categorie Afgerond gezet en uit de add-in');
    await c.close();
  }

  /* 19. Lege namen herstellen + filter op opmerking ----------------- */
  console.log('19. Ontvangers herstellen en filter Met opmerking');
  {
    const c = await browser.newContext({ locale: 'nl-NL', reducedMotion: 'reduce' });
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message));
    const now = new Date().toISOString();
    const base = (id, extra) => Object.assign({ id, type: 'antwoord', status: 'open', subject: '(geen onderwerp)', direction: 'verstuurd', role: 'sent', contacts: [], mailDate: now, deadline: null, itemIds: ['m-' + id], mainItemId: 'm-' + id, note: null, delegatedTo: '', log: [], created: now, updated: now }, extra || {});
    const store = { version: 2, items: { r1: base('r1'), r2: base('r2', { subject: 'Met notitie', contacts: [{ name: 'Kees | Bedrijf B.V.', email: 'k@b.nl' }], type: 'actie', note: { id: 'n', ts: now, text: 'bellen' } }), r3: base('r3', { subject: 'Oud notitie', contacts: [{ name: 'Piet', email: 'p@b.nl' }], type: 'actie', log: [{ id: 'l', ts: now, kind: 'note', text: 'eerder' }] }) } };
    await q.addInitScript(([cfg, st]) => { window.__MOCK = cfg; localStorage.setItem('mijnOpvolging.v1', st); localStorage.setItem('mijnOpvolging.tab', 'overzicht');
      window.__MAILS = { 'm-r1': { itemId: 'm-r1', subject: 'Offerte deuren', from: { displayName: 'Test Gebruiker', emailAddress: 'test.gebruiker@voorbeeld.nl' }, to: [{ displayName: 'Ilse Voorbeeld | Voorbeeld B.V.', emailAddress: 'j@k.nl' }] } }; },
      [{ me: ME.emailAddress, item: { itemId: 'x-0', subject: 'Iets', from: JAN, to: [ME], date: iso(-1) }, master: MASTER }, JSON.stringify(store)]);
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForTimeout(3500);
    const r1 = (await items(q)).find(i => i.id === 'r1');
    check(r1.subject === 'Offerte deuren' && r1.contacts[0].name.startsWith('Ilse'), 'leeg onderwerp en ontvanger worden aangevuld vanuit de verzonden mail');
    await pick(q, 'Filter op map', '');
    check(await q.locator('.it:has-text("Offerte deuren") .c').innerText() === 'Ilse Voorbeeld', 'verzonden mail: naam van de ontvanger, zonder bedrijf');
    check(await q.locator('.it:has-text("Met notitie") .c').innerText() === 'Kees', 'bedrijfsnaam weg (Kees | Bedrijf B.V. → Kees)');
    await q.click('.chf.note'); await q.waitForTimeout(150);
    check(await q.locator('.it').count() === 2 && await q.locator('.chf.note em').innerText() === '2', 'filter Met opmerking: 2 mails (huidige of eerdere opmerking), los van de status');
    await q.click('.chf.note'); await q.waitForTimeout(150);
    check(await q.locator('.it').count() === 3, 'filter weer uit: alle mails');
    check(await q.locator('.ovtools .chips').evaluate(e => getComputedStyle(e).flexWrap) === 'wrap' && (await q.locator('.ovtools .chips .chf').allInnerTexts()).map(x => x.split(/\s/)[0]).join(',').startsWith('Alle,Opmerking,Actie,Antwoord,Gedel.'), 'chips: Alle, Opmerking, Actie, Antwoord, Gedel. — lopen door op de volgende regel');
    await c.close();
  }
  /* compose: onderwerp/ontvanger later ingevuld */
  {
    const c = await browser.newContext({ locale: 'nl-NL' });
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message));
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: { compose: true, subject: '', to: [] }, master: MASTER });
    await q.goto(`${BASE}app.html?mode=compose`); await q.waitForTimeout(900);
    check((await items(q)).some(i => i.subject === '(geen onderwerp)'), 'leeg concept wordt meteen opgeslagen');
    await q.evaluate(() => { const it = Office.context.mailbox.item; it.subject = { getAsync: cb => setTimeout(() => cb({ status: 'succeeded', value: 'Later getypt onderwerp' }), 0) }; it.to = { getAsync: cb => setTimeout(() => cb({ status: 'succeeded', value: [{ displayName: 'Jan de Vries | Leverancier', emailAddress: 'j@l.nl' }] }), 0) }; });
    await q.waitForTimeout(2600);
    const ci = (await items(q))[0];
    check(ci.subject === 'Later getypt onderwerp' && ci.contacts.length === 1, 'onderwerp en ontvanger later ingevuld: automatisch bijgewerkt');
    await c.close();
  }

  /* 18. Lintknop Groot overzicht zonder zijpaneel -------------------- */
  console.log('18. Lintknop Groot overzicht');
  {
    const c = await browser.newContext({ locale: 'nl-NL' });
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message));
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: { itemId: 'cmd-1', subject: 'In Verzonden', from: ME, to: [JAN], date: iso(-5) }, master: MASTER, theme: 'dark' });
    await q.goto(`${BASE}commands.html`); await q.waitForTimeout(300);
    let completed = false; await q.exposeFunction('__done', () => { completed = true; });
    await q.evaluate(() => window.openOverview({ completed: () => window.__done() })); await q.waitForTimeout(400);
    const u = await q.evaluate(() => window.__DIALOG || '');
    check(/app\.html\?mode=dialog/.test(u) && /folder=sent/.test(u), 'lintknop opent het grote venster direct (map Verzonden items), zonder paneel');
    check(await q.locator('#app').count() === 0, 'geen zijpaneel geopend');
    check(/theme=dark/.test(u), 'groot venster opent in het donkere thema van Outlook');
    await q.evaluate(() => window.__fire('officeThemeChanged', { officeTheme: { bodyBackgroundColor: '#ffffff' } })); await q.waitForTimeout(100);
    check(await q.evaluate(() => (window.__CHILD || []).some(m => /"type":"theme".*"light"|"theme":"light"/.test(m))), 'thema-wissel in Outlook gaat direct door naar het open venster');
    await c.close();
  }

  /* 19. Deadlines standaard uit, categorie verwijderen ---------------- */
  console.log('19. Deadlines standaard uit, categorie verwijderen');
  {
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message)); q.on('dialog', d => d.accept());
    const m = { itemId: 'rc-1', conversationId: 'crc-1', subject: 'Categorie weghalen', from: JAN, to: [ME], date: iso(-20) };
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: m, master: MASTER });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    check(await q.locator('.qs small', { hasText: 'werkdag' }).count() === 0, 'statusknoppen tonen geen standaard deadline');
    await mark(q, 'actie');
    let it = (await items(q))[0];
    check(it && it.type === 'actie' && !it.deadline, 'nieuwe status zonder deadline (standaard uit)');
    check(await q.locator('button.dd[aria-label="Deadline"]').count() === 1, 'deadline is nog wel in te stellen');
    await shot(q, '20-categorie-verwijderen.png');
    await q.locator('button.dd[aria-label="Status"]').first().click(); await q.waitForTimeout(80);
    check(await q.locator('.popover .ddo.danger', { hasText: 'Categorie verwijderen' }).count() === 1, 'keuzelijst heeft "Categorie verwijderen"');
    await shot(q, '21-keuzelijst.png');
    await q.locator('.popover .ddo.danger').click(); await q.waitForTimeout(150);
    await okModal(q); await q.waitForTimeout(300);
    check((await items(q)).length === 0, 'mail uit het overzicht na categorie verwijderen');
    const cats = await q.evaluate(() => Office.context.mailbox.item.categories && new Promise(r => Office.context.mailbox.item.categories.getAsync(x => r((x.value || []).map(c => c.displayName)))));
    check(Array.isArray(cats) && !cats.includes('Actie'), 'categorie Actie van de mail gehaald');
    await q.click('button[aria-label="Instellingen"]'); await q.waitForTimeout(150);
    check(await q.locator('input[aria-label="Standaard deadline bij een nieuwe status"]').isChecked() === false, 'instelling standaard deadline staat uit');
    await shot(q, '22-instellingen.png');
    await q.locator('input[aria-label="Standaard deadline bij een nieuwe status"]').check(); await q.waitForTimeout(100);
    await q.click('button[aria-label="Instellingen"]'); await q.waitForTimeout(150);
    await mark(q, 'actie');
    check((await items(q))[0].deadline === workdays(3), 'aangezet: weer standaard deadline van 3 werkdagen');
    await c.close();
  }

  /* 20. Help, nieuwe versie en groot venster vanaf Deze mail ------------ */
  console.log('20. Help bij instellingen, melding nieuwe versie, groot venster');
  {
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    await c.route('**/version.json*', r => r.fulfill({ contentType: 'application/json', body: '{ "version": "9.9.9" }' }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message)); q.on('dialog', d => d.accept());
    const m = { itemId: 'hv-1', conversationId: 'chv-1', subject: 'Help en versie', from: JAN, to: [ME], date: iso(-20) };
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: m, master: MASTER });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    check(await q.locator('.tab.on', { hasText: 'Deze mail' }).count() === 1 && await q.locator('button[title="Groot venster"]').count() === 1, 'pijltje voor groot venster ook bij Deze mail');
    await q.waitForSelector('.updbar', { timeout: 6000 }).catch(() => {});
    check(await q.locator('.updbar', { hasText: '9.9.9' }).count() === 1 && await q.locator('.updbar', { hasText: '1.31.0' }).count() === 1, 'melding nieuwe versie met versienummers in het paneel');
    check(await q.evaluate(() => /9\.9\.9/.test(window.__NOTICE || '')), 'melding nieuwe versie ook als balk in Outlook');
    await shot(q, '23-nieuwe-versie.png');
    await q.locator('.updbar button').click(); await q.waitForTimeout(150);
    check(await q.locator('.updbar').count() === 0 && await q.evaluate(() => !window.__NOTICE), 'melding weggeklikt in paneel en Outlook');
    await q.click('button[aria-label="Instellingen"]'); await q.waitForTimeout(150);
    check(await q.locator('.helpbox').count() === 0, 'help standaard dicht');
    await q.locator('.helpbtn').click(); await q.waitForTimeout(120);
    check(await q.locator('.helpbox .hr').count() >= 6, 'help legt elk vinkje uit');
    await shot(q, '24-help.png');
    await q.locator('.helpbtn').click(); await q.waitForTimeout(100);
    check(await q.locator('.helpbox').count() === 0, 'help weer dicht');
    await c.close();
    const c2 = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c2.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q2 = await c2.newPage(); q2.on('pageerror', e => errors.push(e.message));
    await q2.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: m, master: MASTER });
    await q2.goto(`${BASE}app.html?mode=read`); await q2.waitForSelector('#app .topnav'); await q2.waitForTimeout(3800);
    check(await q2.locator('.updbar').count() === 0, 'geen melding als je al de nieuwste versie hebt');
    await c2.close();
  }

    const unit = await (await open('read', null)).evaluate(() => {
    const t = window.MijnOpvolging._test;
    return [t.normSubj('RE: AW: Fwd: Offerte') === 'offerte', t.isoWeek(new Date(2026, 11, 9)) === 50, t.isoWeek(new Date(2027, 0, 1)) === 53, t.isoWeek(new Date(2026, 0, 1)) === 1, t.normSubj('Antw: Doorst: X') === 'x', t.statusFromCats(['Afgerond (pin)', 'Actie nodig']) === 'actie', t.statusFromCats(['Afgerond']) === 'done'];
  });
  check(unit.every(Boolean), 'onderwerp-normalisatie (RE:/Antw:/Fwd:)');

  /* 22. Status verandert nooit vanzelf ------------------------------- */
  console.log('22. Antwoord binnen: status verandert niet vanzelf (standaard)');
  {
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message)); q.on('dialog', d => d.accept());
    const sent = { itemId: 'sv-1', conversationId: 'csv-1', subject: 'Vraag aan Jan', from: ME, to: [JAN], date: iso(-30), categories: ['Antwoord verwacht'] };
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: sent, master: MASTER });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    await mark(q, 'antwoord');
    await q.evaluate(d => window.__selectItem(d), { itemId: 'sv-2', conversationId: 'csv-1', subject: 'RE: Vraag aan Jan', from: JAN, to: [ME], date: iso(5), categories: [] });
    await q.waitForTimeout(500);
    const it = (await items(q)).find(i => i.subject === 'Vraag aan Jan');
    check(it && it.type === 'antwoord' && !it.replyPending, 'antwoord ontvangen: status blijft "Antwoord verwacht" tot jij klikt');
    const rc = await q.evaluate(() => new Promise(r => Office.context.mailbox.item.categories.getAsync(x => r((x.value || []).map(c => c.displayName)))));
    check(!rc.includes('Antwoord verwacht'), 'antwoord in hetzelfde gesprek krijgt niet vanzelf de categorie van de eerste mail');
    await c.close();
  }

  /* 21. Echte aankomsttijd uit de mailheaders ------------------------- */
  console.log('21. Datum ontvangen = aankomst in Outlook, niet het moment van markeren');
  {
    const arr = new Date(Date.now() - 40 * 3600000); arr.setMilliseconds(0);
    const c = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q = await c.newPage(); q.on('pageerror', e => errors.push(e.message)); q.on('dialog', d => d.accept());
    const m = { itemId: 'ar-1', conversationId: 'car-1', subject: 'Aankomsttijd', from: JAN, to: [ME], date: new Date().toISOString(), arrival: arr.toISOString() };
    await q.addInitScript(cfg => { window.__MOCK = cfg; }, { me: ME.emailAddress, item: m, master: MASTER });
    await q.goto(`${BASE}app.html?mode=read`); await q.waitForSelector('#app .topnav'); await q.waitForTimeout(200);
    await mark(q, 'actie');
    const it = (await items(q)).find(i => i.subject === 'Aankomsttijd');
    check(it && it.mailDate === arr.toISOString() && it.rc === 1, 'nieuwe mail: datum is de aankomsttijd uit de header, niet het aanmaakmoment');
    await c.close();
    /* bestaande mail met de verkeerde datum wordt op de achtergrond rechtgezet */
    const c2 = await browser.newContext({ reducedMotion: 'reduce', locale: 'nl-NL', viewport: { width: 360, height: 820 } }, false);
    await c2.route('**/office.js', r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
    const q2 = await c2.newPage(); q2.on('pageerror', e => errors.push(e.message));
    const nowIso = new Date().toISOString();
    const stored = { version: 3, items: { bf1: { id: 'bf1', type: 'actie', status: 'open', subject: 'Oude mail', direction: 'ontvangen', contacts: [{ name: 'Jan', email: 'jan@voorbeeld.nl' }], mailDate: nowIso, deadline: null, itemIds: ['bf-1'], mainItemId: 'bf-1', note: null, delegatedTo: '', log: [], created: nowIso, updated: nowIso } } };
    await q2.addInitScript(([cfg, st, mails]) => { window.__MOCK = cfg; window.__MAILS = mails; localStorage.setItem('mijnOpvolging.v1', JSON.stringify(st)); }, [{ me: ME.emailAddress, item: { itemId: 'cur-1', subject: 'Huidige', from: JAN, to: [ME], date: nowIso }, master: MASTER }, stored, { 'bf-1': { itemId: 'bf-1', subject: 'Oude mail', from: JAN, to: [ME], date: nowIso, arrival: arr.toISOString() } }]);
    await q2.goto(`${BASE}app.html?mode=read`); await q2.waitForSelector('#app .topnav'); await q2.waitForTimeout(4500);
    const bf = (await items(q2)).find(i => i.id === 'bf1');
    check(bf && bf.mailDate === arr.toISOString() && bf.rc === 1, 'bestaande mail: datum achteraf rechtgezet naar de echte aankomsttijd');
    await c2.close();
  }

  check(errors.length === 0, 'geen JavaScript-fouten' + (errors.length ? ': ' + errors.join(' | ') : ''));
  console.log(`\n${passes} geslaagd, ${failures} mislukt`);
  await browser.close();
  process.exit(failures ? 1 : 0);
})();
