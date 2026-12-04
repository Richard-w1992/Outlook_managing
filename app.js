/* Mijn opvolging – Outlook-add-in
 * Opmerkingen, deadlines en "antwoord verwacht" per mail, met één overzicht.
 * Alle gegevens blijven op deze pc (localStorage van de add-in); niets gaat naar een server.
 */
'use strict';
(function () {

  /* ------------------------------------------------------------------ */
  /* Instellingen                                                        */
  /* ------------------------------------------------------------------ */
  const STORE_KEY = 'mijnOpvolging.v1';
  const SNAP_KEY = 'mijnOpvolging.snapshots';
  const PROP_KEY = 'moKey';
  const MAX_AUTO_SNAPS = 7;
  const MAX_MANUAL_SNAPS = 3;
  const BACKUP_REMIND_DAYS = 7;

  const TYPES = {
    wacht:   { label: 'Wacht op antwoord', icon: '⏳', cat: '⏳ Wacht op antwoord', color: 'Preset3' },
    zelf:    { label: 'Zelf doen',         icon: '📥', cat: '📥 Zelf doen',         color: 'Preset7' },
    notitie: { label: 'Opmerking',         icon: '📝', cat: '📝 Opmerking',         color: 'Preset8' },
  };
  const BUCKETS = [
    ['telaat', 'Te laat', 'var(--red)'],
    ['vandaag', 'Vandaag', 'var(--orange)'],
    ['week', 'Komende 7 dagen', 'var(--green)'],
    ['later', 'Later', 'var(--green)'],
    ['geen', 'Zonder deadline', '#c4c4c4'],
    ['afgerond', 'Afgerond', '#c4c4c4'],
  ];
  const FILTERS = [
    ['open', 'Alles open'],
    ['telaat', 'Te laat'],
    ['wacht', '⏳ Wacht op antwoord'],
    ['zelf', '📥 Zelf doen'],
    ['notitie', '📝 Opmerkingen'],
    ['afgerond', '✓ Afgerond'],
  ];
  const QUICK = [['Morgen', () => addDays(1)], ['3 werkdagen', () => addWorkdays(3)], ['1 week', () => addDays(7)], ['2 weken', () => addDays(14)]];

  const params = new URLSearchParams(location.search);
  const MODE = params.get('mode') || 'read';           // compose | read | dialog
  const state = {
    tab: params.get('tab') === 'overzicht' || MODE === 'dialog' ? 'overzicht' : 'mail',
    ctx: null, filter: 'open', search: '', selectedId: null, onlyNotes: false,
    view: 'list', editingNote: null, menuOpen: false, restore: null, wide: MODE === 'dialog',
    compose: null,
  };

  /* ------------------------------------------------------------------ */
  /* Hulpfuncties                                                        */
  /* ------------------------------------------------------------------ */
  const pad = n => String(n).padStart(2, '0');
  const toDateStr = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parseDate = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const today = () => toDateStr(new Date());
  function addDays(n) { const d = new Date(); d.setDate(d.getDate() + n); return toDateStr(d); }
  function addWorkdays(n) { const d = new Date(); let c = 0; while (c < n) { d.setDate(d.getDate() + 1); const w = d.getDay(); if (w !== 0 && w !== 6) c++; } return toDateStr(d); }
  const daysUntil = s => Math.round((parseDate(s) - parseDate(today())) / 86400000);
  const DAG = ['zo', 'ma', 'di', 'wo', 'do', 'vr', 'za'];
  const MND = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
  function fmtDate(s) { const d = parseDate(s); const y = d.getFullYear() !== new Date().getFullYear() ? ' ' + d.getFullYear() : ''; return `${DAG[d.getDay()]} ${d.getDate()} ${MND[d.getMonth()]}${y}`; }
  function fmtTs(iso) {
    const d = new Date(iso); const t = `${pad(d.getHours())}:${pad(d.getMinutes())}`; const ds = toDateStr(d);
    if (ds === today()) return `vandaag · ${t}`;
    if (ds === addDays(-1)) return `gisteren · ${t}`;
    return `${fmtDate(ds)} · ${t}`;
  }
  function deadlineInfo(s) {
    if (!s) return { cls: 'none', text: 'geen deadline' };
    const n = daysUntil(s);
    if (n < 0) return { cls: 'late', text: `${fmtDate(s)} · ${-n} ${-n === 1 ? 'dag' : 'dagen'} te laat` };
    if (n === 0) return { cls: 'today', text: 'vandaag' };
    if (n === 1) return { cls: 'ok', text: 'morgen' };
    return { cls: 'ok', text: fmtDate(s) };
  }
  function bucket(it) {
    if (it.status === 'afgerond') return 'afgerond';
    if (!it.deadline) return 'geen';
    const n = daysUntil(it.deadline);
    if (n < 0) return 'telaat'; if (n === 0) return 'vandaag'; if (n <= 7) return 'week'; return 'later';
  }
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  const normSubj = s => (s || '').replace(/^\s*(?:(?:re|aw|antw|fw|fwd|doorst|tr|wg)\s*:\s*)+/i, '').trim().toLowerCase();
  const clone = o => JSON.parse(JSON.stringify(o));
  const contactText = it => (it.contacts || []).map(c => c.name || c.email).join(', ') || '—';
  const lastNote = it => (it.log || []).find(e => e.kind === 'note');

  const NS = 'http://www.w3.org/2000/svg';
  const ICONS = {
    check: '<path d="M4 10.5l4 4 8-9"/>',
    cal: '<rect x="3" y="4" width="14" height="13" rx="2"/><path d="M3 8h14M7 2.5v3M13 2.5v3"/>',
    pen: '<path d="M12.5 3.5l4 4-9 9H3.5v-4z"/>',
    trash: '<path d="M4 5.5h12M8 5.5V4h4v1.5M5.5 5.5l.8 11h7.4l.8-11"/>',
    back: '<path d="M12 4l-6 6 6 6"/>',
    open: '<path d="M11 3.5h5.5V9M16.5 3.5L9.5 10.5M14.5 12v3a1.5 1.5 0 01-1.5 1.5H5A1.5 1.5 0 013.5 15V7A1.5 1.5 0 015 5.5h3"/>',
    search: '<circle cx="8.5" cy="8.5" r="5"/><path d="M12.5 12.5L17 17"/>',
    more: '<circle cx="5" cy="10" r=".9"/><circle cx="10" cy="10" r=".9"/><circle cx="15" cy="10" r=".9"/>',
    expand: '<path d="M11 3.5h5.5V9M9 16.5H3.5V11M16.5 3.5L11 9M3.5 16.5L9 11"/>',
    save: '<path d="M10 3v9M6 8.5l4 4 4-4M4 15.5h12"/>',
    undo: '<path d="M7.5 5L3.5 9l4 4M3.5 9H12a4.5 4.5 0 010 9h-2"/>',
    send: '<path d="M3 3.5l14 6.5-14 6.5 2-6.5zM5 10h6"/>',
    inbox: '<path d="M3 11.5V15a1.5 1.5 0 001.5 1.5h11A1.5 1.5 0 0017 15v-3.5M3 11.5L5 4.5h10l2 7M3 11.5h4.5a2.5 2.5 0 005 0H17"/>',
    note: '<path d="M4.5 3h8l3 3v11h-11z"/><path d="M7 8h6M7 11h6M7 14h3.5"/>',
    swap: '<path d="M4 7h11l-3-3M16 13H5l3 3"/>',
    x: '<path d="M5 5l10 10M15 5L5 15"/>',
    copy: '<rect x="7" y="7" width="10" height="10" rx="1.5"/><path d="M13 7V4.5A1.5 1.5 0 0011.5 3h-7A1.5 1.5 0 003 4.5v7A1.5 1.5 0 004.5 13H7"/>',
    sheet: '<rect x="3" y="3" width="14" height="14" rx="2"/><path d="M3 8h14M3 12.5h14M8 8v9"/>',
    shield: '<path d="M10 2.5l6 2.5v4.5c0 4-2.8 6.6-6 8-3.2-1.4-6-4-6-8V5z"/>',
  };
  function icon(name, cls) {
    const s = document.createElementNS(NS, 'svg');
    s.setAttribute('viewBox', '0 0 20 20'); s.setAttribute('class', 'i' + (cls ? ' ' + cls : ''));
    s.setAttribute('aria-hidden', 'true'); s.innerHTML = ICONS[name] || ''; return s;
  }
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    if (attrs) for (const [k, v] of Object.entries(attrs)) {
      if (v == null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'value') el.value = v;
      else if (k === 'checked') el.checked = !!v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const k of kids.flat(Infinity)) { if (k == null || k === false) continue; el.append(k.nodeType ? k : document.createTextNode(String(k))); }
    return el;
  }
  let toastTimer;
  function toast(msg, err) {
    document.querySelectorAll('.toast').forEach(t => t.remove());
    const t = h('div', { class: 'toast' + (err ? ' err' : ''), role: 'status' }, msg);
    document.body.append(t); clearTimeout(toastTimer); toastTimer = setTimeout(() => t.remove(), err ? 6000 : 2800);
  }

  /* ------------------------------------------------------------------ */
  /* Opslag                                                              */
  /* ------------------------------------------------------------------ */
  const Store = {
    data: null,
    empty() { return { version: 1, items: {}, lastBackup: null, lastSnapshot: null, updated: null }; },
    load() {
      try { const raw = localStorage.getItem(STORE_KEY); this.data = raw ? JSON.parse(raw) : this.empty(); }
      catch (e) { console.error(e); this.data = this.empty(); }
      if (!this.data.items) this.data.items = {};
      return this.data;
    },
    write() {
      this.data.updated = new Date().toISOString();
      try { localStorage.setItem(STORE_KEY, JSON.stringify(this.data)); return true; }
      catch (e) { toast('Opslaan mislukt: de opslag is vol. Maak een back-up en verwijder oude afgeronde items.', true); return false; }
    },
    save() { const ok = this.write(); if (ok) notifyChanged(); return ok; },
    items() { return Object.values(this.data.items); },
    get(id) { return this.data.items[id]; },
    put(it) { it.updated = new Date().toISOString(); this.data.items[it.id] = it; return this.save(); },
    remove(id) { delete this.data.items[id]; return this.save(); },
    sizeKB() { return Math.round(((localStorage.getItem(STORE_KEY) || '').length + (localStorage.getItem(SNAP_KEY) || '').length) * 2 / 1024); },

    snapshots() { try { return JSON.parse(localStorage.getItem(SNAP_KEY) || '[]'); } catch (e) { return []; } },
    writeSnapshots(arr) {
      while (arr.length) { try { localStorage.setItem(SNAP_KEY, JSON.stringify(arr)); return true; } catch (e) { arr.shift(); } }
      localStorage.removeItem(SNAP_KEY); return false;
    },
    snapshot(kind, reason) {
      let arr = this.snapshots();
      arr.push({ id: uid(), ts: new Date().toISOString(), kind, reason, data: clone(this.data) });
      const auto = arr.filter(s => s.kind === 'auto').slice(-MAX_AUTO_SNAPS);
      const man = arr.filter(s => s.kind !== 'auto').slice(-MAX_MANUAL_SNAPS);
      arr = [...auto, ...man].sort((a, b) => a.ts.localeCompare(b.ts));
      this.writeSnapshots(arr);
    },
    /* Eén keer per dag: bewaar de stand van vóór de eerste wijziging van vandaag. */
    dailySnapshot() {
      if (this.data.lastSnapshot === today() || !this.items().length) return;
      this.snapshot('auto', 'Automatisch (dagelijks)');
      this.data.lastSnapshot = today(); this.write();
    },
  };

  function notifyChanged() {
    if (MODE === 'dialog' && window.Office && Office.context && Office.context.ui && Office.context.ui.messageParent) {
      try { Office.context.ui.messageParent(JSON.stringify({ type: 'changed' })); } catch (e) { /* ouder niet beschikbaar */ }
    }
  }

  /* ------------------------------------------------------------------ */
  /* Back-up, herstel en export                                          */
  /* ------------------------------------------------------------------ */
  const Backup = {
    build() { return JSON.stringify({ app: 'mijn-opvolging', format: 1, exported: new Date().toISOString(), data: Store.data }, null, 1); },
    fileName() { return `mijn-opvolging-backup-${today()}.json`; },
    markDone() { Store.data.lastBackup = new Date().toISOString(); Store.write(); },
    parse(text) {
      let o; try { o = JSON.parse(text); } catch (e) { throw new Error('Dit is geen geldig back-upbestand (geen JSON).'); }
      if (!o || o.app !== 'mijn-opvolging' || !o.data || typeof o.data.items !== 'object') throw new Error('Dit bestand is geen back-up van Mijn opvolging.');
      return o;
    },
    summary(data) {
      const items = Object.values(data.items || {});
      return { items: items.length, open: items.filter(i => i.status !== 'afgerond').length, notes: items.reduce((n, i) => n + (i.log || []).filter(e => e.kind === 'note').length, 0) };
    },
    replace(data) { Store.snapshot('manual', 'Voor herstel'); const keep = Store.data.lastBackup; Store.data = clone(data); Store.data.lastBackup = keep; Store.data.lastSnapshot = today(); return Store.save(); },
    merge(data) {
      Store.snapshot('manual', 'Voor samenvoegen');
      for (const it of Object.values(data.items || {})) {
        const cur = Store.data.items[it.id];
        if (!cur) { Store.data.items[it.id] = clone(it); continue; }
        const newer = (it.updated || '') > (cur.updated || '') ? clone(it) : cur;
        const ids = new Set(); const log = [];
        for (const e of [...(cur.log || []), ...(it.log || [])]) { if (!ids.has(e.id)) { ids.add(e.id); log.push(e); } }
        log.sort((a, b) => b.ts.localeCompare(a.ts));
        newer.log = log; newer.itemIds = [...new Set([...(cur.itemIds || []), ...(it.itemIds || [])])];
        Store.data.items[it.id] = newer;
      }
      return Store.save();
    },
    csv() {
      const q = v => { const s = String(v == null ? '' : v); return /[";\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
      const rows = [['Onderwerp', 'Soort', 'Status', 'Deadline', 'Met', 'Richting', 'Datum/tijd', 'Logboek-type', 'Tekst']];
      const KIND = { note: 'Opmerking', sent: 'Verstuurd', reply: 'Antwoord ontvangen', deadline: 'Deadline', done: 'Afgerond', reopen: 'Heropend', type: 'Soort gewijzigd', created: 'Gemarkeerd' };
      for (const it of sortItems(Store.items())) {
        const base = [it.subject, TYPES[it.type].label, it.status === 'afgerond' ? 'Afgerond' : 'Open', it.deadline || '', contactText(it), it.direction];
        const log = it.log && it.log.length ? it.log : [{ ts: it.created, kind: 'created', text: '' }];
        for (const e of log) { const d = new Date(e.ts); rows.push([...base, `${toDateStr(d)} ${pad(d.getHours())}:${pad(d.getMinutes())}`, KIND[e.kind] || e.kind, e.text]); }
      }
      return '﻿' + rows.map(r => r.map(q).join(';')).join('\r\n');
    },
  };
  function download(name, text, mime) {
    try {
      const blob = new Blob([text], { type: mime });
      const a = h('a', { href: URL.createObjectURL(blob), download: name, style: 'display:none' });
      document.body.append(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 3000);
      return true;
    } catch (e) { console.error(e); return false; }
  }
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (e) { /* val terug */ }
    const ta = h('textarea', { style: 'position:fixed;left:-9999px;top:0' }); ta.value = text; document.body.append(ta); ta.select();
    let ok = false; try { ok = document.execCommand('copy'); } catch (e) { ok = false; } ta.remove(); return ok;
  }

  /* ------------------------------------------------------------------ */
  /* Outlook (Office.js)                                                 */
  /* ------------------------------------------------------------------ */
  const mb = () => (window.Office && Office.context && Office.context.mailbox) || null;
  const pa = fn => new Promise((res, rej) => fn(r => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(r.error))));
  const hasSet = v => { try { return Office.context.requirements.isSetSupported('Mailbox', v); } catch (e) { return false; } };

  async function ensureMasterCategories() {
    const m = mb(); if (!m || !hasSet('1.8') || !m.masterCategories) return;
    const list = await pa(cb => m.masterCategories.getAsync(cb)).catch(() => null) || [];
    const names = new Set(list.map(c => c.displayName));
    const missing = Object.values(TYPES).filter(t => !names.has(t.cat)).map(t => ({ displayName: t.cat, color: Office.MailboxEnums.CategoryColor[t.color] }));
    if (missing.length) await pa(cb => m.masterCategories.addAsync(missing, cb)).catch(e => console.warn('categorie toevoegen', e));
  }
  /* Zet de categorie op de geopende mail: type = 'wacht' | 'zelf' | 'notitie' | null (alles weg). */
  async function syncCategory(type) {
    const m = mb(); const item = m && m.item; if (!item || !item.categories || !hasSet('1.8')) return;
    try {
      const ours = Object.values(TYPES).map(t => t.cat);
      const cur = ((await pa(cb => item.categories.getAsync(cb))) || []).map(c => c.displayName);
      const want = type ? TYPES[type].cat : null;
      const remove = cur.filter(n => ours.includes(n) && n !== want);
      if (remove.length) await pa(cb => item.categories.removeAsync(remove, cb));
      if (want && !cur.includes(want)) { await ensureMasterCategories(); await pa(cb => item.categories.addAsync([want], cb)); }
    } catch (e) { console.warn('categorie', e); }
  }
  async function readCustomKey(item) {
    try { const props = await pa(cb => item.loadCustomPropertiesAsync(cb)); return { props, key: props.get(PROP_KEY) || null }; }
    catch (e) { return { props: null, key: null }; }
  }
  async function readContext() {
    const m = mb(); const item = m && m.item; if (!item) return null;
    const me = ((m.userProfile && m.userProfile.emailAddress) || '').toLowerCase();
    const { key } = await readCustomKey(item);
    if (MODE === 'compose') {
      const subject = await pa(cb => item.subject.getAsync(cb)).catch(() => '');
      const to = await pa(cb => item.to.getAsync(cb)).catch(() => []);
      return { compose: true, subject, to: to || [], conversationId: item.conversationId || null, key, me, itemId: null, isSent: true, date: new Date().toISOString() };
    }
    const from = item.from || item.sender || {};
    const created = item.dateTimeCreated instanceof Date ? item.dateTimeCreated : new Date(item.dateTimeCreated || Date.now());
    return {
      compose: false, itemId: item.itemId, conversationId: item.conversationId || null, subject: item.subject || '',
      from, to: item.to || [], date: created.toISOString(), isSent: (from.emailAddress || '').toLowerCase() === me, key, me,
    };
  }
  function openMail(itemId) {
    if (!itemId) { toast('Deze mail is nog niet gekoppeld. Open hem één keer vanuit Outlook.', true); return; }
    if (MODE === 'dialog') { Office.context.ui.messageParent(JSON.stringify({ type: 'open', itemId })); return; }
    try { mb().displayMessageForm(itemId); }
    catch (e) { toast('Kon de mail niet openen. Is hij verplaatst of verwijderd?', true); }
  }
  function openDialog() {
    const url = location.origin + location.pathname + '?mode=dialog';
    Office.context.ui.displayDialogAsync(url, { height: 85, width: 80, displayInIframe: false }, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { toast('Kon het grote venster niet openen.', true); return; }
      const dlg = r.value;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, a => {
        let msg; try { msg = JSON.parse(a.message); } catch (e) { return; }
        if (msg.type === 'open') openMail(msg.itemId);
        if (msg.type === 'changed') { Store.load(); render(); }
      });
      dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { Store.load(); render(); });
    });
  }

  /* ------------------------------------------------------------------ */
  /* Koppelen van mails aan items                                        */
  /* ------------------------------------------------------------------ */
  function newItem(ctx, type) {
    const sent = ctx.compose || ctx.isSent;
    const src = sent ? (ctx.to || []) : [ctx.from];
    const contacts = src.filter(c => c && (c.emailAddress || c.displayName)).map(c => ({ name: c.displayName || c.emailAddress, email: (c.emailAddress || '').toLowerCase() }));
    return {
      id: uid(), type, status: 'open', subject: ctx.subject || '(geen onderwerp)', direction: sent ? 'verstuurd' : 'ontvangen',
      contacts, mailDate: ctx.date || new Date().toISOString(), deadline: null, conversationId: ctx.conversationId || null,
      itemIds: ctx.itemId ? [ctx.itemId] : [], mainItemId: ctx.itemId || null, replyItemId: null,
      log: [], created: new Date().toISOString(), updated: null, doneAt: null,
    };
  }
  function addLog(it, kind, text, extra) { it.log = it.log || []; it.log.unshift(Object.assign({ id: uid(), ts: new Date().toISOString(), kind, text }, extra || {})); }

  function findForMail(ctx) {
    if (!ctx) return null;
    const items = Store.items();
    if (ctx.key && Store.get(ctx.key)) return Store.get(ctx.key);
    if (ctx.conversationId) { const m = items.find(i => i.conversationId === ctx.conversationId); if (m) return m; }
    if (ctx.itemId) { const m = items.find(i => (i.itemIds || []).includes(ctx.itemId)); if (m) return m; }
    const s = normSubj(ctx.subject);
    if (!s) return null;
    if (!ctx.compose && !ctx.isSent && ctx.from) {
      const f = (ctx.from.emailAddress || '').toLowerCase();
      const m = items.find(i => i.type === 'wacht' && i.status === 'open' && !i.conversationId && normSubj(i.subject) === s && (i.contacts || []).some(c => c.email === f));
      if (m) return m;
    }
    if (!ctx.compose && ctx.isSent) {
      const m = items.find(i => i.direction === 'verstuurd' && !i.mainItemId && !i.conversationId && normSubj(i.subject) === s);
      if (m) return m;
    }
    return null;
  }

  /* Werk een gevonden item bij met wat we nu over de mail weten. Geeft het item terug (of null). */
  function processMail() {
    const ctx = state.ctx; if (!ctx || ctx.compose) return null;
    const it = findForMail(ctx); if (!it) return null;
    let changed = false;
    if (ctx.conversationId && !it.conversationId) { it.conversationId = ctx.conversationId; changed = true; }
    if (ctx.itemId && !(it.itemIds || []).includes(ctx.itemId)) { it.itemIds = [...(it.itemIds || []), ctx.itemId]; changed = true; }
    if (ctx.itemId && ctx.isSent && it.direction === 'verstuurd' && !it.mainItemId) { it.mainItemId = ctx.itemId; changed = true; }
    if (ctx.itemId && !it.mainItemId && !ctx.isSent && it.direction === 'ontvangen') { it.mainItemId = ctx.itemId; changed = true; }
    const isReply = it.type === 'wacht' && !ctx.isSent && ctx.itemId && ctx.date > it.created &&
      !(it.log || []).some(e => e.kind === 'reply' && e.ref === ctx.itemId);
    if (isReply) {
      const who = (ctx.from && (ctx.from.displayName || ctx.from.emailAddress)) || 'onbekend';
      addLog(it, 'reply', `Antwoord ontvangen van ${who}`, { ref: ctx.itemId, ts: ctx.date });
      it.log.sort((a, b) => b.ts.localeCompare(a.ts));
      it.replyItemId = ctx.itemId; it.replyReceived = true; changed = true;
    }
    if (changed) Store.put(it);
    syncCategory(it.status === 'afgerond' ? null : it.type);
    return it;
  }

  /* ------------------------------------------------------------------ */
  /* Acties                                                              */
  /* ------------------------------------------------------------------ */
  const Act = {
    setDeadline(it, d) {
      if ((it.deadline || null) === (d || null)) return;
      const from = it.deadline ? fmtDate(it.deadline) : null;
      it.deadline = d || null;
      addLog(it, 'deadline', d ? (from ? `Deadline gewijzigd: ${from} → ${fmtDate(d)}` : `Deadline ingesteld: ${fmtDate(d)}`) : `Deadline verwijderd (was ${from})`);
      /* Een opmerking met een deadline wordt automatisch "Zelf doen" of "Wacht op antwoord". */
      if (d && it.type === 'notitie') {
        const t = it.direction === 'verstuurd' ? 'wacht' : 'zelf';
        addLog(it, 'type', `Soort gewijzigd: ${TYPES.notitie.label} → ${TYPES[t].label}`); it.type = t;
        if (isCurrent(it)) syncCategory(t);
      }
      Store.put(it); render();
    },
    setType(it, type) {
      if (it.type === type) return;
      addLog(it, 'type', `Soort gewijzigd: ${TYPES[it.type].label} → ${TYPES[type].label}`);
      it.type = type; Store.put(it); if (isCurrent(it)) syncCategory(type); render();
    },
    done(it) {
      it.status = 'afgerond'; it.doneAt = new Date().toISOString(); addLog(it, 'done', 'Afgerond');
      Store.put(it); if (isCurrent(it)) syncCategory(null); toast('Afgerond ✓'); render();
    },
    reopen(it) {
      it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend');
      Store.put(it); if (isCurrent(it)) syncCategory(it.type); render();
    },
    addNote(it, text) {
      text = (text || '').trim(); if (!text) return false;
      addLog(it, 'note', text); Store.put(it); return true;
    },
    editNote(it, id, text) {
      const e = it.log.find(x => x.id === id); if (!e) return;
      text = (text || '').trim(); if (!text) return;
      e.text = text; e.edited = new Date().toISOString(); Store.put(it);
    },
    deleteNote(it, id) {
      if (!confirm('Deze opmerking verwijderen?')) return;
      it.log = it.log.filter(x => x.id !== id); Store.put(it); render();
    },
    removeItem(it) {
      if (!confirm(`"${it.subject}" helemaal uit je overzicht verwijderen, inclusief het logboek?\n\nTip: kies liever "Afgerond" als je het logboek wilt bewaren.`)) return;
      Store.remove(it.id); if (isCurrent(it)) syncCategory(null);
      state.selectedId = null; state.view = 'list'; render();
    },
  };
  const isCurrent = it => MODE !== 'dialog' && state.ctx && !state.ctx.compose && findForMail(state.ctx) === it;

  /* ------------------------------------------------------------------ */
  /* Weergave: onderdelen                                                */
  /* ------------------------------------------------------------------ */
  function typePill(it) {
    if (it.status === 'afgerond') return h('span', { class: 'pill done' }, '✓ Afgerond');
    const t = TYPES[it.type]; return h('span', { class: 'pill ' + it.type }, t.icon + ' ' + t.label);
  }
  function deadlinePill(d) { const i = deadlineInfo(d); return h('span', { class: 'dl ' + i.cls }, i.text); }

  function deadlinePicker(value, onPick, opts) {
    opts = opts || {};
    const input = h('input', { type: 'date', class: 'inp', value: value || '', 'aria-label': 'Deadline', onchange: e => onPick(e.target.value || null) });
    return h('div', { class: 'field' },
      h('div', { class: 'chips' },
        QUICK.map(([l, f]) => { const d = f(); return h('button', { class: 'chip' + (value === d ? ' on' : ''), type: 'button', onclick: () => onPick(d) }, l); }),
        opts.allowNone ? h('button', { class: 'chip' + (!value ? ' on' : ''), type: 'button', onclick: () => onPick(null) }, 'Geen') : null),
      h('div', { class: 'row' }, input, value ? deadlinePill(value) : null));
  }

  function noteInput(onAdd, placeholder) {
    const ta = h('textarea', { class: 'ta', rows: 1, placeholder: placeholder || 'Nieuwe opmerking…', 'aria-label': 'Nieuwe opmerking',
      oninput: e => { e.target.style.height = 'auto'; e.target.style.height = Math.min(e.target.scrollHeight + 2, 200) + 'px'; },
      onkeydown: e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); go(); } } });
    function go() { if (onAdd(ta.value)) { ta.value = ''; render(); } else ta.focus(); }
    return h('div', { class: 'stack', style: 'gap:4px' },
      h('div', { class: 'addnote' }, ta, h('button', { class: 'b p', type: 'button', onclick: go }, 'Toevoegen')),
      h('div', { class: 'hint' }, 'Ctrl+Enter om snel toe te voegen. Alleen jij ziet je opmerkingen.'));
  }

  const EV_ICON = { note: 'note', sent: 'send', reply: 'inbox', deadline: 'cal', done: 'check', reopen: 'undo', type: 'swap', created: 'note' };
  function logView(it) {
    const entries = (it.log || []).filter(e => !state.onlyNotes || e.kind === 'note');
    const noteCount = (it.log || []).filter(e => e.kind === 'note').length;
    return h('div', { class: 'stack', style: 'gap:10px' },
      h('div', { class: 'loghead' }, h('b', null, 'Logboek'), h('span', { class: 'cnt' }, String((it.log || []).length)),
        h('span', { style: 'flex:1' }),
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.onlyNotes = !state.onlyNotes; render(); } },
          state.onlyNotes ? 'Alles tonen' : `Alleen opmerkingen (${noteCount})`)),
      noteInput(text => Act.addNote(it, text)),
      entries.length ? h('div', { class: 'tl' }, entries.map(e => logEntry(it, e))) :
        h('div', { class: 'hint' }, state.onlyNotes ? 'Nog geen opmerkingen.' : 'Het logboek is nog leeg.'));
  }
  function logEntry(it, e) {
    const isNote = e.kind === 'note';
    const cls = 'ev ' + (isNote ? 'note' : e.kind === 'reply' ? 'reply' : e.kind === 'done' ? 'done' : 'sys');
    if (state.editingNote === e.id) {
      const ta = h('textarea', { class: 'ta', value: e.text });
      setTimeout(() => ta.focus(), 0);
      return h('div', { class: cls }, h('span', { class: 'dot' }, icon('pen', 'sm')),
        h('div', { class: 'when' }, fmtTs(e.ts), ' · bewerken'), ta,
        h('div', { class: 'row', style: 'margin-top:6px' },
          h('button', { class: 'b p sm', type: 'button', onclick: () => { Act.editNote(it, e.id, ta.value); state.editingNote = null; render(); } }, 'Opslaan'),
          h('button', { class: 'b sm', type: 'button', onclick: () => { state.editingNote = null; render(); } }, 'Annuleren')));
    }
    return h('div', { class: cls },
      h('span', { class: 'dot' }, icon(EV_ICON[e.kind] || 'note', 'sm')),
      h('div', { class: 'when' }, fmtTs(e.ts), e.edited ? h('span', { class: 'edited' }, ' · bewerkt') : null,
        isNote ? h('span', { class: 'acts' },
          h('button', { class: 'iconbtn', title: 'Bewerken', 'aria-label': 'Bewerken', type: 'button', onclick: () => { state.editingNote = e.id; render(); } }, icon('pen', 'sm')),
          h('button', { class: 'iconbtn', title: 'Verwijderen', 'aria-label': 'Verwijderen', type: 'button', onclick: () => Act.deleteNote(it, e.id) }, icon('trash', 'sm'))) : null),
      h('div', { class: 'tx' }, e.text));
  }

  function detailView(it, opts) {
    opts = opts || {};
    const done = it.status === 'afgerond';
    const mailId = it.mainItemId || it.replyItemId;
    const dateLbl = it.direction === 'verstuurd' ? 'Verstuurd' : 'Ontvangen';
    return h('div', { class: 'stack' },
      opts.banner || null,
      h('div', { class: 'dhead' },
        h('div', { class: 'row', style: 'justify-content:space-between' }, typePill(it), it.deadline && !done ? deadlinePill(it.deadline) : null),
        opts.showSubject !== false ? h('h2', null, it.subject) : null,
        h('div', { class: 'meta' }, `${it.direction === 'verstuurd' ? 'Aan' : 'Van'}: ${contactText(it)} · ${dateLbl} ${fmtTs(it.mailDate)}`)),
      h('div', { class: 'row' },
        done ? h('button', { class: 'b', type: 'button', onclick: () => Act.reopen(it) }, icon('undo'), 'Heropenen')
             : h('button', { class: 'b g', type: 'button', onclick: () => Act.done(it) }, icon('check'), 'Afgerond'),
        opts.showOpen && mailId ? h('button', { class: 'b', type: 'button', onclick: () => openMail(mailId) }, icon('open'), 'Open mail') : null,
        h('span', { style: 'flex:1' }),
        h('div', { class: 'menu' },
          h('button', { class: 'iconbtn', title: 'Meer', 'aria-label': 'Meer acties', type: 'button', onclick: () => { state.menuOpen = !state.menuOpen; render(); } }, icon('more')),
          state.menuOpen ? h('div', { class: 'pop' },
            h('button', { type: 'button', class: 'danger', onclick: () => { state.menuOpen = false; Act.removeItem(it); } }, icon('trash'), 'Verwijderen uit overzicht')) : null)),
      !done ? h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Soort'),
        h('div', { class: 'chips', role: 'group' }, Object.entries(TYPES).map(([k, t]) =>
          h('button', { class: 'chip' + (it.type === k ? ' on' : ''), type: 'button', 'aria-pressed': String(it.type === k), onclick: () => Act.setType(it, k) }, `${t.icon} ${t.label}`)))) : null,
      !done ? h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Deadline'), deadlinePicker(it.deadline, d => Act.setDeadline(it, d), { allowNone: true })) : null,
      h('div', { class: 'divider' }),
      logView(it));
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Mail schrijven                                            */
  /* ------------------------------------------------------------------ */
  function composeView() {
    const ctx = state.ctx;
    if (!ctx) return h('div', { class: 'pad' }, 'Geen mail gevonden.');
    const existing = findForMail(ctx);
    if (!state.compose) state.compose = { on: existing ? existing.type === 'wacht' && existing.status === 'open' : true, deadline: (existing && existing.deadline) || addWorkdays(3), note: '' };
    const c = state.compose;
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' },
      h('div', { class: 'check' + (c.on ? ' on' : ''), role: 'checkbox', 'aria-checked': String(c.on), tabindex: 0,
        onclick: () => { c.on = !c.on; render(); }, onkeydown: e => { if (e.key === ' ' || e.key === 'Enter') { e.preventDefault(); c.on = !c.on; render(); } } },
        h('span', { class: 'box' }, c.on ? icon('check', 'sm') : null), 'Antwoord verwacht'),
      c.on ? h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Deadline'), deadlinePicker(c.deadline, d => { c.deadline = d; render(); })) : null,
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Opmerking (alleen voor jou)'),
        h('textarea', { class: 'ta', placeholder: 'Bijvoorbeeld: offerte nodig vóór vrijdag', value: c.note, oninput: e => { c.note = e.target.value; } })),
      h('div', { class: 'hint' }, 'De opmerking wordt niet meegestuurd. Na verzenden staat deze mail in je overzicht.'),
      h('div', { class: 'row' }, h('button', { class: 'b p', type: 'button', onclick: saveCompose }, 'Opslaan')),
      existing && existing.log && existing.log.length ? h('div', { class: 'stack', style: 'gap:8px;margin-top:6px' },
        h('div', { class: 'divider' }), h('div', { class: 'loghead' }, h('b', null, 'Eerder in dit gesprek'), h('span', { class: 'cnt' }, String(existing.log.length))),
        h('div', { class: 'tl' }, existing.log.slice(0, 5).map(e => h('div', { class: 'ev ' + (e.kind === 'note' ? 'note' : 'sys') },
          h('span', { class: 'dot' }, icon(EV_ICON[e.kind] || 'note', 'sm')), h('div', { class: 'when' }, fmtTs(e.ts)), h('div', { class: 'tx' }, e.text))))) : null));
  }
  async function saveCompose() {
    const c = state.compose; const m = mb(); const item = m.item;
    state.ctx = await readContext();             // onderwerp/ontvangers kunnen intussen gewijzigd zijn
    const ctx = state.ctx;
    let it = findForMail(ctx);
    if (!c.on) {
      if (it && it.type === 'wacht') {
        if (!confirm('Vinkje uit: deze mail verdwijnt als "Wacht op antwoord" uit je overzicht. Doorgaan?')) return;
        if ((it.log || []).some(e => e.kind === 'note')) { Act.setType(it, 'notitie'); it.deadline = null; Store.put(it); }
        else Store.remove(it.id);
      }
      if (c.note.trim()) { it = it && Store.get(it.id) ? it : newItem(ctx, 'notitie'); Act.addNote(it, c.note); Store.put(it); await tagCompose(it, null); }
      else await tagCompose(null, null);
      c.note = ''; toast('Opgeslagen'); render(); return;
    }
    if (!c.deadline) { toast('Kies een deadline.', true); return; }
    const isNew = !it;
    if (isNew) { it = newItem(ctx, 'wacht'); addLog(it, 'sent', 'Gemarkeerd bij schrijven: antwoord verwacht'); }
    else {
      it.subject = ctx.subject || it.subject;
      if (ctx.to && ctx.to.length) it.contacts = newItem(ctx, 'wacht').contacts;
      if (it.type !== 'wacht') { addLog(it, 'type', `Soort gewijzigd: ${TYPES[it.type].label} → ${TYPES.wacht.label}`); it.type = 'wacht'; }
      if (it.status === 'afgerond') { it.status = 'open'; addLog(it, 'reopen', 'Heropend bij nieuwe mail'); }
    }
    if (it.deadline !== c.deadline) { if (!isNew || it.deadline) addLog(it, 'deadline', `Deadline: ${fmtDate(c.deadline)}`); it.deadline = c.deadline; }
    if (isNew) addLog(it, 'deadline', `Deadline: ${fmtDate(c.deadline)}`);
    if (c.note.trim()) addLog(it, 'note', c.note.trim());
    if (!Store.put(it)) return;
    await tagCompose(it, `Antwoord verwacht — deadline ${fmtDate(c.deadline)}. Na verzenden komt deze mail in je overzicht.`);
    c.note = ''; toast('Opgeslagen ✓'); render();
  }
  /* Koppel het concept aan het item (eigen eigenschap), zet categorie en melding. */
  async function tagCompose(it, message) {
    const item = mb().item;
    try {
      const { props } = await readCustomKey(item);
      if (props) { if (it) props.set(PROP_KEY, it.id); else props.remove(PROP_KEY); await pa(cb => props.saveAsync(cb)); }
    } catch (e) { console.warn('eigenschap', e); }
    await syncCategory(it && it.status === 'open' ? it.type : null);
    try {
      if (message) await pa(cb => item.notificationMessages.replaceAsync('mijnOpvolging', { type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage, message: message.slice(0, 150), icon: 'Icon.16', persistent: true }, cb));
      else await pa(cb => item.notificationMessages.removeAsync('mijnOpvolging', cb)).catch(() => {});
    } catch (e) { console.warn('melding', e); }
    try { if (hasSet('1.3')) await pa(cb => item.saveAsync(cb)); } catch (e) { console.warn('concept opslaan', e); }
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Deze mail (lezen)                                         */
  /* ------------------------------------------------------------------ */
  function mailView() {
    const ctx = state.ctx;
    if (!ctx) return h('div', { class: 'empty' }, h('div', { class: 'big' }, '✉️'), 'Selecteer een mail om opmerkingen of een deadline toe te voegen.');
    const it = findForMail(ctx);
    if (it) {
      const justReplied = it.type === 'wacht' && it.status === 'open' && it.replyItemId === ctx.itemId;
      const banner = justReplied ? h('div', { class: 'bar ok' }, icon('check', 'lg'), h('div', null, h('b', null, 'Dit is het antwoord waarop je wachtte'),
        `Verstuurd ${fmtTs(it.mailDate)}${it.deadline ? ' · deadline ' + fmtDate(it.deadline) : ''}. Klaar? Klik op Afgerond.`)) : null;
      return h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(it, { banner, showSubject: false })));
    }
    const sent = ctx.isSent;
    const create = (type, deadline, note) => {
      const n = newItem(ctx, type);
      addLog(n, 'created', sent ? 'Gemarkeerd vanuit Verzonden items' : 'Gemarkeerd vanuit Postvak IN');
      if (deadline) { n.deadline = deadline; addLog(n, 'deadline', `Deadline: ${fmtDate(deadline)}`); }
      if (note) addLog(n, 'note', note.trim());
      Store.put(n); syncCategory(type); render(); return true;
    };
    const t = sent ? 'wacht' : 'zelf';
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' },
      h('div', { class: 'bar info' }, icon('note', 'lg'), h('div', null, h('b', null, 'Nog niet in je overzicht'),
        'Voeg een opmerking toe of geef een deadline. De mail komt dan automatisch in je overzicht.')),
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Opmerking'), noteInput(text => text.trim() ? create('notitie', null, text) : false, 'Schrijf een opmerking…')),
      h('div', { class: 'divider' }),
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, sent ? '⏳ Wacht op antwoord, met deadline' : '📥 Zelf doen, met deadline'),
        deadlinePicker(null, d => d && create(t, d, null))),
      h('div', { class: 'hint' }, sent ? 'Je hebt deze mail zelf verstuurd. Met een deadline houd je bij dat je op een antwoord wacht.' : 'Met een deadline zet je deze mail op je lijst om zelf af te handelen.')));
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Overzicht                                                 */
  /* ------------------------------------------------------------------ */
  function sortItems(items) {
    const order = Object.fromEntries(BUCKETS.map((b, i) => [b[0], i]));
    return items.slice().sort((a, b) => {
      const ba = order[bucket(a)], bb = order[bucket(b)]; if (ba !== bb) return ba - bb;
      if (a.status === 'afgerond') return (b.doneAt || '').localeCompare(a.doneAt || '');
      if (a.deadline && b.deadline && a.deadline !== b.deadline) return a.deadline.localeCompare(b.deadline);
      return (b.updated || '').localeCompare(a.updated || '');
    });
  }
  function matchFilter(it, f) {
    if (f === 'afgerond') return it.status === 'afgerond';
    if (it.status === 'afgerond') return false;
    if (f === 'open') return true;
    if (f === 'telaat') return bucket(it) === 'telaat';
    return it.type === f;
  }
  function matchSearch(it, q) {
    if (!q) return true; q = q.toLowerCase();
    return [it.subject, contactText(it), ...(it.log || []).map(e => e.text)].some(s => (s || '').toLowerCase().includes(q));
  }
  function backupDue() {
    if (!Store.items().length) return false;
    const lb = Store.data.lastBackup; if (!lb) return true;
    return (Date.now() - new Date(lb).getTime()) / 86400000 > BACKUP_REMIND_DAYS;
  }

  function overviewList() {
    const all = Store.items();
    const counts = Object.fromEntries(FILTERS.map(([k]) => [k, all.filter(i => matchFilter(i, k)).length]));
    const shown = sortItems(all.filter(i => matchFilter(i, state.filter) && matchSearch(i, state.search)));
    const groups = BUCKETS.map(([k, label, color]) => [k, label, color, shown.filter(i => bucket(i) === k)]).filter(g => g[3].length);
    const searchInput = h('input', { type: 'search', placeholder: 'Zoeken in onderwerp en opmerkingen', value: state.search, 'aria-label': 'Zoeken',
      oninput: e => { state.search = e.target.value; const pos = e.target.selectionStart; render(); const el = document.querySelector('.search input'); if (el) { el.focus(); el.setSelectionRange(pos, pos); } } });
    const open = all.filter(i => i.status !== 'afgerond');
    const kpi = (cls, n, label, f) => h('button', { class: 'kpi ' + cls, type: 'button', onclick: () => { state.filter = f; render(); } }, h('b', null, String(n)), label);
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('div', { class: 'ovtools' },
        backupDue() ? h('div', { class: 'bar warn', style: 'padding:6px 10px' }, icon('shield'), h('div', { style: 'flex:1' },
          Store.data.lastBackup ? `Je laatste back-up is van ${fmtTs(Store.data.lastBackup)}.` : 'Je hebt nog geen back-up gemaakt.'),
          h('button', { class: 'b sm', type: 'button', onclick: () => { state.view = 'backup'; render(); } }, 'Back-up maken')) : null,
        state.wide ? h('div', { class: 'kpis' },
          kpi('late', open.filter(i => bucket(i) === 'telaat').length, 'te laat', 'telaat'),
          kpi('today', open.filter(i => bucket(i) === 'vandaag').length, 'vandaag', 'open'),
          kpi('ok', open.filter(i => ['week', 'later'].includes(bucket(i))).length, 'op schema', 'open'),
          kpi('all', open.filter(i => !i.deadline).length, 'zonder deadline', 'open')) : null,
        h('div', { class: 'filters', role: 'tablist' }, FILTERS.map(([k, l]) => h('button', {
          class: 'filter' + (state.filter === k ? ' on' : '') + (k === 'telaat' && counts[k] ? ' late' : ''), role: 'tab', type: 'button',
          onclick: () => { state.filter = k; render(); } }, l, h('span', { class: 'n' }, ` ${counts[k]}`)))),
        h('div', { class: 'row', style: 'flex-wrap:nowrap' }, h('label', { class: 'search' }, icon('search'), searchInput),
          !state.wide && MODE !== 'dialog' ? h('button', { class: 'iconbtn', title: 'Groot venster', 'aria-label': 'Open in groot venster', type: 'button', onclick: openDialog }, icon('expand')) : null,
          h('button', { class: 'iconbtn', title: 'Back-up en herstel', 'aria-label': 'Back-up en herstel', type: 'button', onclick: () => { state.view = 'backup'; render(); } }, icon('shield')))),
      h('div', { class: 'scroll' },
        groups.length ? groups.map(([k, label, color, list]) => [
          h('div', { class: 'grp' }, h('span', { class: 'sw', style: `background:${color}` }), label, h('span', { class: 'n' }, `(${list.length})`)),
          list.map(it => listRow(it))])
        : h('div', { class: 'empty' }, h('div', { class: 'big' }, all.length ? '🔍' : '📋'),
            all.length ? 'Niets gevonden met dit filter of deze zoekopdracht.' :
            ['Je overzicht is nog leeg.', h('br'), 'Open een mail en voeg een opmerking of deadline toe, of zet bij het schrijven van een mail het vinkje "Antwoord verwacht" aan.'])));
  }
  function listRow(it) {
    const ln = lastNote(it);
    const sel = state.selectedId === it.id && state.wide;
    return h('div', { class: 'it' + (sel ? ' sel' : ''), role: 'button', tabindex: 0,
      onclick: () => { state.selectedId = it.id; state.view = 'detail'; state.menuOpen = false; state.editingNote = null; render(); },
      onkeydown: e => { if (e.key === 'Enter') e.currentTarget.click(); } },
      h('span', { class: 'ty', title: TYPES[it.type].label }, it.status === 'afgerond' ? '✓' : TYPES[it.type].icon),
      h('div', { class: 'mid' },
        h('div', { class: 's' }, it.subject),
        h('div', { class: 'c' }, `${it.direction === 'verstuurd' ? 'Aan' : 'Van'} ${contactText(it)}${it.replyReceived && it.type === 'wacht' ? ' · ✅ antwoord ontvangen' : ''}`),
        ln ? h('div', { class: 'ln' }, '📝 ', ln.text, h('span', { class: 'n' }, ` · ${(it.log || []).filter(e => e.kind === 'note').length}`)) : null),
      h('div', { class: 'right' }, it.status === 'afgerond' ? h('span', { class: 'meta' }, fmtTs(it.doneAt || it.updated).split(' · ')[0]) : deadlinePill(it.deadline)));
  }
  function overviewView() {
    if (state.view === 'backup') return backupView();
    const sel = state.selectedId && Store.get(state.selectedId);
    if (state.wide) {
      return h('div', { class: 'split' },
        h('div', { class: 'listcol' }, overviewList()),
        h('div', { class: 'detcol' }, sel ? h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(sel, { showOpen: true })))
          : h('div', { class: 'empty' }, h('div', { class: 'big' }, '👈'), 'Kies links een mail om het logboek te zien.')));
    }
    if (state.view === 'detail' && sel) {
      return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
        h('button', { class: 'back', type: 'button', onclick: () => { state.view = 'list'; state.menuOpen = false; render(); } }, icon('back'), 'Overzicht'),
        h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(sel, { showOpen: true }))));
    }
    return overviewList();
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Back-up en herstel                                        */
  /* ------------------------------------------------------------------ */
  function backupView() {
    const snaps = Store.snapshots().slice().reverse();
    const sum = Backup.summary(Store.data);
    const r = state.restore;
    const fileInput = h('input', { type: 'file', accept: '.json,application/json,text/plain', style: 'display:none', onchange: e => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const rd = new FileReader(); rd.onload = () => checkRestore(String(rd.result), f.name); rd.readAsText(f);
    } });
    const pasteTa = h('textarea', { class: 'ta', placeholder: 'Of plak hier de tekst van een back-up…', style: 'min-height:56px' });
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('button', { class: 'back', type: 'button', onclick: () => { state.view = state.selectedId && !state.wide ? 'detail' : 'list'; state.restore = null; render(); } }, icon('back'), 'Terug naar overzicht'),
      h('div', { class: 'scroll' }, h('div', { class: 'pad stack', style: state.wide ? 'max-width:760px' : '' },
        h('div', { class: 'card' },
          h('h3', null, 'Back-up maken'),
          h('div', { class: 'meta' }, `${sum.items} mails · ${sum.open} open · ${sum.notes} opmerkingen · ${Store.sizeKB()} kB`),
          h('div', { class: 'meta' }, 'Laatste back-up: ', Store.data.lastBackup ? fmtTs(Store.data.lastBackup) : 'nog nooit'),
          h('div', { class: 'row' },
            h('button', { class: 'b p', type: 'button', onclick: () => {
              if (download(Backup.fileName(), Backup.build(), 'application/json')) { Backup.markDone(); toast('Back-up gedownload. Bewaar hem in je OneDrive-map.'); render(); }
              else toast('Downloaden lukt niet. Gebruik "Kopiëren".', true);
            } }, icon('save'), 'Back-up downloaden'),
            h('button', { class: 'b', type: 'button', onclick: async () => {
              if (await copyText(Backup.build())) { Backup.markDone(); toast('Back-up gekopieerd. Plak hem in een mail aan jezelf of in een document.'); render(); }
              else toast('Kopiëren lukt niet in deze versie van Outlook.', true);
            } }, icon('copy'), 'Kopiëren')),
          h('div', { class: 'hint' }, 'Tip: bewaar het bestand in je OneDrive-map, dan staat het automatisch veilig in de cloud. Lukt downloaden niet, kies dan "Kopiëren" en plak de tekst in een mail aan jezelf.')),
        h('div', { class: 'card' },
          h('h3', null, 'Herstellen'),
          r ? restorePreview(r) : [
            h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => fileInput.click() }, 'Back-upbestand kiezen…'), fileInput),
            pasteTa,
            h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => checkRestore(pasteTa.value, 'geplakte tekst') }, 'Controleren')),
            h('div', { class: 'hint' }, 'Je ziet eerst wat er in de back-up staat. Pas daarna kies je Vervangen of Samenvoegen.')]),
        h('div', { class: 'card' },
          h('h3', null, 'Automatische momentopnamen'),
          h('div', { class: 'hint' }, 'Elke dag bewaart de add-in automatisch een kopie (laatste 7 dagen), en vlak voor elk herstel. Hiermee draai je een vergissing terug. Let op: deze kopieën staan op deze pc; maak voor een nieuwe pc een back-up hierboven.'),
          snaps.length ? snaps.map(s => { const ss = Backup.summary(s.data); return h('div', { class: 'snap' },
            h('div', { class: 'm' }, `${fmtTs(s.ts)} — ${s.reason}`, h('small', null, `${ss.items} mails · ${ss.notes} opmerkingen`)),
            h('button', { class: 'b sm', type: 'button', onclick: () => { state.restore = { data: s.data, source: `momentopname van ${fmtTs(s.ts)}`, summary: ss }; render(); } }, 'Terugzetten…')); })
            : h('div', { class: 'meta' }, 'Nog geen momentopnamen. De eerste wordt morgen gemaakt.')),
        h('div', { class: 'card' },
          h('h3', null, 'Exporteren naar Excel'),
          h('div', { class: 'hint' }, 'Een overzicht van al je mails en opmerkingen om te lezen, filteren of bewaren. Een Excel-bestand kun je niet gebruiken om te herstellen; gebruik daarvoor de back-up.'),
          h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => {
            if (download(`mijn-opvolging-${today()}.csv`, Backup.csv(), 'text/csv;charset=utf-8')) toast('Excel-bestand gedownload.');
            else toast('Downloaden lukt niet in deze versie van Outlook.', true);
          } }, icon('sheet'), 'Exporteren (.csv)'))))));
  }
  function checkRestore(text, source) {
    try { const o = Backup.parse(text); state.restore = { data: o.data, source: `${source} (gemaakt ${fmtTs(o.exported)})`, summary: Backup.summary(o.data) }; render(); }
    catch (e) { toast(e.message, true); }
  }
  function restorePreview(r) {
    const cur = Backup.summary(Store.data);
    return [
      h('div', { class: 'preview' }, h('b', null, 'In de back-up: '), `${r.summary.items} mails, ${r.summary.open} open, ${r.summary.notes} opmerkingen`, h('br'),
        h('span', { class: 'meta' }, `Bron: ${r.source}`), h('br'),
        h('b', null, 'Nu in je overzicht: '), `${cur.items} mails, ${cur.notes} opmerkingen`),
      h('div', { class: 'hint' }, h('b', null, 'Vervangen'), ': je huidige gegevens worden vervangen door de back-up. ', h('b', null, 'Samenvoegen'), ': wat ontbreekt wordt aangevuld, niets wordt verwijderd. In beide gevallen wordt eerst automatisch een momentopname gemaakt, zodat je dit kunt terugdraaien.'),
      h('div', { class: 'row' },
        h('button', { class: 'b p', type: 'button', onclick: () => { if (confirm('Je huidige gegevens vervangen door deze back-up?')) { if (Backup.replace(r.data)) { state.restore = null; toast('Hersteld ✓'); state.view = 'list'; render(); } } } }, 'Vervangen'),
        h('button', { class: 'b', type: 'button', onclick: () => { if (Backup.merge(r.data)) { state.restore = null; toast('Samengevoegd ✓'); state.view = 'list'; render(); } } }, 'Samenvoegen'),
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.restore = null; render(); } }, 'Annuleren'))];
  }

  /* ------------------------------------------------------------------ */
  /* Hoofdweergave                                                       */
  /* ------------------------------------------------------------------ */
  function render() {
    const app = document.getElementById('app');
    const scrollEl = app.querySelector('.scroll'); const scrollTop = scrollEl ? scrollEl.scrollTop : 0;
    app.innerHTML = '';
    let nav, body;
    if (MODE === 'compose') {
      nav = h('div', { class: 'topnav' }, h('span', { class: 'title' }, '⏳ Antwoord verwacht'));
      body = composeView();
    } else if (MODE === 'dialog') {
      nav = h('div', { class: 'topnav' }, h('span', { class: 'title' }, '📋 Mijn opvolging — overzicht'));
      body = overviewView();
    } else {
      const tab = (k, l) => h('button', { class: 'tab' + (state.tab === k ? ' on' : ''), type: 'button', onclick: () => { state.tab = k; state.menuOpen = false; state.editingNote = null; if (k === 'overzicht') state.view = 'list'; render(); } }, l);
      nav = h('div', { class: 'topnav', role: 'tablist' }, tab('mail', 'Deze mail'), tab('overzicht', 'Overzicht'));
      body = state.tab === 'mail' ? mailView() : overviewView();
    }
    app.append(nav, body);
    const ns = app.querySelector('.scroll'); if (ns && scrollTop) ns.scrollTop = scrollTop;
  }

  async function refreshContext() {
    try { state.ctx = await readContext(); } catch (e) { console.error(e); state.ctx = null; }
    state.compose = null; state.menuOpen = false; state.editingNote = null;
    processMail(); render();
  }

  function start() {
    Store.load(); Store.dailySnapshot();
    window.addEventListener('storage', e => { if (e.key === STORE_KEY) { Store.load(); render(); } });
    document.addEventListener('click', e => { if (state.menuOpen && !e.target.closest('.menu')) { state.menuOpen = false; render(); } });
    const m = mb();
    if (MODE !== 'dialog' && m) {
      if (m.addHandlerAsync && Office.EventType.ItemChanged && MODE === 'read') m.addHandlerAsync(Office.EventType.ItemChanged, refreshContext);
      refreshContext();
    } else render();
  }

  window.MijnOpvolging = { Store, Backup, state, render, _test: { normSubj, addWorkdays, deadlineInfo, bucket } };

  if (window.Office && Office.onReady) Office.onReady(start);
  else document.addEventListener('DOMContentLoaded', start);
})();
