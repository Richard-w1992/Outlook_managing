/* Mijn opvolging – Outlook-add-in
 * Statussen (jouw Outlook-categorieën), een vaste opmerking per mail, deadlines, logboek en één overzicht.
 * Alle gegevens blijven op deze pc (localStorage van de add-in); niets gaat naar een server.
 */
'use strict';
(function () {

  /* ------------------------------------------------------------------ */
  /* Instellingen                                                        */
  /* ------------------------------------------------------------------ */
  const STORE_KEY = 'mijnOpvolging.v1';
  const SNAP_KEY = 'mijnOpvolging.snapshots';
  const TAB_KEY = 'mijnOpvolging.tab';
  const COLOR_KEY = 'mijnOpvolging.catColors';
  const PROP_KEY = 'moKey';
  const THEME_KEY = 'mijnOpvolging.theme';
  const VERSION = '1.5.1';
  const CHUNK = 24000;
  const DATA_VERSION = 2;
  const MAX_AUTO_SNAPS = 7;
  const MAX_MANUAL_SNAPS = 3;
  const BACKUP_REMIND_DAYS = 7;

  /* Statussen = jouw Outlook-categorieën. Kleur alleen gebruikt als de categorie nog niet bestaat. */
  /* Standaardlijst; je eigen lijst staat in Store.data.statuses (aan te passen via Statussen beheren). */
  const DEFAULT_STATUSES = [
    { key: 'opmerking',   label: 'Opmerking',         cat: 'Opmerking',         color: 'Preset8', days: 0 },
    { key: 'actie',       label: 'Actie',             cat: 'Actie',             color: 'Preset0', days: 3 },
    { key: 'wachtinfo',   label: 'Wacht op info',     cat: 'Wacht op info',     color: 'Preset3', days: 3, waits: true },
    { key: 'gedelegeerd', label: 'Gedelegeerd',       cat: 'Gedelegeerd',       color: 'Preset7', days: 3, waits: true, delegate: true },
    { key: 'antwoord',    label: 'Antwoord verwacht', cat: 'Antwoord verwacht', color: 'Preset1', days: 3, waits: true },
    { key: 'done',        label: 'Afgerond',          cat: 'Afgerond',          color: 'Preset4', days: 0, fixed: true },
  ];
  let STATUS = {};            // sleutel → status (zonder 'done')
  let DONE = DEFAULT_STATUSES[5];
  const S = k => STATUS[k] || { key: k, label: k, cat: k, color: 'Preset12', days: 0 };
  function rebuildStatus() {
    const list = (Store.data && Store.data.statuses) || DEFAULT_STATUSES;
    STATUS = {}; for (const st of list) { if (st.key === 'done') DONE = st; else STATUS[st.key] = st; }
  }
  const pickDefault = k => (STATUS[k] && !STATUS[k].hidden ? k : (visibleStatuses()[0] || Object.values(STATUS)[0] || { key: k }).key);
  const defaultDeadline = k => (S(k).days ? addWorkdays(S(k).days) : null);
  const visibleStatuses = cur => Object.values(STATUS).filter(st => !st.hidden || st.key === cur);
  const LEGACY_CATS = { '⏳ Wacht op antwoord': 'antwoord', '📥 Zelf doen': 'actie', '📝 Opmerking': 'opmerking' };
  const TYPE_MIGRATE = { wacht: 'antwoord', zelf: 'actie', notitie: 'opmerking' };
  /* Outlook-categoriekleuren Preset0 … Preset24 */
  const PRESET_HEX = ['#e74856', '#f7630c', '#b4693d', '#f2c811', '#13a10e', '#00b7c3', '#8a8a3a', '#2f80ed', '#8764b8', '#c30052',
    '#69797e', '#4a5459', '#a0a0a0', '#6e6e6e', '#3b3a39', '#a4262c', '#ca5010', '#7a4f2a', '#c19c00', '#107c10',
    '#006666', '#5c5c1f', '#004e8c', '#5c2e91', '#8e0038'];

  const BUCKETS = [
    ['telaat', 'Te laat', 'var(--red)'],
    ['vandaag', 'Vandaag', 'var(--orange)'],
    ['week', 'Komende 7 dagen', 'var(--green)'],
    ['later', 'Later', 'var(--green)'],
    ['geen', 'Zonder deadline', 'var(--t4)'],
    ['afgerond', 'Afgerond', 'var(--t4)'],
  ];
  const QUICK = [['Morgen', () => addDays(1)], ['3 werkdagen', () => addWorkdays(3)], ['1 week', () => addDays(7)], ['2 weken', () => addDays(14)]];

  const params = new URLSearchParams(location.search);
  const MODE = params.get('mode') || 'read';           // compose | read | dialog
  const savedTab = (() => { try { return localStorage.getItem(TAB_KEY); } catch (e) { return null; } })();
  const state = {
    tab: MODE === 'dialog' ? 'overzicht' : (params.get('tab') || savedTab || 'mail'),
    ctx: null, ctxCats: [], filter: 'open', search: '', selectedId: null, onlyNotes: false,
    view: 'list', editingNote: null, restore: null, wide: MODE === 'dialog',
    compose: null, form: null, statusFilter: '', editStatus: null,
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
  const noteText = it => (it.note && it.note.text) || '';
  const lsGet = (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* vol */ } };

  /* Kleur van een categorie volgens jouw Outlook-instellingen (onthouden), anders de standaardkleur. */
  function catHex(cat, fallbackPreset) {
    const map = lsGet(COLOR_KEY, {});
    const preset = String(map[cat] || fallbackPreset || 'Preset12');
    const n = parseInt(preset.replace(/\D/g, ''), 10);
    return PRESET_HEX[isNaN(n) ? 12 : n] || PRESET_HEX[12];
  }
  const statusHex = key => (key === 'done' ? catHex(DONE.cat, DONE.color) : catHex(S(key).cat, S(key).color));
  const itemKey = it => (it.status === 'afgerond' ? 'done' : it.type);
  const itemLabel = it => (it.status === 'afgerond' ? DONE.label : S(it.type).label);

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
    user: '<circle cx="10" cy="7" r="3"/><path d="M4 17c.6-3.2 3-5 6-5s5.4 1.8 6 5"/>',
    copy: '<rect x="7" y="7" width="10" height="10" rx="1.5"/><path d="M13 7V4.5A1.5 1.5 0 0011.5 3h-7A1.5 1.5 0 003 4.5v7A1.5 1.5 0 004.5 13H7"/>',
    sheet: '<rect x="3" y="3" width="14" height="14" rx="2"/><path d="M3 8h14M3 12.5h14M8 8v9"/>',
    shield: '<path d="M10 2.5l6 2.5v4.5c0 4-2.8 6.6-6 8-3.2-1.4-6-4-6-8V5z"/>',
    tag: '<path d="M3 3h7l7 7-7 7-7-7z"/><circle cx="6.5" cy="6.5" r="1"/>',
    gear: '<circle cx="10" cy="10" r="2.6"/><path d="M10 2.5v2.2M10 15.3v2.2M2.5 10h2.2M15.3 10h2.2M4.7 4.7l1.5 1.5M13.8 13.8l1.5 1.5M4.7 15.3l1.5-1.5M13.8 6.2l1.5-1.5"/>',
    up: '<path d="M5 12.5l5-5 5 5"/>',
    down: '<path d="M5 7.5l5 5 5-5"/>',
    eye: '<path d="M2 10s3-5.5 8-5.5S18 10 18 10s-3 5.5-8 5.5S2 10 2 10z"/><circle cx="10" cy="10" r="2.3"/>',
    eyeoff: '<path d="M2 10s3-5.5 8-5.5S18 10 18 10s-3 5.5-8 5.5S2 10 2 10z"/><path d="M3 17L17 3"/>',
    moon: '<path d="M16 12.5A6.5 6.5 0 017.5 4a6.5 6.5 0 108.5 8.5z"/>',
    sun: '<circle cx="10" cy="10" r="3.2"/><path d="M10 2.5v2M10 15.5v2M2.5 10h2M15.5 10h2M4.7 4.7l1.4 1.4M13.9 13.9l1.4 1.4M4.7 15.3l1.4-1.4M13.9 6.1l1.4-1.4"/>',
    contrast: '<circle cx="10" cy="10" r="6.5"/><path d="M10 3.5v13a6.5 6.5 0 000-13z" fill="currentColor"/>',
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
      else if (k === 'disabled') el.disabled = !!v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const k of kids.flat(Infinity)) { if (k == null || k === false) continue; el.append(k.nodeType ? k : document.createTextNode(String(k))); }
    return el;
  }
  const swatch = hex => h('span', { class: 'sw', style: `background:${hex}` });
  /* ------------------------------------------------------------------ */
  /* Vloeiende onderdelen: alles komt in en gaat uit met een fade        */
  /* ------------------------------------------------------------------ */
  const reducedMotion = () => !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  /* Element laten uitfaden en daarna verwijderen */
  function fadeOut(el, cb) {
    if (!el || el.dataset.leaving) return;
    el.dataset.leaving = '1';
    const done = () => { el.remove(); if (cb) cb(); };
    if (reducedMotion()) { done(); return; }
    el.classList.add('leave');
    let fired = false; const fin = () => { if (!fired) { fired = true; done(); } };
    el.addEventListener('animationend', fin, { once: true }); setTimeout(fin, 260);
  }

  let toastTimer;
  function toast(msg, err) {
    document.querySelectorAll('.toast:not([data-leaving])').forEach(t => fadeOut(t));
    const t = h('div', { class: 'toast' + (err ? ' err' : ''), role: 'status' }, msg);
    document.body.append(t); clearTimeout(toastTimer); toastTimer = setTimeout(() => fadeOut(t), err ? 6000 : 2800);
  }

  /* Eén zwevend venster tegelijk (keuzelijst, kalender, menu) */
  let POP = null;
  function closePop(cb) { const p = POP; POP = null; if (p) { p.anchor.setAttribute('aria-expanded', 'false'); fadeOut(p.el, cb); } else if (cb) cb(); }
  function openPop(anchor, content, opts) {
    opts = opts || {};
    if (POP && POP.anchor === anchor) { closePop(); return; }
    closePop();
    const el = h('div', { class: 'popover', role: opts.role || 'dialog' }, content);
    document.body.append(el);
    const r = anchor.getBoundingClientRect(); const vw = innerWidth, vh = innerHeight;
    el.style.minWidth = Math.max(opts.minWidth || 0, r.width) + 'px';
    const w = el.offsetWidth, ht = el.offsetHeight;
    let left = opts.alignRight ? r.right - w : r.left; left = Math.max(8, Math.min(left, vw - w - 8));
    const below = r.bottom + 4 + ht <= vh - 8 || r.top < ht + 12;
    el.style.left = left + 'px'; el.style.top = (below ? r.bottom + 4 : r.top - ht - 4) + 'px';
    el.classList.add(below ? 'down' : 'up');
    if (below && r.bottom + 4 + ht > vh - 8) el.style.maxHeight = (vh - r.bottom - 12) + 'px';
    anchor.setAttribute('aria-expanded', 'true');
    POP = { el, anchor };
    const f = el.querySelector('[aria-selected=true],[data-focus]') || el.querySelector('button');
    if (f) f.focus({ preventScroll: true });
    if (f && f.scrollIntoView) f.scrollIntoView({ block: 'nearest' });
    return el;
  }
  document.addEventListener('mousedown', e => { if (POP && !POP.el.contains(e.target) && !POP.anchor.contains(e.target)) closePop(); }, true);
  document.addEventListener('keydown', e => {
    if (!POP) return;
    if (e.key === 'Escape') { const a = POP.anchor; closePop(); a.focus(); e.preventDefault(); return; }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      const opts = [...POP.el.querySelectorAll('[role=option],[role=menuitem]')]; if (!opts.length) return;
      const i = opts.indexOf(document.activeElement); const n = e.key === 'ArrowDown' ? Math.min(opts.length - 1, i + 1) : Math.max(0, i - 1);
      opts[n].focus(); e.preventDefault();
    }
  });
  addEventListener('resize', () => closePop());

  /* Keuzelijst in Outlook-stijl: options = [{ value, label, hex?, hint? }] */
  function dropdown(o) {
    const cur = o.options.find(x => x.value === o.value) || o.options[0] || { label: '' };
    const btn = h('button', { class: 'dd' + (o.cls ? ' ' + o.cls : ''), type: 'button', 'aria-haspopup': 'listbox', 'aria-expanded': 'false', 'aria-label': o.label, 'data-value': o.value == null ? '' : String(o.value),
      onclick: () => openPop(btn, h('div', { class: 'ddlist', role: 'listbox', 'aria-label': o.label }, o.options.map(x => {
        const on = x.value === o.value;
        return h('button', { type: 'button', role: 'option', class: 'ddo' + (on ? ' on' : ''), 'aria-selected': String(on), 'data-value': String(x.value),
          onclick: () => closePop(() => { if (!on) o.onChange(x.value); }) },
          x.hex ? swatch(x.hex) : null, h('span', { class: 'ddl' }, x.label, x.hint ? h('small', null, x.hint) : null), on ? icon('check', 'sm') : null);
      })), { role: 'presentation' }) },
      cur.hex ? swatch(cur.hex) : null, h('span', { class: 'ddv' }, cur.label), icon('down', 'sm chev'));
    return btn;
  }

  /* Datumkiezer (kalender) in Outlook-stijl */
  /* ISO-weeknummer (zoals in de Nederlandse agenda) */
  function isoWeek(d) { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1)); return Math.ceil(((t - y0) / 86400000 + 1) / 7); }
  const MAAND = ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober', 'november', 'december'];
  function datePicker(value, onPick, opts) {
    opts = opts || {};
    const btn = h('button', { class: 'dd date', type: 'button', 'aria-haspopup': 'dialog', 'aria-expanded': 'false', 'aria-label': opts.label || 'Deadline', 'data-value': value || '',
      onclick: () => { view = value ? parseDate(value) : new Date(); view.setDate(1); openPop(btn, cal(), { minWidth: 252 }); } },
      icon('cal'), h('span', { class: 'ddv' + (value ? '' : ' ph') }, value ? fmtDate(value) : 'Kies een datum'), value ? h('span', { class: 'wkb' }, 'wk ' + isoWeek(parseDate(value))) : null, icon('down', 'sm chev'));
    let view;
    function cal() {
      const wrap = h('div', { class: 'cal' });
      const draw = dir => {
        wrap.innerHTML = '';
        const y = view.getFullYear(), m = view.getMonth();
        const first = (new Date(y, m, 1).getDay() + 6) % 7; const days = new Date(y, m + 1, 0).getDate();
        const nav = d => { view = new Date(y, m + d, 1); draw(d); };
        const cells = [h('span', { class: 'wd wn' }, 'wk'), ...['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'].map(d => h('span', { class: 'wd' }, d))];
        const total = Math.ceil((first + days) / 7) * 7;
        for (let c = 0; c < total; c++) {
          const i = c - first;
          if (c % 7 === 0) cells.push(h('span', { class: 'wn', title: 'Weeknummer' }, String(isoWeek(new Date(y, m, Math.max(1, Math.min(days, i + 3)))))));
          if (i < 0 || i >= days) { cells.push(h('span')); continue; }
          const ds = toDateStr(new Date(y, m, i + 1)); const wk = (c % 7) >= 5;
          cells.push(h('button', { type: 'button', class: 'day' + (ds === value ? ' sel' : '') + (ds === today() ? ' tod' : '') + (wk ? ' wk' : ''), 'data-date': ds, 'data-focus': ds === value ? '1' : null,
            'aria-label': `${fmtDate(ds)}, week ${isoWeek(parseDate(ds))}`, onclick: () => closePop(() => onPick(ds)) }, String(i + 1)));
        }
        const grid = h('div', { class: 'grid' + (dir && !reducedMotion() ? (dir > 0 ? ' slide-l' : ' slide-r') : '') }, cells);
        wrap.append(
          h('div', { class: 'calh' }, h('b', null, `${MAAND[m]} ${y}`), h('span', { style: 'flex:1' }),
            h('button', { type: 'button', class: 'iconbtn sm', 'aria-label': 'Vorige maand', onclick: () => nav(-1) }, icon('up')),
            h('button', { type: 'button', class: 'iconbtn sm', 'aria-label': 'Volgende maand', onclick: () => nav(1) }, icon('down'))),
          grid,
          h('div', { class: 'calf' },
            h('button', { type: 'button', class: 'b sub', onclick: () => closePop(() => onPick(today())) }, 'Vandaag'),
            opts.allowNone && value ? h('button', { type: 'button', class: 'b sub', onclick: () => closePop(() => onPick(null)) }, 'Geen deadline') : null));
      };
      draw(0); return wrap;
    }
    return btn;
  }

  /* Menu (…) als zwevend venster */
  function menuButton(items) {
    const btn = h('button', { class: 'iconbtn', title: 'Meer', 'aria-label': 'Meer acties', 'aria-haspopup': 'menu', 'aria-expanded': 'false', type: 'button',
      onclick: () => openPop(btn, h('div', { class: 'menulist', role: 'menu' }, items.map(([ic, label, fn, danger]) =>
        h('button', { type: 'button', role: 'menuitem', class: danger ? 'danger' : '', onclick: () => closePop(fn) }, icon(ic), label))), { alignRight: true, role: 'presentation' }) }, icon('more'));
    return btn;
  }

  /* Bevestigingsvenster (vervangt de harde browser-popup) */
  function ask(text, o) {
    o = o || {};
    return new Promise(resolve => {
      const prev = document.activeElement;
      const close = v => { document.removeEventListener('keydown', key, true); fadeOut(ov, () => { if (prev && prev.focus) prev.focus(); }); resolve(v); };
      const key = e => { if (e.key === 'Escape') { e.preventDefault(); close(false); } };
      const ok = h('button', { class: 'b ' + (o.danger ? 'danger' : 'p'), type: 'button', 'data-ok': '1', onclick: () => close(true) }, o.ok || 'OK');
      const ov = h('div', { class: 'overlay', onmousedown: e => { if (e.target === ov) close(false); } },
        h('div', { class: 'modal', role: 'alertdialog', 'aria-modal': 'true', 'aria-label': o.title || 'Bevestigen' },
          o.title ? h('h3', null, o.title) : null,
          h('div', { class: 'mtext' }, text),
          h('div', { class: 'row', style: 'justify-content:flex-end' },
            h('button', { class: 'b', type: 'button', onclick: () => close(false) }, o.cancel || 'Annuleren'), ok)));
      document.addEventListener('keydown', key, true);
      document.body.append(ov); setTimeout(() => ok.focus(), 0);
    });
  }

  /* ------------------------------------------------------------------ */
  /* Thema: volg Outlook (licht/donker)                                  */
  /* ------------------------------------------------------------------ */
  function isDarkHex(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || '').trim()); if (!m) return null;
    const n = parseInt(m[1], 16); const r = n >> 16, g = (n >> 8) & 255, b = n & 255;
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.5;
  }
  function applyTheme(officeTheme) {
    let dark = null;
    const pref = lsGet(THEME_KEY, 'auto');
    const forced = pref !== 'auto' ? pref : params.get('theme');
    if (forced === 'dark' || forced === 'light') dark = forced === 'dark';
    try {
      const t = officeTheme || (window.Office && Office.context && Office.context.officeTheme);
      if (dark === null && t && t.bodyBackgroundColor) dark = isDarkHex(t.bodyBackgroundColor);
    } catch (e) { /* niet beschikbaar */ }
    if (dark === null && window.matchMedia) dark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    document.documentElement.dataset.theme = dark ? 'dark' : 'light';
  }

  /* ------------------------------------------------------------------ */
  /* Opslag                                                              */
  /* ------------------------------------------------------------------ */
  function migrate(data) {
    if (!data || !data.items) return data;
    if (!Array.isArray(data.statuses) || !data.statuses.length) data.statuses = clone(DEFAULT_STATUSES);
    if (!data.statuses.some(st => st.key === 'done')) data.statuses.push(clone(DEFAULT_STATUSES[5]));
    if ((data.version || 1) >= DATA_VERSION) return data;
    for (const it of Object.values(data.items)) {
      it.type = TYPE_MIGRATE[it.type] || it.type;
      if (!DEFAULT_STATUSES.some(d => d.key === it.type)) it.type = 'opmerking';
      it.log = it.log || [];
      if (!('note' in it)) {
        const i = it.log.findIndex(e => e.kind === 'note');
        it.note = i >= 0 ? it.log.splice(i, 1)[0] : null;
      }
      if (it.delegatedTo == null) it.delegatedTo = '';
    }
    data.version = DATA_VERSION;
    return data;
  }
  const Store = {
    data: null,
    empty() { return { version: DATA_VERSION, items: {}, statuses: clone(DEFAULT_STATUSES), lastBackup: null, lastSnapshot: null, updated: null }; },
    load() {
      try { const raw = localStorage.getItem(STORE_KEY); this.data = raw ? JSON.parse(raw) : this.empty(); }
      catch (e) { console.error(e); this.data = this.empty(); }
      if (!this.data.items) this.data.items = {};
      const before = this.data.version || 1;
      migrate(this.data); rebuildStatus();
      if (before < DATA_VERSION && Object.keys(this.data.items).length) {
        this.snapshot('manual', 'Voor update naar nieuwe statussen', clone(Object.assign({}, this.data, { version: before })));
        this.write();
      }
      return this.data;
    },
    write() {
      this.data.updated = new Date().toISOString();
      if (MODE === 'dialog') return true;                 // het paneel bewaart; zie notifyChanged
      try { localStorage.setItem(STORE_KEY, JSON.stringify(this.data)); return true; }
      catch (e) { toast('Opslaan mislukt: de opslag is vol. Maak een back-up en verwijder oude afgeronde items.', true); return false; }
    },
    save() { const ok = this.write(); if (ok) notifyChanged(); return ok; },
    items() { return Object.values(this.data.items); },
    get(id) { return this.data.items[id]; },
    put(it) { it.updated = new Date().toISOString(); this.data.items[it.id] = it; return this.save(); },
    remove(id) { delete this.data.items[id]; return this.save(); },
    sizeKB() { return Math.round(((localStorage.getItem(STORE_KEY) || '').length + (localStorage.getItem(SNAP_KEY) || '').length) * 2 / 1024); },
    snapshots() { return lsGet(SNAP_KEY, []); },
    writeSnapshots(arr) {
      while (arr.length) { try { localStorage.setItem(SNAP_KEY, JSON.stringify(arr)); return true; } catch (e) { arr.shift(); } }
      localStorage.removeItem(SNAP_KEY); return false;
    },
    snapshot(kind, reason, data) {
      let arr = this.snapshots();
      arr.push({ id: uid(), ts: new Date().toISOString(), kind, reason, data: data || clone(this.data) });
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

  /* Berichten tussen paneel en groot venster (dat heeft in de nieuwe Outlook eigen opslag). In stukken, i.v.m. maximale berichtgrootte. */
  function sendChunked(send, msg) {
    const text = JSON.stringify(msg); const id = uid(); const n = Math.max(1, Math.ceil(text.length / CHUNK));
    try { for (let i = 0; i < n; i++) send(JSON.stringify({ type: 'chunk', id, i, n, part: text.slice(i * CHUNK, (i + 1) * CHUNK) })); return true; }
    catch (e) { console.warn('bericht versturen', e); return false; }
  }
  const chunkBuf = {};
  function receiveChunked(raw, onMsg) {
    let m; try { m = JSON.parse(raw); } catch (e) { return; }
    if (m.type !== 'chunk') { onMsg(m); return; }
    const b = chunkBuf[m.id] = chunkBuf[m.id] || { parts: [], got: 0 };
    if (b.parts[m.i] == null) { b.parts[m.i] = m.part; b.got++; }
    if (b.got === m.n) { delete chunkBuf[m.id]; try { onMsg(JSON.parse(b.parts.join(''))); } catch (e) { console.warn(e); } }
  }

  function notifyChanged() {
    if (MODE === 'dialog') sendChunked(m => Office.context.ui.messageParent(m), { type: 'data', data: Store.data });
  }

  /* ------------------------------------------------------------------ */
  /* Back-up, herstel en export                                          */
  /* ------------------------------------------------------------------ */
  const Backup = {
    build() { return JSON.stringify({ app: 'mijn-opvolging', format: DATA_VERSION, exported: new Date().toISOString(), data: Store.data }, null, 1); },
    fileName() { return `mijn-opvolging-backup-${today()}.json`; },
    markDone() { Store.data.lastBackup = new Date().toISOString(); Store.write(); },
    parse(text) {
      let o; try { o = JSON.parse(text); } catch (e) { throw new Error('Dit is geen geldig back-upbestand (geen JSON).'); }
      if (!o || o.app !== 'mijn-opvolging' || !o.data || typeof o.data.items !== 'object') throw new Error('Dit bestand is geen back-up van Mijn opvolging.');
      o.data = migrate(clone(o.data));
      return o;
    },
    summary(data) {
      const items = Object.values(data.items || {});
      const notes = items.reduce((n, i) => n + (i.log || []).filter(e => e.kind === 'note').length + ((i.note && i.note.text) ? 1 : 0), 0);
      return { items: items.length, open: items.filter(i => i.status !== 'afgerond').length, notes };
    },
    replace(data) {
      Store.snapshot('manual', 'Voor herstel'); const keep = Store.data.lastBackup;
      Store.data = migrate(clone(data)); Store.data.lastBackup = keep; Store.data.lastSnapshot = today(); rebuildStatus(); return Store.save();
    },
    merge(data) {
      Store.snapshot('manual', 'Voor samenvoegen');
      data = migrate(clone(data));
      for (const st of data.statuses || []) if (!Store.data.statuses.some(x => x.key === st.key)) Store.data.statuses.push(st);
      rebuildStatus();
      for (const it of Object.values(data.items || {})) {
        const cur = Store.data.items[it.id];
        if (!cur) { Store.data.items[it.id] = it; continue; }
        const newer = (it.updated || '') > (cur.updated || '') ? it : cur;
        const other = newer === it ? cur : it;
        const ids = new Set(); const log = [];
        for (const e of [...(cur.log || []), ...(it.log || [])]) { if (!ids.has(e.id)) { ids.add(e.id); log.push(e); } }
        if (other.note && other.note.text && (!newer.note || newer.note.id !== other.note.id) && !ids.has(other.note.id)) log.push(Object.assign({ kind: 'note' }, other.note));
        log.sort((a, b) => b.ts.localeCompare(a.ts));
        newer.log = log; newer.itemIds = [...new Set([...(cur.itemIds || []), ...(it.itemIds || [])])];
        Store.data.items[it.id] = newer;
      }
      return Store.save();
    },
    csv() {
      const q = v => { const s = String(v == null ? '' : v); return /[";\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
      const rows = [['Onderwerp', 'Status', 'Deadline', 'Met', 'Gedelegeerd aan', 'Richting', 'Huidige opmerking', 'Datum/tijd', 'Logboek-type', 'Tekst']];
      const KIND = { note: 'Eerdere opmerking', sent: 'Verstuurd', reply: 'Antwoord ontvangen', mail: 'Nieuwe mail', deadline: 'Deadline', done: 'Afgerond', reopen: 'Heropend', type: 'Status gewijzigd', created: 'Gemarkeerd', delegate: 'Gedelegeerd' };
      for (const it of sortItems(Store.items())) {
        const base = [it.subject, itemLabel(it), it.deadline || '', contactText(it), it.delegatedTo || '', it.direction, noteText(it)];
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
  const OUR_CATS = () => [...Object.values(STATUS).flatMap(s => [s.cat, ...(s.oldCats || [])]), DONE.cat, ...(DONE.oldCats || []), ...Object.keys(LEGACY_CATS)];

  async function loadCategoryColors() {
    const m = mb(); if (!m || !hasSet('1.8') || !m.masterCategories) return null;
    const list = await pa(cb => m.masterCategories.getAsync(cb)).catch(() => null);
    if (!list) return null;
    const map = {}; for (const c of list) map[c.displayName] = String(c.color || '');
    lsSet(COLOR_KEY, map);
    return list;
  }
  async function ensureCategory(name, preset) {
    const m = mb(); if (!m || !m.masterCategories) return;
    const list = await loadCategoryColors() || [];
    if (list.some(c => c.displayName === name)) return;          // bestaat al: jouw kleur blijft
    await pa(cb => m.masterCategories.addAsync([{ displayName: name, color: Office.MailboxEnums.CategoryColor[preset] }], cb)).catch(e => console.warn('categorie toevoegen', e));
    await loadCategoryColors();
  }
  async function currentCats() {
    const m = mb(); const item = m && m.item; if (!item || !item.categories || !hasSet('1.8')) return [];
    try { return ((await pa(cb => item.categories.getAsync(cb))) || []).map(c => c.displayName); } catch (e) { return []; }
  }
  /* Welke status hoort bij de categorieën op de mail? 'done' | statuskey | null */
  function statusFromCats(cats) {
    if (cats.includes(DONE.cat)) return 'done';
    for (const [k, s] of Object.entries(STATUS)) if (cats.includes(s.cat)) return k;
    for (const [n, k] of Object.entries(LEGACY_CATS)) if (cats.includes(n)) return k;
    return null;
  }
  /* Zet de categorie op de geopende mail: want = statuskey | 'done' | null (alles van ons weg). */
  async function syncCategory(want) {
    const m = mb(); const item = m && m.item; if (!item || !item.categories || !hasSet('1.8')) return false;
    try {
      const wantCat = want === 'done' ? DONE.cat : want ? S(want).cat : null;
      const cur = await currentCats();
      const remove = cur.filter(n => OUR_CATS().includes(n) && n !== wantCat);
      if (remove.length) await pa(cb => item.categories.removeAsync(remove, cb));
      if (wantCat && !cur.includes(wantCat)) {
        await ensureCategory(wantCat, want === 'done' ? DONE.color : S(want).color);
        await pa(cb => item.categories.addAsync([wantCat], cb));
      }
      state.ctxCats = cur.filter(n => !remove.includes(n)).concat(wantCat && !cur.includes(wantCat) ? [wantCat] : []);
      return true;
    } catch (e) { console.warn('categorie', e); return false; }
  }
  async function applyCat(it) {
    const want = it ? itemKey(it) : null;
    const ok = await syncCategory(want);
    if (ok && it && it.catSynced !== want && Store.get(it.id)) { it.catSynced = want; Store.write(); }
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
    const url = location.origin + location.pathname + '?mode=dialog&theme=' + (document.documentElement.dataset.theme || 'light');
    Office.context.ui.displayDialogAsync(url, { height: 85, width: 80, displayInIframe: false, promptBeforeOpen: false }, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { toast('Kon het grote venster niet openen.', true); return; }
      const dlg = r.value;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, a => receiveChunked(a.message, msg => {
        if (msg.type === 'open') openMail(msg.itemId);
        if (msg.type === 'hello') {
          if (!dlg.messageChild) { toast('Deze Outlook-versie kan het grote venster niet vullen. Gebruik het overzicht in het paneel.', true); return; }
          sendChunked(m => dlg.messageChild(m), { type: 'data', data: Store.data });
        }
        if (msg.type === 'data' && msg.data && msg.data.items) {
          Store.load(); Store.dailySnapshot();
          const keep = { lastBackup: Store.data.lastBackup, lastSnapshot: Store.data.lastSnapshot };
          Store.data = Object.assign(msg.data, keep); rebuildStatus(); Store.save(); render();
        }
      }));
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
      itemIds: ctx.itemId ? [ctx.itemId] : [], mainItemId: ctx.itemId || null, replyItemId: null, note: null, delegatedTo: '',
      log: [], created: new Date().toISOString(), updated: null, doneAt: null,
    };
  }
  function addLog(it, kind, text, extra) { it.log = it.log || []; it.log.unshift(Object.assign({ id: uid(), ts: new Date().toISOString(), kind, text }, extra || {})); }
  const sortLog = it => it.log.sort((a, b) => b.ts.localeCompare(a.ts));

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
      const m = items.find(i => S(i.type).waits && i.status === 'open' && !i.conversationId && normSubj(i.subject) === s && (i.contacts || []).some(c => c.email === f));
      if (m) return m;
    }
    if (!ctx.compose && ctx.isSent) {
      const m = items.find(i => i.direction === 'verstuurd' && !i.mainItemId && !i.conversationId && normSubj(i.subject) === s);
      if (m) return m;
    }
    return null;
  }

  /* Werk een gevonden item bij met wat we nu over de mail weten. */
  async function processMail() {
    const ctx = state.ctx; if (!ctx || ctx.compose) { state.ctxCats = ctx && ctx.compose ? await currentCats() : []; return null; }
    state.ctxCats = await currentCats();
    const it = findForMail(ctx); if (!it) return null;
    let changed = false;
    if (ctx.conversationId && !it.conversationId) { it.conversationId = ctx.conversationId; changed = true; }
    if (ctx.itemId && !(it.itemIds || []).includes(ctx.itemId)) { it.itemIds = [...(it.itemIds || []), ctx.itemId]; changed = true; }
    if (ctx.itemId && !it.mainItemId && ((ctx.isSent && it.direction === 'verstuurd') || (!ctx.isSent && it.direction === 'ontvangen'))) { it.mainItemId = ctx.itemId; changed = true; }
    /* Nieuwe mail van iemand anders in dit gesprek */
    const fresh = !ctx.isSent && ctx.itemId && ctx.date > it.created && !(it.log || []).some(e => (e.kind === 'reply' || e.kind === 'mail') && e.ref === ctx.itemId);
    if (fresh) {
      const who = (ctx.from && (ctx.from.displayName || ctx.from.emailAddress)) || 'onbekend';
      const waits = S(it.type).waits && it.status === 'open';
      addLog(it, waits ? 'reply' : 'mail', waits ? `Antwoord ontvangen van ${who}` : `Nieuwe mail van ${who} in dit gesprek`, { ref: ctx.itemId, ts: ctx.date });
      sortLog(it);
      if (waits) { it.replyItemId = ctx.itemId; it.replyReceived = true; }
      changed = true;
    }
    /* Categorie gewijzigd buiten de add-in om (bijvoorbeeld met een snelle stap)? Dan nemen we die over. */
    const catStatus = statusFromCats(state.ctxCats);
    if (catStatus && it.catSynced !== undefined && catStatus !== it.catSynced && catStatus !== itemKey(it)) {
      if (catStatus === 'done') { it.status = 'afgerond'; it.doneAt = new Date().toISOString(); addLog(it, 'done', 'Afgerond (via categorie in Outlook)'); }
      else {
        if (it.status === 'afgerond') { it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend (via categorie in Outlook)'); }
        if (it.type !== catStatus) { addLog(it, 'type', `Status gewijzigd via categorie: ${S(it.type).label} → ${S(catStatus).label}`); it.type = catStatus; }
      }
      changed = true;
    }
    if (changed) Store.put(it);
    await applyCat(it);
    return it;
  }

  /* ------------------------------------------------------------------ */
  /* Acties                                                              */
  /* ------------------------------------------------------------------ */
  const isCurrent = it => MODE !== 'dialog' && state.ctx && !state.ctx.compose && findForMail(state.ctx) === it;
  const Act = {
    setDeadline(it, d) {
      if ((it.deadline || null) === (d || null)) return;
      const from = it.deadline ? fmtDate(it.deadline) : null;
      it.deadline = d || null;
      addLog(it, 'deadline', d ? (from ? `Deadline gewijzigd: ${from} → ${fmtDate(d)}` : `Deadline ingesteld: ${fmtDate(d)}`) : `Deadline verwijderd (was ${from})`);
      Store.put(it); render();
    },
    setType(it, type) {
      if (it.type === type) return;
      addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(type).label}`);
      it.type = type;
      if (S(type).days && !it.deadline) { it.deadline = addWorkdays(S(type).days); addLog(it, 'deadline', `Deadline ingesteld: ${fmtDate(it.deadline)}`); }
      Store.put(it); if (isCurrent(it)) applyCat(it); render();
    },
    setDelegated(it, name) {
      name = (name || '').trim(); if ((it.delegatedTo || '') === name) return;
      it.delegatedTo = name; addLog(it, 'delegate', name ? `Gedelegeerd aan ${name}` : 'Gedelegeerd aan: leeggemaakt');
      Store.put(it); render();
    },
    done(it) {
      it.status = 'afgerond'; it.doneAt = new Date().toISOString(); addLog(it, 'done', 'Afgerond');
      Store.put(it); if (isCurrent(it)) applyCat(it); toast('Afgerond'); render();
    },
    reopen(it) {
      it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend');
      Store.put(it); if (isCurrent(it)) applyCat(it); render();
    },
    /* Vaste opmerking bijwerken: de vorige gaat met datum naar het logboek. */
    updateNote(it, text) {
      text = (text || '').trim();
      if (text === noteText(it)) return false;
      if (it.note && it.note.text) { it.log.push(Object.assign({}, it.note, { kind: 'note' })); sortLog(it); }
      it.note = text ? { id: uid(), ts: new Date().toISOString(), text } : null;
      Store.put(it); return true;
    },
    editNote(it, id, text) {
      const e = it.log.find(x => x.id === id); if (!e) return;
      text = (text || '').trim(); if (!text) return;
      e.text = text; e.edited = new Date().toISOString(); Store.put(it);
    },
    deleteNote(it, id) {
      ask('Deze eerdere opmerking uit het logboek verwijderen?', { ok: 'Verwijderen', danger: true }).then(y => { if (!y) return;
        it.log = it.log.filter(x => x.id !== id); Store.put(it); render(); });
    },
    removeItem(it) {
      ask(h('div', null, h('p', null, `"${it.subject}" helemaal uit je overzicht verwijderen, inclusief opmerking en logboek?`), h('p', { class: 'hint' }, 'Tip: kies liever Afgerond als je het logboek wilt bewaren.')),
        { title: 'Verwijderen uit overzicht', ok: 'Verwijderen', danger: true }).then(y => { if (!y) return;
        const cur = isCurrent(it); Store.remove(it.id); if (cur) syncCategory(null);
        state.selectedId = null; state.view = 'list'; render(); });
    },
  };

  /* ------------------------------------------------------------------ */
  /* Weergave: onderdelen                                                */
  /* ------------------------------------------------------------------ */
  const statusPill = it => h('span', { class: 'pill' }, swatch(statusHex(itemKey(it))), itemLabel(it));
  /* Dagenteller: groen = op schema (3+ dagen), oranje = kritisch (1-2 dagen), rood = heel kritisch (vandaag of te laat) */
  function daysLeft(d) {
    const n = daysUntil(d);
    const cls = n <= 0 ? 'r' : n <= 2 ? 'o' : 'g';
    const tip = n < 0 ? `${-n} ${-n === 1 ? 'dag' : 'dagen'} over de deadline` : n === 0 ? 'deadline is vandaag' : `nog ${n} ${n === 1 ? 'dag' : 'dagen'}`;
    return h('span', { class: 'days ' + cls, title: tip }, (n < 0 ? '−' + (-n) : String(n)) + (Math.abs(n) === 1 ? ' dag' : ' dagen'));
  }
  function deadlinePill(d) { const i = deadlineInfo(d); return h('span', { class: 'dl ' + i.cls }, i.text); }

  function statusChips(value, onPick) {
    return dropdown({ label: 'Status', value, onChange: onPick, cls: 'wide', options: visibleStatuses(value).map(st => ({ value: st.key, label: st.label, hex: statusHex(st.key) })) });
  }
  function deadlinePicker(value, onPick, opts) {
    opts = opts || {};
    return h('div', { class: 'row' }, datePicker(value, onPick, opts),
      h('div', { class: 'quick' },
        QUICK.map(([l, f]) => { const d = f(); return h('button', { class: 'chip' + (value === d ? ' on' : ''), type: 'button', onclick: () => onPick(d) }, l); }),
        opts.allowNone && value ? h('button', { class: 'chip', type: 'button', onclick: () => onPick(null) }, 'Geen') : null));
  }
  function delegatedField(value, onChange, placeholder) {
    return h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Gedelegeerd aan'),
      h('input', { class: 'inp', value: value || '', placeholder: placeholder || 'Naam van de collega', onchange: e => onChange(e.target.value) }));
  }

  /* Vaste opmerking met knop Bijwerken */
  function currentNoteBox(it) {
    const orig = noteText(it);
    const btn = h('button', { class: 'b p sm', type: 'button', disabled: true, onclick: () => go() }, orig ? 'Bijwerken' : 'Opslaan');
    const ta = h('textarea', { class: 'ta', placeholder: 'Schrijf hier je opmerking…', 'aria-label': 'Opmerking', value: orig,
      oninput: e => { btn.disabled = e.target.value.trim() === orig; },
      onkeydown: e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); go(); } } });
    function go() { if (Act.updateNote(it, ta.value)) { toast(orig ? 'Bijgewerkt — vorige opmerking staat in het logboek' : 'Opgeslagen'); render(); } }
    return h('div', { class: 'curnote' },
      h('div', { class: 'top' }, h('b', null, 'Opmerking'), it.note ? h('span', { class: 'meta' }, 'bijgewerkt ' + fmtTs(it.note.ts)) : null),
      ta,
      h('div', { class: 'row' }, btn, h('span', { class: 'hint' }, orig ? 'Bij bijwerken gaat de vorige opmerking naar het logboek.' : 'Ctrl+Enter om snel op te slaan.')));
  }

  const EV_ICON = { note: 'note', sent: 'send', reply: 'inbox', mail: 'inbox', deadline: 'cal', done: 'check', reopen: 'undo', type: 'tag', created: 'tag', delegate: 'user' };
  function logView(it) {
    const entries = (it.log || []).filter(e => !state.onlyNotes || e.kind === 'note');
    const noteCount = (it.log || []).filter(e => e.kind === 'note').length;
    return h('div', { class: 'stack', style: 'gap:10px' },
      h('div', { class: 'loghead' }, h('b', null, 'Logboek'), h('span', { class: 'cnt' }, String((it.log || []).length)),
        h('span', { style: 'flex:1' }),
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.onlyNotes = !state.onlyNotes; render(); } },
          state.onlyNotes ? 'Alles tonen' : `Alleen opmerkingen (${noteCount})`)),
      entries.length ? h('div', { class: 'tl' }, entries.map(e => logEntry(it, e))) :
        h('div', { class: 'hint' }, state.onlyNotes ? 'Nog geen eerdere opmerkingen.' : 'Het logboek is nog leeg.'));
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
      h('div', { class: 'when' }, fmtTs(e.ts), isNote ? ' · opmerking' : null, e.edited ? h('span', { class: 'edited' }, ' · bewerkt') : null,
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
        opts.showSubject !== false ? h('h2', null, it.subject) : null,
        h('div', { class: 'meta' }, `${it.direction === 'verstuurd' ? 'Aan' : 'Van'}: ${contactText(it)} · ${dateLbl} ${fmtTs(it.mailDate)}`,
          it.delegatedTo ? ` · gedelegeerd aan ${it.delegatedTo}` : ''),
        done ? h('div', { class: 'meta' }, statusPill(it), ' ', fmtTs(it.doneAt || it.updated)) : null),
      h('div', { class: 'row' },
        done ? h('button', { class: 'b', type: 'button', onclick: () => Act.reopen(it) }, icon('undo'), 'Heropenen')
             : h('button', { class: 'b done', type: 'button', onclick: () => Act.done(it) }, icon('check'), 'Afgerond'),
        opts.showOpen && mailId ? h('button', { class: 'b', type: 'button', onclick: () => openMail(mailId) }, icon('open'), 'Open mail') : null,
        h('span', { style: 'flex:1' }),
        menuButton([['trash', 'Verwijderen uit overzicht', () => Act.removeItem(it), true]])),
      currentNoteBox(it),
      !done ? h('div', { class: 'grid2' },
        h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Status'), statusChips(it.type, k => Act.setType(it, k))),
        S(it.type).delegate ? delegatedField(it.delegatedTo, v => Act.setDelegated(it, v)) : null) : null,
      !done ? h('div', { class: 'field' }, h('span', { class: 'lbl row', style: 'gap:8px' }, 'Deadline', it.deadline ? daysLeft(it.deadline) : null, it.deadline ? h('span', { class: 'dlt' }, fmtDate(it.deadline)) : null),
        deadlinePicker(it.deadline, d => Act.setDeadline(it, d), { allowNone: true })) : null,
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
    if (!state.compose) {
      const fromCat = statusFromCats(state.ctxCats);
      const type = existing ? existing.type : (fromCat && fromCat !== 'done' ? fromCat : pickDefault('antwoord'));
      state.compose = {
        on: existing ? existing.status === 'open' : true, type,
        deadline: existing ? existing.deadline : (defaultDeadline(type)), deadlineTouched: !!existing,
        note: existing ? noteText(existing) : '',
        delegatedTo: existing ? existing.delegatedTo : (ctx.to || []).map(c => c.displayName || c.emailAddress).join(', '),
      };
    }
    const c = state.compose;
    const pickType = k => { c.type = k; if (!c.deadlineTouched) c.deadline = defaultDeadline(k); render(); };
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' },
      h('div', { class: 'check' + (c.on ? ' on' : ''), role: 'checkbox', 'aria-checked': String(c.on), tabindex: 0,
        onclick: () => { c.on = !c.on; render(); }, onkeydown: e => { if (e.key === ' ' || e.key === 'Enter') { e.preventDefault(); c.on = !c.on; render(); } } },
        h('span', { class: 'box' }, c.on ? icon('check', 'sm') : null), 'Opvolgen na verzenden'),
      c.on ? [
        h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Status'), statusChips(c.type, pickType)),
        S(c.type).delegate ? delegatedField(c.delegatedTo, v => { c.delegatedTo = v; }) : null,
        h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Deadline'), deadlinePicker(c.deadline, d => { c.deadline = d; c.deadlineTouched = true; render(); }, { allowNone: true })),
        h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Opmerking (alleen voor jou)'),
          h('textarea', { class: 'ta', placeholder: 'Bijvoorbeeld: offerte nodig vóór vrijdag', value: c.note, oninput: e => { c.note = e.target.value; } })),
        h('div', { class: 'hint' }, 'De opmerking wordt niet meegestuurd. Na verzenden staat deze mail in je overzicht.')] :
        h('div', { class: 'hint' }, 'Deze mail wordt niet opgevolgd.'),
      h('div', { class: 'row' }, h('button', { class: 'b p', type: 'button', onclick: saveCompose }, 'Opslaan')),
      existing && existing.log && existing.log.length ? h('div', { class: 'stack', style: 'gap:8px;margin-top:6px' },
        h('div', { class: 'divider' }), h('div', { class: 'loghead' }, h('b', null, 'Eerder in dit gesprek'), h('span', { class: 'cnt' }, String(existing.log.length))),
        h('div', { class: 'tl' }, existing.log.slice(0, 5).map(e => h('div', { class: 'ev ' + (e.kind === 'note' ? 'note' : 'sys') },
          h('span', { class: 'dot' }, icon(EV_ICON[e.kind] || 'note', 'sm')), h('div', { class: 'when' }, fmtTs(e.ts)), h('div', { class: 'tx' }, e.text))))) : null));
  }
  async function saveCompose() {
    const c = state.compose;
    state.ctx = await readContext();             // onderwerp/ontvangers kunnen intussen gewijzigd zijn
    const ctx = state.ctx;
    let it = findForMail(ctx);
    if (!c.on) {
      if (it) {
        if (!(await ask('Deze mail verdwijnt uit je overzicht, inclusief opmerking en logboek.', { title: 'Niet meer opvolgen?', ok: 'Niet opvolgen', danger: true }))) return;
        Store.remove(it.id);
      }
      await tagCompose(null, null); toast('Opgeslagen'); render(); return;
    }
    const isNew = !it;
    if (isNew) { it = newItem(ctx, c.type); addLog(it, 'sent', `Gemarkeerd bij schrijven: ${S(c.type).label}`); }
    else {
      it.subject = ctx.subject || it.subject;
      if (ctx.to && ctx.to.length) it.contacts = newItem(ctx, c.type).contacts;
      if (it.status === 'afgerond') { it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend bij nieuwe mail'); }
      if (it.type !== c.type) { addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(c.type).label}`); it.type = c.type; }
    }
    if ((it.deadline || null) !== (c.deadline || null) || (isNew && c.deadline)) {
      addLog(it, 'deadline', c.deadline ? `Deadline: ${fmtDate(c.deadline)}` : 'Geen deadline'); it.deadline = c.deadline || null;
    }
    if (S(c.type).delegate && (c.delegatedTo || '').trim() !== (it.delegatedTo || '')) { it.delegatedTo = (c.delegatedTo || '').trim(); if (it.delegatedTo) addLog(it, 'delegate', `Gedelegeerd aan ${it.delegatedTo}`); }
    if (c.note.trim() !== noteText(it)) {
      if (it.note && it.note.text) { it.log.push(Object.assign({}, it.note, { kind: 'note' })); sortLog(it); }
      it.note = c.note.trim() ? { id: uid(), ts: new Date().toISOString(), text: c.note.trim() } : null;
    }
    if (!Store.put(it)) return;
    const msg = `${S(it.type).label}${it.deadline ? ' — deadline ' + fmtDate(it.deadline) : ''}. Na verzenden staat deze mail in je overzicht.`;
    await tagCompose(it, msg);
    toast('Opgeslagen'); render();
  }
  /* Koppel het concept aan het item (eigen eigenschap), zet categorie en melding. */
  async function tagCompose(it, message) {
    const item = mb().item;
    try {
      const { props } = await readCustomKey(item);
      if (props) { if (it) props.set(PROP_KEY, it.id); else props.remove(PROP_KEY); await pa(cb => props.saveAsync(cb)); }
    } catch (e) { console.warn('eigenschap', e); }
    await applyCat(it);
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
    if (!ctx) return h('div', { class: 'empty' }, h('div', { class: 'big' }, '✉️'), 'Selecteer een mail om een status, opmerking of deadline toe te voegen.');
    const it = findForMail(ctx);
    if (it) {
      const justReplied = S(it.type).waits && it.status === 'open' && it.replyItemId === ctx.itemId;
      const banner = justReplied ? h('div', { class: 'bar ok' }, icon('check', 'lg'), h('div', null, h('b', null, 'Dit is het antwoord waarop je wachtte'),
        `${S(it.type).label} sinds ${fmtTs(it.mailDate)}${it.deadline ? ' · deadline ' + fmtDate(it.deadline) : ''}. Klaar? Klik op Afgerond.`)) : null;
      return h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(it, { banner, showSubject: false })));
    }
    /* Nog niet gemarkeerd: één formulier met status, opmerking en deadline */
    if (!state.form) {
      const fromCat = statusFromCats(state.ctxCats);
      const type = fromCat && fromCat !== 'done' ? fromCat : pickDefault('opmerking');
      state.form = { type, fromCat: fromCat && fromCat !== 'done' ? fromCat : null, note: '', deadline: defaultDeadline(type), deadlineTouched: false, delegatedTo: '' };
    }
    const f = state.form;
    const pickType = k => { f.type = k; if (!f.deadlineTouched) f.deadline = defaultDeadline(k); render(); };
    const save = () => {
      const n = newItem(ctx, f.type);
      addLog(n, 'created', `Gemarkeerd als ${S(f.type).label}` + (ctx.isSent ? ' (vanuit Verzonden items)' : ''));
      if (f.deadline) { n.deadline = f.deadline; addLog(n, 'deadline', `Deadline: ${fmtDate(f.deadline)}`); }
      if (S(f.type).delegate && f.delegatedTo.trim()) { n.delegatedTo = f.delegatedTo.trim(); addLog(n, 'delegate', `Gedelegeerd aan ${n.delegatedTo}`); }
      if (f.note.trim()) n.note = { id: uid(), ts: new Date().toISOString(), text: f.note.trim() };
      if (Store.put(n)) { state.form = null; applyCat(n); toast('In je overzicht gezet'); render(); }
    };
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' },
      h('div', { class: 'hint' }, h('b', { class: 'muted' }, 'Nog niet in je overzicht. '),
        f.fromCat ? `Deze mail heeft al de categorie "${S(f.fromCat).cat}".` : 'Kies een status en klik op Opslaan.'),
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Status'), statusChips(f.type, pickType)),
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Opmerking'),
        h('textarea', { class: 'ta', placeholder: 'Schrijf een opmerking…', value: f.note, oninput: e => { f.note = e.target.value; },
          onkeydown: e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); save(); } } })),
      S(f.type).delegate ? delegatedField(f.delegatedTo, v => { f.delegatedTo = v; }) : null,
      h('div', { class: 'field' }, h('span', { class: 'lbl' }, 'Deadline'), deadlinePicker(f.deadline, d => { f.deadline = d; f.deadlineTouched = true; render(); }, { allowNone: true })),
      h('div', { class: 'row' }, h('button', { class: 'b p', type: 'button', onclick: save }, 'Opslaan'))));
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
    if (state.statusFilter && it.type !== state.statusFilter) return false;
    if (f === 'afgerond') return it.status === 'afgerond';
    if (it.status === 'afgerond') return false;
    if (f === 'telaat') return bucket(it) === 'telaat';
    return true;
  }
  function matchSearch(it, q) {
    if (!q) return true; q = q.toLowerCase();
    return [it.subject, contactText(it), it.delegatedTo, noteText(it), ...(it.log || []).map(e => e.text)].some(s => (s || '').toLowerCase().includes(q));
  }
  function backupDue() {
    if (!Store.items().length) return false;
    const lb = Store.data.lastBackup; if (!lb) return true;
    return (Date.now() - new Date(lb).getTime()) / 86400000 > BACKUP_REMIND_DAYS;
  }

  function overviewList() {
    const all = Store.items();
    const tabs = [['open', 'Open'], ['telaat', 'Te laat'], ['afgerond', 'Afgerond']];
    const counts = Object.fromEntries(tabs.map(([k]) => [k, all.filter(i => matchFilter(i, k)).length]));
    const shown = sortItems(all.filter(i => matchFilter(i, state.filter) && matchSearch(i, state.search)));
    const groups = BUCKETS.map(([k, label]) => [k, label, shown.filter(i => bucket(i) === k)]).filter(g => g[2].length);
    const searchInput = h('input', { type: 'search', placeholder: 'Zoeken', value: state.search, 'aria-label': 'Zoeken',
      oninput: e => { state.search = e.target.value; const pos = e.target.selectionStart; render(); const el = document.querySelector('.search input'); if (el) { el.focus(); el.setSelectionRange(pos, pos); } } });
    const stSel = dropdown({ label: 'Filter op status', value: state.statusFilter || '', onChange: v => { state.statusFilter = v; render(); },
      options: [{ value: '', label: 'Alle statussen' }, ...Object.values(STATUS).filter(st => !st.hidden || Store.items().some(i => i.type === st.key)).map(st => ({ value: st.key, label: st.label, hex: statusHex(st.key) }))] });
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('div', { class: 'ovtools' },
        h('div', { class: 'filters', role: 'tablist' }, tabs.map(([k, l]) => h('button', {
          class: 'filter' + (state.filter === k ? ' on' : '') + (k === 'telaat' && counts[k] ? ' late' : ''), role: 'tab', type: 'button',
          onclick: () => { state.filter = k; render(); } }, l, h('span', { class: 'n' }, String(counts[k])))),
          h('span', { style: 'flex:1' }),
          !state.wide && MODE !== 'dialog' ? h('button', { class: 'iconbtn', title: 'Groot venster', 'aria-label': 'Open in groot venster', type: 'button', onclick: openDialog }, icon('expand')) : null,
          MODE !== 'dialog' ? h('button', { class: 'iconbtn', title: 'Statussen beheren', 'aria-label': 'Statussen beheren', type: 'button', onclick: () => { state.view = 'statuses'; render(); } }, icon('gear')) : null,
          MODE !== 'dialog' ? h('button', { class: 'iconbtn', title: 'Back-up en herstel', 'aria-label': 'Back-up en herstel', type: 'button', onclick: () => { state.view = 'backup'; render(); } }, icon('shield')) : null),
        h('div', { class: 'row', style: 'flex-wrap:nowrap' }, h('label', { class: 'search' }, icon('search'), searchInput), stSel)),
      h('div', { class: 'scroll' },
        groups.length ? groups.map(([k, label, list]) => [
          h('div', { class: 'grp' + (k === 'telaat' ? ' late' : '') }, label, h('span', { class: 'n' }, String(list.length))),
          list.map(it => listRow(it))])
        : h('div', { class: 'empty' },
            all.length ? 'Niets gevonden.' :
            ['Je overzicht is nog leeg.', h('br'), 'Open een mail, kies een status en klik op Opslaan.'])),
      backupDue() && MODE !== 'dialog' ? h('div', { class: 'foot' },
        Store.data.lastBackup ? `Laatste back-up: ${fmtTs(Store.data.lastBackup)}` : 'Nog geen back-up gemaakt',
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.view = 'backup'; render(); } }, 'Back-up maken')) : null);
  }
  function listRow(it) {
    const sel = state.selectedId === it.id && state.wide;
    const extra = [S(it.type).label, `${it.direction === 'verstuurd' ? 'aan' : 'van'} ${contactText(it)}`];
    if (it.delegatedTo) extra.push(`→ ${it.delegatedTo}`);
    if (it.replyReceived && S(it.type).waits && it.status === 'open') extra.push('antwoord ontvangen');
    return h('div', { class: 'it' + (sel ? ' sel' : ''), role: 'button', tabindex: 0,
      onclick: () => { state.selectedId = it.id; state.view = 'detail'; state.editingNote = null; render(); },
      onkeydown: e => { if (e.key === 'Enter') e.currentTarget.click(); } },
      h('span', { class: 'bar4', style: `background:${statusHex(itemKey(it))}`, title: itemLabel(it) }),
      h('div', { class: 'mid' },
        h('div', { class: 's' }, it.subject),
        h('div', { class: 'c' }, extra.join(' · ')),
        noteText(it) ? h('div', { class: 'ln' }, noteText(it)) : null),
      h('div', { class: 'right' }, it.status === 'afgerond' ? h('span', { class: 'meta' }, fmtTs(it.doneAt || it.updated).split(' · ')[0])
        : it.deadline ? [daysLeft(it.deadline), h('div', { class: 'dlt' }, fmtDate(it.deadline))] : null));
  }
  function overviewView() {
    if (state.view === 'backup') return backupView();
    if (state.view === 'statuses') return statusesView();
    const sel = state.selectedId && Store.get(state.selectedId);
    if (state.wide) {
      return h('div', { class: 'split' },
        h('div', { class: 'listcol' }, overviewList()),
        h('div', { class: 'detcol' }, sel ? h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(sel, { showOpen: true })))
          : h('div', { class: 'empty' }, 'Kies links een mail.')));
    }
    if (state.view === 'detail' && sel) {
      return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
        h('button', { class: 'back', type: 'button', onclick: () => { state.view = 'list'; render(); } }, icon('back'), 'Overzicht'),
        h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(sel, { showOpen: true }))));
    }
    return overviewList();
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Back-up en herstel                                        */
  /* ------------------------------------------------------------------ */
  /* ------------------------------------------------------------------ */
  /* Weergave: Statussen beheren                                         */
  /* ------------------------------------------------------------------ */
  const PALETTE = [0, 1, 3, 4, 5, 7, 8, 9, 10, 12];
  function saveStatuses(msg) { rebuildStatus(); if (Store.save() && msg) toast(msg); render(); }
  function statusRow(st, idx, list) {
    const known = Object.keys(lsGet(COLOR_KEY, {}));
    const exists = known.includes(st.cat);
    const used = Store.items().filter(i => (st.key === 'done' ? i.status === 'afgerond' : i.type === st.key)).length;
    const setCat = name => {
      name = (name || '').trim(); if (!name || name === st.cat) return;
      const cur = lsGet(COLOR_KEY, {})[st.cat];                          // neem je huidige kleur mee naar de nieuwe categorie
      if (cur && /\d+/.test(cur) && !known.includes(name)) st.color = 'Preset' + cur.match(/\d+/)[0];
      st.oldCats = [...new Set([...(st.oldCats || []), st.cat])].filter(c => c !== name);
      st.cat = name;
    };
    const nameInp = h('input', { class: 'inp', value: st.label, 'aria-label': 'Naam', onchange: e => {
      const v = e.target.value.trim(); if (!v) { e.target.value = st.label; return; }
      if (!known.includes(st.cat) || st.cat === st.label) setCat(v);   // nieuwe/meelopende categorie loopt mee met de naam
      st.label = v; saveStatuses('Opgeslagen — geldt voor alle mails met deze status');
    } });
    const catOpts = [...new Set([...known, st.cat])].sort((a, b) => a.localeCompare(b));
    const colorMap = lsGet(COLOR_KEY, {});
    const catSel = dropdown({ label: 'Outlook-categorie', value: st.cat, cls: 'wide', onChange: v => {
        if (v === '__new__') setCat(st.label); else setCat(v);
        saveStatuses('Categorie gewijzigd. Mails krijgen de nieuwe categorie zodra je ze opent met het paneel.');
      }, options: [...catOpts.map(c => ({ value: c, label: c, hint: known.includes(c) ? null : 'wordt aangemaakt', hex: known.includes(c) ? catHex(c) : PRESET_HEX[parseInt(String(st.color).replace(/\D/g, ''), 10) || 12] })),
        ...(!known.includes(st.label) && st.cat !== st.label ? [{ value: '__new__', label: `Nieuwe categorie "${st.label}"` }] : [])] });
    void colorMap;
    const daysSel = dropdown({ label: 'Standaard deadline', value: st.days || 0, onChange: v => { st.days = v; saveStatuses('Opgeslagen — geldt voor nieuwe markeringen'); },
      options: [0, 1, 2, 3, 5, 10].map(n => ({ value: n, label: n ? `${n} werkdag${n === 1 ? '' : 'en'}` : 'Geen deadline' })) });
    const move = d => { const j = idx + d; if (j < 0 || j >= list.length || list[j].key === 'done') return; [list[idx], list[j]] = [list[j], list[idx]]; saveStatuses(); };
    const open = state.editStatus === st.key;
    const summary = [st.cat !== st.label ? `categorie ${st.cat}` : null, st.key !== 'done' ? (st.days ? `${st.days} werkdag${st.days === 1 ? '' : 'en'}` : 'geen deadline') : null,
      st.hidden ? 'verborgen' : null, used ? `${used} mail${used === 1 ? '' : 's'}` : null].filter(Boolean).join(' · ');
    if (!open) return h('div', { class: 'strow compact' + (st.hidden ? ' hid' : '') },
      h('div', { class: 'row', style: 'flex-wrap:nowrap' }, swatch(statusHex(st.key)),
        h('div', { style: 'flex:1;min-width:0' }, h('div', { class: 'stname' }, st.label), h('div', { class: 'meta' }, summary)),
        st.key !== 'done' ? [
          h('button', { class: 'iconbtn', type: 'button', title: 'Omhoog', 'aria-label': 'Omhoog', disabled: idx === 0, onclick: () => move(-1) }, icon('up')),
          h('button', { class: 'iconbtn', type: 'button', title: 'Omlaag', 'aria-label': 'Omlaag', onclick: () => move(1) }, icon('down'))] : null,
        h('button', { class: 'iconbtn', type: 'button', title: 'Bewerken', 'aria-label': 'Bewerken', onclick: () => { state.editStatus = st.key; render(); } }, icon('pen'))));
    return h('div', { class: 'strow' + (st.hidden ? ' hid' : '') },
      h('div', { class: 'row', style: 'flex-wrap:nowrap' },
        swatch(statusHex(st.key)), nameInp,
        st.key !== 'done' ? [
          h('button', { class: 'iconbtn', type: 'button', title: st.hidden ? 'Weer tonen' : 'Verbergen', 'aria-label': st.hidden ? 'Weer tonen' : 'Verbergen',
            onclick: () => { st.hidden = !st.hidden; saveStatuses(st.hidden ? 'Verborgen — bestaande mails houden deze status' : 'Weer zichtbaar'); } }, icon(st.hidden ? 'eyeoff' : 'eye')),
          h('button', { class: 'iconbtn', type: 'button', title: used ? `In gebruik bij ${used} mail(s); verberg hem in plaats van verwijderen` : 'Verwijderen', 'aria-label': 'Verwijderen', disabled: !!used,
            onclick: async () => { if (!(await ask(`Status "${st.label}" verwijderen?`, { ok: 'Verwijderen', danger: true }))) return; list.splice(idx, 1); state.editStatus = null; saveStatuses('Verwijderd'); } }, icon('trash'))] : null),
      h('div', { class: 'stset' },
        h('label', null, h('span', { class: 'lbl' }, 'Outlook-categorie'), catSel),
        st.key !== 'done' ? h('label', null, h('span', { class: 'lbl' }, 'Standaard deadline'), daysSel) : null,
        !exists ? h('div', { class: 'pal', role: 'radiogroup', 'aria-label': 'Kleur' }, PALETTE.map(n => h('button', { type: 'button', class: 'pc' + (st.color === 'Preset' + n ? ' on' : ''), style: `background:${PRESET_HEX[n]}`, title: 'Kleur',
          onclick: () => { st.color = 'Preset' + n; saveStatuses(); } }))) : null),
      st.key !== 'done' ? h('div', { class: 'row', style: 'gap:16px' },
        h('label', { class: 'cb' }, h('input', { type: 'checkbox', checked: !!st.waits, onchange: e => { st.waits = e.target.checked; saveStatuses(); } }), 'Wacht op reactie (antwoord herkennen)'),
        h('label', { class: 'cb' }, h('input', { type: 'checkbox', checked: !!st.delegate, onchange: e => { st.delegate = e.target.checked; saveStatuses(); } }), 'Veld "aan wie"')) : null,
      h('div', { class: 'row', style: 'justify-content:space-between' },
        h('span', { class: 'meta' }, used ? `${used} mail${used === 1 ? '' : 's'} met deze status` : 'Nog niet in gebruik', exists ? '' : ' · categorie wordt aangemaakt bij eerste gebruik'),
        h('button', { class: 'b sm', type: 'button', onclick: () => { state.editStatus = null; render(); } }, 'Klaar')));
  }
  function statusesView() {
    const list = Store.data.statuses;
    const doneIdx = list.findIndex(x => x.key === 'done');
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('button', { class: 'back', type: 'button', onclick: () => { state.view = 'list'; state.editStatus = null; render(); } }, icon('back'), 'Terug naar overzicht'),
      h('div', { class: 'scroll' }, h('div', { class: 'pad stack', style: (state.wide ? 'max-width:760px;' : '') + 'gap:8px' },
        h('h3', { style: 'margin:0;font-size:15px' }, 'Statussen beheren'),
        h('div', { class: 'hint' }, 'Een nieuwe naam of categorie geldt meteen voor alle mails met die status. De categorie op de mail zelf wordt bijgewerkt zodra je de mail opent met het paneel.'),
        list.map((st, i) => st.key === 'done' ? null : statusRow(st, i, list)),
        h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => {
          const used = new Set(list.map(x => x.color));
          const color = 'Preset' + (PALETTE.find(n => !used.has('Preset' + n)) ?? 12);
          list.splice(doneIdx < 0 ? list.length : doneIdx, 0, { key: 'st_' + uid(), label: 'Nieuwe status', cat: 'Nieuwe status', color, days: 3 });
          state.editStatus = list[doneIdx < 0 ? list.length - 1 : doneIdx].key;
          saveStatuses('Status toegevoegd — geef hem een naam');
          setTimeout(() => { const el = document.querySelector('.strow:not(.compact) input.inp'); if (el) { el.focus(); el.select(); } }, 0);
        } }, '+ Status toevoegen')),
        h('div', { class: 'divider' }),
        h('div', { class: 'hint' }, 'Afgerond (vast, kan niet verborgen of verwijderd worden):'),
        doneIdx >= 0 ? statusRow(list[doneIdx], doneIdx, list) : null)));
  }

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
          h('div', { class: 'hint' }, 'Elke dag bewaart de add-in automatisch een kopie (laatste 7 dagen), en vlak voor elk herstel of elke update. Hiermee draai je een vergissing terug. Let op: deze kopieën staan op deze pc; maak voor een nieuwe pc een back-up hierboven.'),
          snaps.length ? snaps.map(s => { const ss = Backup.summary(s.data); return h('div', { class: 'snap' },
            h('div', { class: 'm' }, `${fmtTs(s.ts)} — ${s.reason}`, h('small', null, `${ss.items} mails · ${ss.notes} opmerkingen`)),
            h('button', { class: 'b sm', type: 'button', onclick: () => { state.restore = { data: migrate(clone(s.data)), source: `momentopname van ${fmtTs(s.ts)}`, summary: ss }; render(); } }, 'Terugzetten…')); })
            : h('div', { class: 'meta' }, 'Nog geen momentopnamen. De eerste wordt morgen gemaakt.')),
        h('div', { class: 'card' },
          h('h3', null, 'Exporteren naar Excel'),
          h('div', { class: 'hint' }, 'Een overzicht van al je mails, opmerkingen en logboeken om te lezen, filteren of bewaren. Een Excel-bestand kun je niet gebruiken om te herstellen; gebruik daarvoor de back-up.'),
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
        h('button', { class: 'b p', type: 'button', onclick: async () => { if (await ask('Je huidige gegevens worden vervangen door deze back-up. Er wordt eerst automatisch een momentopname gemaakt.', { title: 'Back-up terugzetten', ok: 'Vervangen' })) { if (Backup.replace(r.data)) { state.restore = null; toast('Hersteld'); state.view = 'list'; render(); } } } }, 'Vervangen'),
        h('button', { class: 'b', type: 'button', onclick: () => { if (Backup.merge(r.data)) { state.restore = null; toast('Samengevoegd ✓'); state.view = 'list'; render(); } } }, 'Samenvoegen'),
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.restore = null; render(); } }, 'Annuleren'))];
  }

  /* ------------------------------------------------------------------ */
  /* Hoofdweergave                                                       */
  /* ------------------------------------------------------------------ */
  /* Wisselen van scherm: oude inhoud fade uit, nieuwe fade in (View Transitions, anders CSS) */
  let lastKey = null;
  const screenKey = () => [state.tab, state.view, state.selectedId, state.filter, state.statusFilter, state.editStatus, state.ctx && state.ctx.itemId, !!state.restore, state.onlyNotes, document.documentElement.dataset.theme].join('|');
  function transition(fn) {
    if (reducedMotion() || !document.startViewTransition || document.hidden) { fn(); return; }
    try { document.startViewTransition(fn); } catch (e) { fn(); }
  }
  function render() {
    closePop();
    const key = screenKey(); const changed = lastKey !== null && key !== lastKey; lastKey = key;
    if (changed) transition(renderNow); else renderNow();
  }
  function renderNow() {
    const app = document.getElementById('app');
    const scrollEl = app.querySelector('.scroll'); const scrollTop = scrollEl ? scrollEl.scrollTop : 0;
    app.innerHTML = '';
    let nav, body;
    if (MODE === 'compose') {
      nav = h('div', { class: 'topnav' }, h('span', { class: 'title' }, 'Opvolgen'));
      body = composeView();
    } else if (MODE === 'dialog') {
      nav = h('div', { class: 'topnav' }, h('span', { class: 'title' }, 'Mijn opvolging — overzicht'));
      body = overviewView();
    } else {
      const tab = (k, l) => h('button', { class: 'tab' + (state.tab === k ? ' on' : ''), type: 'button', role: 'tab', onclick: () => {
        state.tab = k; state.editingNote = null; if (k === 'overzicht') state.view = 'list';
        try { localStorage.setItem(TAB_KEY, k); } catch (e) { /* */ } render(); } }, l);
      nav = h('div', { class: 'topnav', role: 'tablist' }, tab('mail', 'Deze mail'), tab('overzicht', 'Overzicht'));
      body = state.tab === 'mail' ? mailView() : overviewView();
    }
    const pref = lsGet(THEME_KEY, 'auto');
    const TL = { auto: 'automatisch (volgt Outlook)', light: 'licht', dark: 'donker' };
    nav.append(...[h('span', { style: 'flex:1' }),
      MODE !== 'dialog' ? h('button', { class: 'iconbtn', type: 'button', title: `Thema: ${TL[pref]} — klik om te wisselen`, 'aria-label': 'Thema wisselen',
        onclick: () => { const next = { auto: 'dark', dark: 'light', light: 'auto' }[pref]; transition(() => { lsSet(THEME_KEY, next); applyTheme(); lastKey = screenKey(); renderNow(); }); toast('Thema: ' + TL[next]); } },
        icon(pref === 'auto' ? 'contrast' : pref === 'dark' ? 'moon' : 'sun')) : null,
      h('span', { class: 'ver', title: 'Versie' }, 'v' + VERSION)].filter(Boolean));
    app.append(nav, body);
    const ns = app.querySelector('.scroll'); if (ns && scrollTop) ns.scrollTop = scrollTop;
  }

  async function refreshContext(ev) {
    if (ev && MODE === 'read' && state.tab !== 'mail') { state.tab = 'mail'; state.view = 'list'; }
    try { state.ctx = await readContext(); } catch (e) { console.error(e); state.ctx = null; }
    state.compose = null; state.form = null; state.editingNote = null;
    try { await processMail(); } catch (e) { console.error(e); }
    render();
  }

  function start() {
    applyTheme();
    Store.load(); Store.dailySnapshot();
    window.addEventListener('storage', e => { if (e.key === STORE_KEY) { Store.load(); render(); } });
    if (window.matchMedia) { const mq = window.matchMedia('(prefers-color-scheme: dark)'); if (mq.addEventListener) mq.addEventListener('change', () => applyTheme()); }
    const m = mb();
    if (MODE !== 'dialog' && m) {
      try { if (Office.EventType.OfficeThemeChanged) m.addHandlerAsync(Office.EventType.OfficeThemeChanged, e => applyTheme(e && e.officeTheme)); } catch (e) { /* niet ondersteund */ }
      if (m.addHandlerAsync && Office.EventType.ItemChanged && MODE === 'read') m.addHandlerAsync(Office.EventType.ItemChanged, refreshContext);
      loadCategoryColors().then(() => render()).catch(() => {});
      refreshContext();
    } else if (MODE === 'dialog') startDialog();
    else render();
  }
  /* Groot venster: vraag de gegevens op bij het paneel. */
  function startDialog() {
    let got = false;
    Store.data = Store.empty();
    const app = document.getElementById('app');
    app.innerHTML = ''; app.append(h('div', { class: 'empty' }, 'Gegevens ophalen uit het paneel…'));
    const onMsg = msg => {
      if (msg.type === 'data' && msg.data) { got = true; Store.data = migrate(msg.data); rebuildStatus(); render(); }
    };
    try {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, a => receiveChunked(a.message, onMsg), () => {
        Office.context.ui.messageParent(JSON.stringify({ type: 'hello' }));
      });
    } catch (e) { console.warn(e); }
    setTimeout(() => {
      if (got) return;
      app.innerHTML = '';
      app.append(h('div', { class: 'empty' }, h('div', { class: 'big' }, '⚠️'), 'Het grote venster kon je gegevens niet ophalen.', h('br'), 'Sluit dit venster en gebruik het overzicht in het paneel.'));
    }, 5000);
  }

  window.MijnOpvolging = { Store, Backup, state, render, _test: { isoWeek, normSubj, addWorkdays, deadlineInfo, bucket, migrate, statusFromCats } };

  if (window.Office && Office.onReady) Office.onReady(start);
  else document.addEventListener('DOMContentLoaded', start);
})();
