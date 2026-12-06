/* Nagebootste Office.js voor het testen van de add-in buiten Outlook.
 * Configuratie via window.__MOCK = { me, item, props } (zie test/run.js). */
(function () {
  const M = window.__MOCK || {};
  /* De meeste tests bewaren afgeronde mails; de test voor "afgerond = uit de add-in" zet purge: true */
  try { if (M.purge !== true && localStorage.getItem('mijnOpvolging.keepDone') == null) localStorage.setItem('mijnOpvolging.keepDone', 'true'); } catch (e) { /* */ }
  const log = (window.__CALLS = []);
  const ok = (cb, value) => setTimeout(() => cb && cb({ status: 'succeeded', value }), 0);
  const store = () => JSON.parse(localStorage.getItem('__mockProps') || '{}');
  const saveStore = s => localStorage.setItem('__mockProps', JSON.stringify(s));
  const master = JSON.parse(localStorage.getItem('__mockMaster') || 'null') || (M.master || []);

  function makeItem(def) {
    if (!def) return null;
    const cats = def.categories || [];
    const propKey = def.itemId || 'draft';
    const item = {
      itemId: def.itemId, conversationId: def.conversationId || null, subject: def.subject,
      from: def.from, sender: def.from, to: def.to || [], cc: def.cc || [], dateTimeCreated: def.date ? new Date(def.date) : new Date(),
      body: { getAsync: (type, cb) => ok(cb, def.body || `<p>Inhoud van ${def.itemId}</p>`) },
      attachments: def.attachments || [],
      getAttachmentContentAsync: (id, cb) => { log.push(['att', id]); ok(cb, { format: 'base64', content: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==' }); },
      categories: {
        getAsync: cb => ok(cb, cats.map(n => ({ displayName: n, color: 'preset0' }))),
        addAsync: (names, cb) => { names.forEach(n => cats.includes(n) || cats.push(n)); log.push(['cat+', names]); ok(cb); },
        removeAsync: (names, cb) => { names.forEach(n => { const i = cats.indexOf(n); if (i >= 0) cats.splice(i, 1); }); log.push(['cat-', names]); ok(cb); },
      },
      loadCustomPropertiesAsync: cb => {
        const all = store(); const mine = all[propKey] || {};
        ok(cb, {
          get: k => mine[k], set: (k, v) => { mine[k] = v; }, remove: k => { delete mine[k]; },
          saveAsync: c => { all[propKey] = mine; saveStore(all); log.push(['props', propKey, Object.assign({}, mine)]); ok(c); },
        });
      },
    };
    item._cats = cats;
    if (def.arrival) item.getAllInternetHeadersAsync = cb => ok(cb, 'Received: from mx.voorbeeld.nl by mbx.voorbeeld.nl; ' + new Date(def.arrival).toUTCString() + '\r\nReceived: from andere.nl by mx.voorbeeld.nl; ' + new Date(new Date(def.arrival).getTime() - 5000).toUTCString() + '\r\nDate: ' + new Date(new Date(def.arrival).getTime() - 9000).toUTCString() + '\r\nSubject: ' + (def.subject || ''));
    item.notificationMessages = {
      replaceAsync: (k, v, cb) => { log.push(['notify', k, v.message]); window.__NOTICE = v.message; ok(cb); },
      removeAsync: (k, cb) => { log.push(['notify-', k]); window.__NOTICE = null; ok(cb); },
    };
    if (def.compose) {
      if (!def.keepProps) { const all = store(); delete all.draft; saveStore(all); }  /* een nieuw concept heeft geen eigen eigenschappen */
      item.itemId = undefined;
      item.subject = { getAsync: cb => ok(cb, def.subject) };
      item.to = { getAsync: cb => ok(cb, def.to || []) };
      item.saveAsync = cb => { log.push(['save']); ok(cb, 'draft-id'); };
    }
    return item;
  }

  const handlers = {};
  window.Office = {
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    CoercionType: { Html: 'html', Text: 'text' },
    EventType: { SelectedItemsChanged: 'selectedItemsChanged', DialogParentMessageReceived: 'dialogParentMessageReceived', ItemChanged: 'olkItemSelectedChanged', OfficeThemeChanged: 'officeThemeChanged', DialogMessageReceived: 'dialogMessageReceived', DialogEventReceived: 'dialogEventReceived' },
    MailboxEnums: {
      CategoryColor: Object.fromEntries(Array.from({ length: 25 }, (_, i) => ['Preset' + i, 'preset' + i])),
      ItemNotificationMessageType: { InformationalMessage: 'informationalMessage' },
    },
    onReady(cb) { setTimeout(() => cb({ host: 'Outlook', platform: 'OfficeOnline' }), 0); return Promise.resolve(); },
    context: {
      officeTheme: M.theme === 'dark' ? { bodyBackgroundColor: '#292929' } : { bodyBackgroundColor: '#ffffff' },
      requirements: { isSetSupported: () => true },
      /* Instellingen in de mailbox: reizen mee naar Outlook op het web en andere pc's */
      roamingSettings: (() => {
        const rs = JSON.parse(localStorage.getItem('__mockRoam') || 'null') || Object.assign({}, M.roaming || {});
        return { get: k => rs[k], set: (k, v) => { rs[k] = v; }, remove: k => { delete rs[k]; },
          saveAsync: cb => { localStorage.setItem('__mockRoam', JSON.stringify(rs)); window.__ROAM = Object.assign({}, rs); log.push(['roam', Object.keys(rs)]); ok(cb); } };
      })(),
      ui: {
        displayDialogAsync: (url, opts, cb) => { log.push(['dialog', url]); window.__DIALOG = url; ok(cb, { addEventHandler(type, fn) { (window.__DLG_HANDLERS = window.__DLG_HANDLERS || {})[type] = fn; }, messageChild: m => { (window.__CHILD = window.__CHILD || []).push(m); } }); },
        /* Groot venster: net als in de nieuwe Outlook heeft het geen toegang tot de opslag van het paneel.
           Deze nabootsing speelt "paneel": antwoordt op hello met de gegevens en bewaart wat terugkomt. */
        messageParent: msg => {
          log.push(['messageParent', msg]);
          const m = JSON.parse(msg);
          const deliver = obj => { const fn = handlers['dialogParentMessageReceived']; if (fn) setTimeout(() => fn({ message: JSON.stringify(obj) }), 0); };
          if (m.type === 'body') { const def = (window.__MAILS || {})[m.itemId]; deliver({ type: 'body', itemId: m.itemId, body: { html: def && def.body ? def.body : `<p>Inhoud van ${m.itemId}</p>`, from: def && def.from ? def.from.displayName : 'Jan de Vries', date: new Date().toISOString(), subject: '' } }); }
          if (m.type === 'hello') { const t = JSON.stringify({ type: 'data', data: JSON.parse(window.__PANEL_DATA || '{"items":{}}'), colors: window.__PANEL_COLORS || undefined }); const n = Math.ceil(t.length / 5000);
            for (let i = 0; i < n; i++) deliver({ type: 'chunk', id: 'p' + Date.now(), i, n, part: t.slice(i * 5000, (i + 1) * 5000) }); }
          if (m.type === 'chunk') { const b = (window.__BUF = window.__BUF || {}); (b[m.id] = b[m.id] || [])[m.i] = m.part;
            if (b[m.id].filter(x => x != null).length === m.n) { const full = JSON.parse(b[m.id].join('')); if (full.type === 'data') window.__PANEL_DATA = JSON.stringify(full.data); } }
        },
        addHandlerAsync: (type, fn, cb) => { handlers[type] = fn; ok(cb); },
      },
      mailbox: {
        userProfile: { emailAddress: M.me || 'test.gebruiker@voorbeeld.nl', displayName: 'Test Gebruiker' },
        item: makeItem(M.item),
        masterCategories: {
          getAsync: cb => ok(cb, master),
          addAsync: (list, cb) => { if (list.some(c => master.some(m => m.displayName === c.displayName))) { setTimeout(() => cb({ status: 'failed', error: { message: 'bestaat al' } }), 0); return; }
            master.push(...list); localStorage.setItem('__mockMaster', JSON.stringify(master)); log.push(['master+', list.map(c => c.displayName)]); ok(cb); },
          removeAsync: (names, cb) => { for (const n of names) { const i = master.findIndex(m => m.displayName === n); if (i >= 0) master.splice(i, 1); } localStorage.setItem('__mockMaster', JSON.stringify(master)); log.push(['master-', names]); ok(cb); },
        },
        getSelectedItemsAsync: cb => ok(cb, (window.__SELECTED || []).map(d => ({ itemId: d.itemId, subject: d.subject, conversationId: d.conversationId || null, itemType: 'Message', itemMode: 'Read' }))),
        loadItemByIdAsync: (id, cb) => {
          if (window.__LOAD_FAIL) { setTimeout(() => cb({ status: 'failed', error: { message: 'niet ondersteund' } }), 0); return; }
          const def = (window.__SELECTED || []).find(d => d.itemId === id) || (window.__MAILS || {})[id] || { itemId: id, subject: 'Mail ' + id, from: { displayName: 'Afzender', emailAddress: 'x@y.nl' } }; if (!def) { setTimeout(() => cb({ status: 'failed', error: { message: 'niet gevonden' } }), 0); return; }
          log.push(['load', id]); const it = makeItem(def); it.unloadAsync = c => { log.push(['unload', id]); ok(c); }; (window.__LOADED = window.__LOADED || {})[id] = it._cats; ok(cb, it);
        },
        displayMessageForm: id => { log.push(['open', id]); window.__OPENED = id; },
        addHandlerAsync: (type, fn, cb) => { handlers[type] = fn; ok(cb); },
      },
    },
  };
  /* Test-hulp: Outlook-thema wisselen */
  window.__fire = (type, arg) => { const fn = handlers[type]; if (fn) fn(arg); };
  /* Test-hulp: categorie aanmaken zoals de gebruiker dat in Outlook doet */
  window.__addMasterCat = (displayName, color) => { master.push({ displayName, color: color || 'preset7' }); };
  /* Test-hulp: meerdere mails selecteren */
  window.__selectMany = defs => {
    window.__SELECTED = defs; Office.context.mailbox.item = defs.length === 1 ? makeItem(defs[0]) : null;
    const fn = handlers['selectedItemsChanged']; if (fn) fn({ type: 'selectedItemsChanged' });
  };
  /* Test-hulp: selecteer een andere mail in het "leesvenster". */
  window.__selectItem = def => {
    Office.context.mailbox.item = makeItem(def);
    const fn = handlers['olkItemSelectedChanged']; if (fn) fn({ type: 'olkItemSelectedChanged' });
  };
})();
