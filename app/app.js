(function () {
  'use strict';
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => [...el.querySelectorAll(s)];

  document.body.inert = true; // no taps or typing until the saved work is open

  // ---------- storage: every practical or report is one IndexedDB record ----------
  let db;
  const openDb = () => new Promise((ok, no) => {
    const r = indexedDB.open('practicals', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('p', { keyPath: 'id' });
    r.onsuccess = () => ok(r.result);
    r.onerror = () => no(r.error);
  });
  const store = (mode, fn) => new Promise((ok, no) => {
    const tx = db.transaction('p', mode);
    const r = fn(tx.objectStore('p'));
    tx.oncomplete = () => ok(r.result);
    tx.onerror = tx.onabort = () => no(tx.error);
  });

  let all = [];
  let cur;
  let timer;
  const isReport = (p) => p.kind === 'report';
  const newId = () => (crypto.randomUUID ? crypto.randomUUID() : String(Date.now() + Math.random()));

  // ---------- new practicals and reports ----------
  // They start with the subject, team, headings and text sizes of the one that was open.
  const createPractical = (from = {}) => ({
    id: newId(), kind: 'practical', updated: Date.now(), compact: Docx.isCompact(from), clean: !!from.clean, columns: !!from.columns, beside: isReport(from) || Docx.besideOf(from), below: [...(from.below || [])], subject: from.subject || '', ...Docx.sizesOf({ ...from, kind: 'practical' }), expNo: '', expType: '', title: '', codeLabel: 'Code',
    files: [{ name: '', code: '' }], images: [], theoryImages: [], stripBlank: true, clearWhite: false, lines: 4,
    lineSpace: Docx.lineSpaceOf(from), order: from.order && [...from.order], hidden: [...(from.hidden || [])], extra: (from.extra || []).map((s) => ({ ...section(s.name), id: s.id, below: s.below })), // the same headings, empty
  });

  const LAYOUTS = {
    industry: {
      name: 'Industry Practice Project', reportType: 'Industry Practice Project', numbered: true, newPages: true,
      tagline: 'Line under the title', hint: 'Monitor Progress in Online Courses',
      sections: ['Abstract', 'Introduction', 'Project Description', 'Results and Discussions', 'Conclusion and Future Scope', 'References', 'Annexure (Code)'],
    },
    pbl: {
      name: 'Project Based Learning', reportType: 'Report (Project Based Learning)', numbered: false, newPages: false,
      tagline: 'SDG or line under the title', hint: '(SDG 9: Industry, Innovation and Infrastructure)',
      sections: ['Abstract', 'Introduction', 'Theoretical Background', 'Problem Statement', 'Project Description and Methodology', 'Results and Discussion', 'Future Scope', 'Conclusion', 'References'],
    },
  };
  const section = (name) => ({ name, text: '', images: [], files: [] });
  const ownHeading = (name) => ({ id: newId(), ...section(name) });
  const layoutParts = (layout) => {
    const { reportType, numbered, newPages, sections } = LAYOUTS[layout];
    return { layout, reportType, numbered, newPages, sections: sections.map(section), ...Docx.defaultSizes({ kind: 'report', layout }) };
  };
  function createReport(from = {}) {
    const r = { id: newId(), kind: 'report', updated: Date.now(), compact: Docx.isCompact(from), clean: !!from.clean, columns: !!from.columns, beside: isReport(from) && Docx.besideOf(from), title: '', tagline: '', contents: true, stripBlank: true, clearWhite: false, ...layoutParts(from.layout || 'industry') };
    for (const k of ['className', 'group', 'faculty', 'year']) r[k] = from[k] || '';
    r.members = (from.members || [{ roll: '', name: '' }]).map((m) => ({ ...m }));
    return r;
  }
  const create = (kind, from) => (kind === 'report' ? createReport : createPractical)(from);

  // Changing the format of a report keeps everything already written.
  function changeLayout(next) {
    const was = LAYOUTS[cur.layout], parts = layoutParts(next);
    const wasSizes = Docx.defaultSizes(cur);
    if (cur.reportType && cur.reportType !== was.reportType) delete parts.reportType;
    for (const k of Object.keys(wasSizes)) if (+cur[k] !== wasSizes[k]) delete parts[k];
    const written = cur.sections.filter(Docx.hasContent);
    if (written.length) {
      const same = (a, b) => a.name.trim().toLowerCase() === b.name.toLowerCase();
      parts.sections = [...cur.sections.filter((s) => Docx.hasContent(s) || parts.sections.some((x) => same(s, x)))];
    }
    Object.assign(cur, parts);
  }

  // ---------- saving ----------
  const status = (t) => { $('#status').textContent = t; };
  let told = ''; // what the last change did, shown in place of "Saved"

  async function save() {
    clearTimeout(timer);
    timer = null;
    const p = cur;
    try {
      if (db) { await store('readwrite', (s) => s.put(p)); status(told || 'Saved'); }
    } catch (e) {
      status(`Could not save: ${e && e.message ? e.message : 'browser storage error'}. Download the Word file to keep your work.`);
    }
  }
  function changed(message = '') {
    cur.updated = Date.now();
    told = message;
    if (message || db) status(message || 'Saving…');
    noteChange();
    clearTimeout(timer);
    timer = setTimeout(save, 400);
    renderList();
    if (tab !== 'edit') { clearTimeout(drawing); drawing = setTimeout(draw, Math.min(1500, Math.max(250, took * 1.5))); }
  }
  addEventListener('visibilitychange', () => { if (document.hidden && timer) save(); });
  addEventListener('pagehide', () => { if (timer) save(); });

  // ---------- undo ----------
  // Every step is a copy of the whole document. Text and picture bytes are shared between copies, so they stay small.
  const isPlain = (v) => v && typeof v === 'object' && !ArrayBuffer.isView(v);
  const copy = (v) => (Array.isArray(v) ? v.map(copy) : isPlain(v) ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, copy(x)])) : v);
  const same = (a, b) => a === b || (isPlain(a) && isPlain(b) && Object.keys({ ...a, ...b }).every((k) => same(a[k], b[k])));
  const past = new Map(); // document id -> { undo, redo, now }
  let pause = 0, recorded = 0, travelling = false;
  function historyOf(p) {
    if (!past.has(p.id)) past.set(p.id, { undo: [], redo: [], now: copy(p) });
    return past.get(p.id);
  }
  function record() {
    clearTimeout(pause);
    pause = 0;
    const h = historyOf(cur);
    h.undo.push(h.now);
    if (h.undo.length > 100) h.undo.shift();
    h.redo = [];
    h.now = copy(cur);
    recorded = Date.now();
    renderUndo();
  }
  const finishTyping = () => { if (pause) record(); };
  // Typing becomes a step at each short pause; anything else is a step at once.
  function noteChange() {
    if (travelling) return;
    const e = window.event;
    const typing = e && e.type === 'input' && e.target.matches?.('textarea, input:not([type=checkbox])');
    if (!typing || Date.now() - recorded > 4000 && pause) { record(); return; }
    if (!pause) recorded = Date.now();
    clearTimeout(pause);
    pause = setTimeout(record, 700);
    renderUndo();
  }
  function renderUndo() {
    const h = historyOf(cur);
    $('#undo').disabled = !h.undo.length && !pause;
    $('#redo').disabled = !h.redo.length || !!pause;
  }
  function travel(back) {
    finishTyping();
    const h = historyOf(cur), was = h.now, next = (back ? h.undo : h.redo).pop();
    if (!next) return;
    (back ? h.redo : h.undo).push(was);
    h.now = next;
    const typing = !!document.activeElement?.matches('.sheet textarea, .sheet input'), y = scrollY;
    Object.keys(cur).forEach((k) => delete cur[k]);
    Object.assign(cur, copy(next));
    travelling = true;
    show(cur);
    changed(back ? 'Undone' : 'Redone');
    travelling = false;
    renderUndo();
    scrollTo(0, y);
    if (tab !== 'preview') reveal(was, next, typing);
  }
  // Brings what an undo changed into view, with the cursor there if the user was typing.
  function reveal(was, next, typing) {
    const key = Object.keys({ ...was, ...next }).find((k) => k !== 'updated' && !same(was[k], next[k]));
    const place = { files: 'code', images: 'output', theoryImages: 'theory', lines: 'conclusion', lineSpace: 'conclusion' }[key];
    let el, text;
    if (key === 'sections' || key === 'extra') {
      const a = was[key], b = next[key], i = b.findIndex((s, n) => !same(s, a[n]));
      if (i >= 0) {
        el = key === 'extra' ? collegeOrOwn(b[i].id) : $(`#sections > [data-s="${i}"]`);
        if (a[i] && a[i].text !== b[i].text) { text = $('.text', el); key2(text, a[i].text, b[i].text); return; }
      }
    } else if (key === 'pics') el = collegeOrOwn(Object.keys(next.pics).find((k) => !same(was.pics[k], next.pics[k])));
    else if (key === 'hidden') el = collegeOrOwn([...(was.hidden || []), ...(next.hidden || [])].find((k) => Docx.isRemoved(was, k) !== Docx.isRemoved(next, k)));
    else if (key === 'members') el = $('#members');
    else if (place) el = collegeOrOwn(place);
    else {
      text = $$(`[data-k=${key}]`).find((x) => x.offsetParent && x.closest('.sheet'));
      if (text && text.matches('textarea')) { key2(text, was[key], next[key]); return; }
      el = text;
    }
    if (el && el.offsetParent) el.scrollIntoView({ block: 'nearest' });

    function key2(box, a = '', b = '') {
      let end = 0;
      while (end < Math.min(a.length, b.length) && a[a.length - 1 - end] === b[b.length - 1 - end]) end++;
      if (typing) { box.focus({ preventScroll: true }); box.setSelectionRange(b.length - end, b.length - end); }
      showLine(box, b.slice(0, b.length - end).split('\n').length - 1);
    }
  }
  const collegeOrOwn = (key) => $(`#sheet > [data-s="${key}"]`);
  // Scrolls only when the line is out of sight.
  function showLine(box, line) {
    const r = box.getBoundingClientRect(), at = r.top + r.height * (line + 0.5) / box.value.split('\n').length;
    if (box.closest('.file')) { box.scrollTop = Math.max(0, line * 18.2 - 120); box.scrollIntoView({ block: 'nearest' }); return; }
    if (at < $('.bar').offsetHeight + 30 || at > innerHeight - 130) scrollBy(0, at - innerHeight / 2);
  }

  // ---------- list ----------
  const labels = (p) => (isReport(p)
    ? [p.title || 'New report', LAYOUTS[p.layout].name]
    : [[p.expNo ? `EXP ${p.expNo}` : 'New practical', p.subject].filter(Boolean).join(' - '), p.title || 'No title yet']);

  function renderList() {
    all.sort((a, b) => b.updated - a.updated);
    $('#list').replaceChildren(...all.filter((p) => isReport(p) === isReport(cur)).map((p) => {
      const li = document.createElement('li');
      li.className = p === cur ? 'on' : '';
      li.innerHTML = '<button class="open"><b></b><span></span></button><button class="x del">Delete</button>';
      [$('b', li).textContent, $('span', li).textContent] = labels(p);
      $('.open', li).onclick = async () => { if (timer) await save(); show(p); menu(false); };
      $('.x', li).onclick = () => remove(p);
      $('.x', li).setAttribute('aria-label', `Delete ${labels(p)[0]}`);
      return li;
    }));
    renderOutline();
    renderChecks();
    const n = +cur.expNo || cur.expNo || 7;
    $('.lo').textContent = `LO ${n}.1`;
    $('.co').textContent = `CO ${n}.1`;
  }

  // The headings of the open document, each a jump to its place. A hollow dot means it is empty and will be left out.
  function renderOutline() {
    const list = isReport(cur)
      ? [['Cover page', $('.cover'), !!cur.title.trim()], ['Team members', $('#members').closest('section'), cur.members.some((m) => m.name.trim())],
        ...cur.sections.map((s, i) => [s.name.trim() || 'No name yet', () => $(`#sections > [data-s="${i}"]`), Docx.hasContent(s)])]
      : Docx.orderOf(cur).filter((k) => !Docx.isRemoved(cur, k)).map((k) => {
        const own = ownPart(k);
        const full = own ? Docx.hasContent(own) : k === 'conclusion' || k === 'faculty' || (k === 'code' ? cur.files.some((f) => f.code.trim()) : !!Docx.typedIn(cur, k).trim() || Docx.picturesOf(cur, k).length > 0);
        return [own ? own.name.trim() || 'No name yet' : headingOf(collegePart(k)), () => collegeOrOwn(k), full];
      });
    const box = $('#outline ul'), key = JSON.stringify(list.map(([name, , full]) => [name, full]));
    places = list.map(([, place]) => place);
    if (box.dataset.key === key) return; // typing changes nothing here most of the time
    box.dataset.key = key;
    box.replaceChildren(...list.map(([name, place, full]) => {
      const li = document.createElement('li'), b = document.createElement('button');
      b.className = full ? 'full' : '';
      b.textContent = name;
      if (!full) b.title = 'Empty, so it is left out';
      b.onclick = () => {
        const el = typeof place === 'function' ? place() : place;
        menu(false);
        backToEditing();
        el.scrollIntoView();
        if (WIDE.matches) $('textarea, input:not([type=checkbox]):not([type=file])', el)?.focus({ preventScroll: true });
      };
      li.append(b);
      return li;
    }));
    markPlace();
  }

  // Marks the heading being edited, or else the one at the top of the screen.
  let places = [], marking = 0;
  function markPlace() {
    marking = 0;
    if (!cur || tab === 'preview') return;
    const els = places.map((p) => (typeof p === 'function' ? p() : p)), top = $('.bar').offsetHeight;
    const typing = document.activeElement, r = typing.getBoundingClientRect();
    let now = r.bottom > top && r.top < innerHeight ? els.findIndex((el) => el?.contains(typing)) : -1;
    if (now < 0) {
      // The last headings cannot reach the top, so near the end of the page the line moves down to meet them.
      const left = document.documentElement.scrollHeight - innerHeight - scrollY;
      const line = top + 90 + (scrollY > 0 ? Math.max(0, 1 - left / innerHeight) * (innerHeight - top - 90) : 0);
      now = Math.max(0, els.filter((el) => el && el.getBoundingClientRect().top < line).length - 1);
    }
    $$('#outline button').forEach((b, i) => b.setAttribute('aria-current', i === now));
  }
  const markSoon = () => { marking ||= requestAnimationFrame(markPlace); };
  addEventListener('scroll', markSoon, { passive: true });
  document.addEventListener('focusin', markSoon);

  // ---------- what is still missing, listed above the pages ----------
  // Text copied from a PDF has a line break at the end of every printed line. Joins such lines again.
  const MARKED = /^\s*(#|[-*•]\s|\d{1,3}[.)]\s|\||\[image \d+\])/i;
  function joined(text) {
    const out = [];
    let last = '', open = false; // the line before this one as typed, and whether its sentence may go on
    for (const l of text.split('\n')) {
      const goesOn = open && last.trim().length >= 45 && !/[.:;!?|]\s*$/.test(last) && /^\s*\p{Ll}[\p{L}'’-]*([\s,.;:)]|$)/u.test(l) && !MARKED.test(l);
      if (goesOn) out[out.length - 1] = `${out[out.length - 1].trimEnd()}${/\p{L}-\s*$/u.test(last) ? '' : ' '}${l.trim()}`;
      else { out.push(l); open = !!l.trim() && !/^\s*\p{Ll}/u.test(l) && !/^\s*(#|\||\[image )/i.test(l); }
      last = l;
    }
    return out.join('\n');
  }
  function renderChecks() {
    const list = [], report = isReport(cur), box = (k) => () => $(`${report ? '#reportSheet' : '#sheet'} [data-k=${k}]`);
    const need = (ok, say, place) => { if (!ok) list.push({ say, place }); };
    if (!isBlank(cur)) {
      const has = (k) => !!(cur[k] || '').trim();
      if (report) {
        need(has('title'), 'No project title', box('title'));
        need(cur.members.some((m) => m.name.trim()), 'No team members', () => $('#members input'));
        need(has('className'), 'No class', box('className'));
        need(has('faculty'), 'No faculty name', box('faculty'));
      } else {
        need(has('expNo'), 'No experiment number', box('expNo'));
        need(has('title'), 'No title', box('title'));
        need(Docx.isRemoved(cur, 'aim') || has('aim'), 'No aim', box('aim'));
        need(Docx.isRemoved(cur, 'output') || Docx.picturesOf(cur, 'output').length, 'No screenshots under Output', () => collegeOrOwn('output'));
      }
      const own = report ? cur.sections : cur.extra;
      own.forEach((s, i) => need(!Docx.hasContent(s) || s.name.trim(), 'A heading has no name', () => $('.name', report ? $(`#sections > [data-s="${i}"]`) : collegeOrOwn(s.id))));
      const texts = [...(report ? [] : ['aim', 'objectiveText', 'objective', 'tools', 'theory', 'applications', 'procedure', 'result', 'lo', 'co', 'conclusion', 'viva'])
        .filter((k) => !Docx.isRemoved(cur, k === 'objectiveText' ? 'objective' : k)).map((k) => ({ owner: cur, key: k, name: headingOf(collegePart(k === 'objectiveText' ? 'objective' : k)), place: box(k) })),
      ...own.map((s, i) => ({ owner: s, key: 'text', name: s.name.trim() || 'Your heading', place: () => $('.text', report ? $(`#sections > [data-s="${i}"]`) : collegeOrOwn(s.id)) }))];
      for (const { owner, key, name, place } of texts) {
        const was = owner[key] || '', now = joined(was), n = was.split('\n').length - now.split('\n').length;
        if (n) list.push({ say: `${name}: ${n} sentence${n > 1 ? 's are' : ' is'} broken over two lines`, place, fix: () => { owner[key] = joined(owner[key]); refresh(`Joined the lines under ${name}. Undo takes it back.`); } });
      }
    }
    $('#checks').hidden = !list.length;
    const ul = $('#checks ul'), key = JSON.stringify([cur.id, list.map((x) => x.say)]);
    if (ul.dataset.key === key) return;
    ul.dataset.key = key;
    ul.replaceChildren(...list.map(({ say, place, fix }) => {
      const li = document.createElement('li');
      const button = (text, run) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = text; b.onclick = run; li.append(b); return b; };
      button(say, () => {
        backToEditing();
        const el = place();
        el.scrollIntoView({ block: 'center' });
        if (el.matches('input, textarea')) el.focus({ preventScroll: true });
      });
      if (fix) button('Join them', fix).className = 'fix';
      return li;
    }));
  }

  async function remove(p) {
    if (!confirm(`Delete "${p.title || (isReport(p) ? 'this report' : 'this practical')}"? This cannot be undone.`)) return;
    if (p === cur) { clearTimeout(timer); timer = null; }
    if (db) await store('readwrite', (s) => s.delete(p.id));
    all = all.filter((x) => x !== p);
    past.delete(p.id);
    if (p === cur) openKind(p.kind || 'practical', p); else renderList();
  }

  // Shows the latest practical or report, or a new one if there is none.
  function openKind(kind, from) {
    let p = all.find((x) => isReport(x) === (kind === 'report'));
    if (!p) all.push(p = create(kind, from));
    show(p);
  }

  // ---------- editor ----------
  function grow(t) {
    if (t.tagName !== 'TEXTAREA' || t.closest('.file, #fromText') || !t.offsetParent) return;
    t.style.height = 'auto';
    t.style.height = `${t.scrollHeight + 2}px`;
  }

  const OTHER_PICTURES = Docx.PICTURE_PARTS.filter((k) => k !== 'theory' && k !== 'output'); // in p.pics
  const refresh = (message) => { const y = scrollY; show(cur); scrollTo(0, y); changed(message); };

  function show(p) {
    if (p !== cur) finishTyping();
    cur = p;
    Object.assign(p, Docx.sizesOf(p), { compact: Docx.isCompact(p), beside: Docx.besideOf(p), columns: !!p.columns }); // fills in what older drafts do not have
    const report = isReport(p);
    if (!report) {
      p.extra ||= []; p.hidden ||= []; p.below ||= []; p.pics ||= {};
      for (const key of OTHER_PICTURES) p.pics[key] ||= [];
      if (p.objectiveText === undefined) { // saved before there were two boxes, when a single line was printed without a bullet
        const lines = (p.objective || '').split('\n').filter((l) => l.trim()), text = lines.filter((l) => !/^\s*\[image \d+\]\s*$/i.test(l));
        p.objectiveText = text.length === 1 ? text[0].trim().replace(/^([-*•]|\d{1,3}[.)])\s+/, '') : '';
        if (text.length === 1) p.objective = lines.filter((l) => l !== text[0]).join('\n');
      }
    }
    $('#kindPractical').setAttribute('aria-pressed', !report);
    $('#kindReport').setAttribute('aria-pressed', report);
    $('#new').textContent = report ? 'New report' : 'New practical';
    $$('[data-for=report]').forEach((el) => { el.hidden = !report; });
    setTab(tab);
    $$('[data-k]').forEach((el) => {
      const v = p[el.dataset.k];
      if (el.type === 'checkbox') el.checked = !!v; else el.value = v ?? '';
      grow(el);
    });
    $('#newPages').hidden = p.compact;
    $('#besideBox').hidden = $('#columnsBox').hidden = !p.compact;
    if (!$('#fromText').closest(report ? '#reportSheet' : '#sheet')) $(report ? '#reportSheet .banner' : '#sheet .banner').after($('#fromText'));
    document.body.classList.toggle('beside', p.compact && p.beside);
    const blank = isBlank(p); // only looked at here, so that nothing moves while typing
    document.body.classList.toggle('blank', blank);
    $('#textTitle').textContent = blank ? 'Start here' : 'Fill from text';
    $$('#sheet > section .below input').forEach((el) => { el.checked = !(p.below || []).includes(el.closest('[data-s]').dataset.s); });
    if (report) {
      $('#taglineLabel').textContent = LAYOUTS[p.layout].tagline;
      $('[data-k=tagline]').placeholder = LAYOUTS[p.layout].hint;
      renderMembers();
      renderSections();
    } else {
      renderLineSpace();
      renderParts();
      renderFiles($('#files'), p, true);
      renderImages($('#images'), p, 'images');
      renderImages($('#theoryImages'), p, 'theoryImages', $('[data-k=theory]'));
      for (const key of OTHER_PICTURES) renderImages($(`[data-pics=${key}]`), p.pics, key, $(`#sheet [data-k=${key}]`));
    }
    renderList();
    status('');
    renderUndo();
    if (tab !== 'edit') { clearTimeout(drawing); drawing = setTimeout(draw, 0); }
  }

  // Code files of a practical or of one report section. `always` keeps one empty box open.
  function renderFiles(box, owner, always) {
    box.replaceChildren(...owner.files.map((f, i) => {
      const el = document.createElement('div');
      el.className = 'file';
      el.innerHTML = `<header><b>${i + 1}.</b><input type="text" placeholder="index.html" aria-label="File name" autocapitalize="off" autocorrect="off"><label class="check" title="Files of 6 lines or fewer always print in one column"><input type="checkbox"> One column</label><button class="x">Remove</button></header><textarea spellcheck="false" autocapitalize="off" autocorrect="off" wrap="off" placeholder="Paste the code here" aria-label="Code"></textarea>`;
      const name = $('input[type=text]', el), one = $('input[type=checkbox]', el), code = $('textarea', el);
      const fitRows = () => { code.rows = Math.min(20, Math.max(4, f.code.split('\n').length)); };
      name.value = f.name; one.checked = !!f.oneCol; code.value = f.code;
      fitRows();
      name.oninput = () => { f.name = name.value; changed(); };
      one.onchange = () => { f.oneCol = one.checked; changed(); };
      code.oninput = () => { f.code = code.value; fitRows(); changed(); };
      $('.x', el).onclick = () => {
        owner.files.splice(i, 1);
        if (always && !owner.files.length) owner.files.push({ name: '', code: '' });
        renderFiles(box, owner, always); changed(`Removed ${f.name || 'the file'}. Undo brings it back.`);
      };
      return el;
    }));
  }
  function addFile(box, owner, always) {
    owner.files.push({ name: '', code: '' });
    renderFiles(box, owner, always); changed();
    $$('input[type=text]', box).pop().focus();
  }
  async function loadCode(input, box, owner, always) {
    const loaded = await Promise.all([...input.files].map(async (f) => ({ name: f.name, code: await f.text() })));
    owner.files = [...owner.files.filter((f) => f.name || f.code), ...loaded];
    input.value = '';
    if (box.isConnected) { renderFiles(box, owner, always); changed(); }
  }

  // Pictures. With a `text` box, each picture has an [image n] marker saying where it goes.
  const urls = new WeakMap();
  function renderImages(box, owner, key, text) {
    const list = owner[key];
    (urls.get(box) || []).forEach(URL.revokeObjectURL);
    const made = [];
    urls.set(box, made);
    box.replaceChildren(...list.map((img, i) => {
      const size = text ? img.size || 'full' : Docx.effectiveSize(img, list);
      const url = URL.createObjectURL(new Blob([img.bytes], { type: img.mime }));
      made.push(url);
      const again = (message) => { renderImages(box, owner, key, text); changed(message); };
      const el = document.createElement('figure');
      // The box is as wide as the picture will be, so pictures that share a row on the page do so here.
      const share = img.width || (size === 'half' || (!img.size && list.length > 1 && Docx.isCompact(cur)) ? 0.5 : 1);
      el.style.width = `calc(${share * 100}% - ${12 * (1 - share)}px)`; // 12px: the gap between boxes
      el.classList.toggle('narrow', share < 0.45);
      el.innerHTML = '<img alt=""><input class="caption" placeholder="Caption, if you want one"><figcaption><span></span><button class="x size"></button><button class="x adv edit">Edit</button><button class="x cut">Crop</button><button class="x up">Move up</button><button class="x del">Remove</button></figcaption>';
      $('img', el).src = url;
      $('img', el).alt = `Picture ${i + 1}`;
      $('span', el).textContent = text ? `[image ${i + 1}]` : `${i + 1}`;
      const caption = $('.caption', el);
      caption.value = img.caption || '';
      caption.setAttribute('aria-label', `Caption of picture ${i + 1}`);
      caption.oninput = () => { img.caption = caption.value; changed(); };
      $('.cut', el).onclick = async () => { const cut = await crop(img); if (cut && list.includes(img)) { list[list.indexOf(img)] = cut; again('Cropped. Undo brings the whole picture back.'); } };
      // With "Fewer pages" a picture is sized for you until you pick: automatic, full, half, automatic.
      const next = img.width ? (Docx.isCompact(cur) ? undefined : 'full') : !Docx.isCompact(owner.kind ? owner : cur) ? (size === 'full' ? 'half' : 'full') : { full: 'half', half: undefined }[img.size || ''] ?? (img.size ? undefined : 'full');
      $('.size', el).textContent = next ? `Make ${next} width` : 'Size automatically';
      $('.size', el).onclick = () => { img.size = next; delete img.width; again(); };
      $('.edit', el).onclick = () => editPicture(img);
      $('.up', el).hidden = !!text || i === 0; // marked pictures are ordered by their markers
      $('.up', el).onclick = () => { list.splice(i - 1, 0, list.splice(i, 1)[0]); again(); };
      $('.del', el).onclick = () => {
        list.splice(i, 1);
        if (text) { // drop its marker and renumber the later ones
          text.value = withoutMarker(text.value, i + 1);
          text.dispatchEvent(new Event('input'));
        }
        again(`Removed picture ${i + 1}. Undo brings it back.`);
      };
      return el;
    }));
  }

  // Takes "[image n]" out of a text and renumbers the later ones.
  const withoutMarker = (text, n) => text.replace(/^\[image (\d+)\]\n?/gim, (m, k) => (+k === n ? '' : +k > n ? m.replace(k, k - 1) : m));

  // Draws a picture again, sharper, inverted or lighter if asked. The one it came from is kept in `orig`, so all can be taken back.
  async function applyLook(img) {
    const { orig, ...rest } = img, base = orig || { bytes: img.bytes, mime: img.mime, w: img.w, h: img.h };
    if (!img.invert && !img.light && !img.sharp) return { ...rest, ...base };
    // Small pictures are drawn twice as large before sharpening, so that their edges come out smooth.
    const scale = img.sharp && base.w * base.h < 1.2e6 ? 2 : 1;
    const cut = await redraw(base, 0, 0, base.w, base.h, (g) => {
      if (img.sharp) sharpen(g, scale, img.sharp / 100);
      if (img.invert) { g.globalCompositeOperation = 'difference'; g.fillRect(0, 0, base.w, base.h); }
      g.globalCompositeOperation = 'source-over';
      g.globalAlpha = (img.light || 0) / 100;
      g.fillRect(0, 0, base.w, base.h);
    }, scale);
    return { ...rest, ...cut, orig: base };
  }
  // Makes blurry edges steeper: adds the difference from a blurred copy. The result may go only a little beyond the
  // darkest and lightest points nearby, which keeps bright rims away but still darkens thin, faint letters.
  function sharpen(g, r, strength) {
    const { width: w, height: h } = g.canvas, px = g.getImageData(0, 0, w, h), n = w * h;
    const soft = new Float32Array(n), least = new Uint8Array(n), most = new Uint8Array(n), row = new Float32Array(Math.max(w, h));
    const each = (fn) => { for (let y = 0; y < h; y++) fn(y * w, 1, w); for (let x = 0; x < w; x++) fn(x, w, h); };
    const blur = (at, step, len) => {
      for (let i = 0; i < len; i++) row[i] = soft[at + i * step];
      let sum = row[0] * (r + 1);
      for (let i = 1; i <= r; i++) sum += row[Math.min(i, len - 1)];
      for (let i = 0; i < len; i++) {
        soft[at + i * step] = sum / (2 * r + 1);
        sum += row[Math.min(i + r + 1, len - 1)] - row[Math.max(i - r, 0)];
      }
    };
    const spread = (a, more) => (at, step, len) => {
      for (let i = 0; i < len; i++) row[i] = a[at + i * step];
      for (let i = 0; i < len; i++) {
        let v = row[i];
        for (let k = Math.max(0, i - r); k <= i + r && k < len; k++) if (more ? row[k] > v : row[k] < v) v = row[k];
        a[at + i * step] = v;
      }
    };
    for (let c = 0; c < 3; c++) {
      for (let i = 0; i < n; i++) soft[i] = least[i] = most[i] = px.data[i * 4 + c];
      each(blur); each(blur); each(spread(least, false)); each(spread(most, true));
      for (let i = 0; i < n; i++) {
        const v = px.data[i * 4 + c], over = (most[i] - least[i]) * 0.5 * strength;
        px.data[i * 4 + c] = Math.max(least[i] - over, Math.min(most[i] + over, v + (v - soft[i]) * 4 * strength));
      }
    }
    g.putImageData(px, 0, 0);
  }
  // A part of a picture as a new one. `paint` can draw over it, on white. `scale` gives it more pixels for the same size.
  async function redraw({ bytes, mime }, x, y, w, h, paint, scale = 1) {
    const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
    try {
      const pic = new Image();
      pic.src = url;
      await pic.decode();
      const c = document.createElement('canvas');
      c.width = w * scale; c.height = h * scale;
      const g = c.getContext('2d');
      g.scale(scale, scale);
      g.imageSmoothingQuality = 'high';
      g.fillStyle = '#fff';
      if (paint) g.fillRect(0, 0, w, h);
      g.drawImage(pic, x, y, w, h, 0, 0, w, h);
      if (paint) paint(g);
      const blob = await new Promise((ok) => c.toBlob(ok, mime, 0.92));
      return { bytes: new Uint8Array(await blob.arrayBuffer()), mime, w, h };
    } finally { URL.revokeObjectURL(url); }
  }

  // ---------- where pictures are ----------
  // A part is a heading, named as on the pages: 'theory', the id of an own heading, or 's0' for a report section.
  const ownPart = (part) => (isReport(cur) ? cur.sections[part.slice(1)] : cur.extra.find((s) => s.id === part));
  const pictureParts = () => (isReport(cur) ? cur.sections.map((_, i) => `s${i}`)
    : Docx.orderOf(cur).filter((k) => !Docx.isRemoved(cur, k) && (Docx.PICTURE_PARTS.includes(k) || ownPart(k))));
  const partName = (part) => { const s = ownPart(part); return s ? s.name.trim() || 'Heading without a name' : headingOf(collegePart(part)); };
  // Its pictures, and the text that has their markers (the output has none).
  function placeOf(part) {
    const s = ownPart(part);
    if (s) return { list: s.images, owner: s, key: 'text' };
    return part === 'output' ? { list: cur.images } : { list: Docx.picturesOf(cur, part), owner: cur, key: part };
  }
  const partWith = (img) => pictureParts().find((part) => placeOf(part).list.includes(img));

  // Puts a picture above line `line` of a part, or before picture `line` of the output.
  function movePicture(img, part, line) {
    const from = partWith(img), a = placeOf(from), n = a.list.indexOf(img) + 1;
    let gone = n - 1;
    if (a.owner) {
      const text = a.owner[a.key] || '';
      gone = text.split('\n').findIndex((l) => l.trim().toLowerCase() === `[image ${n}]`);
      a.owner[a.key] = withoutMarker(text, n);
    }
    a.list.splice(n - 1, 1);
    if (from === part && gone >= 0 && gone < line) line--;
    const b = placeOf(part);
    if (!b.owner) { b.list.splice(line, 0, img); return; }
    b.list.push(img);
    const lines = b.owner[b.key] ? b.owner[b.key].split('\n') : [];
    lines.splice(line, 0, `[image ${b.list.length}]`);
    b.owner[b.key] = lines.join('\n');
  }
  // The places a part has for a picture, as [line, name]. Never inside a table or code.
  function placesIn(part, img) {
    const { list, owner, key } = placeOf(part);
    if (!owner) return [[0, 'At the start'], ...list.flatMap((p, i) => (p === img ? [] : [[i + 1, `After picture ${i + 1}`]]))];
    const lines = (owner[key] || '').split('\n'), out = [[0, 'At the start']];
    let fenced = false;
    lines.forEach((l, i) => {
      if (/^\s*(```|~~~)/.test(l)) fenced = !fenced;
      if (fenced || !l.trim() || (/^\s*\|/.test(l) && /^\s*\|/.test(lines[i + 1] || ''))) return;
      const words = l.trim().replace(/^#+\s*|\*\*/g, '');
      out.push([i + 1, `After “${words.length > 44 ? `${words.slice(0, 42)}…` : words}”`]);
    });
    return out;
  }

  // ---------- the window to edit a picture ----------
  function editPicture(img) {
    const dialog = $('#editPic'), pic = $('img', dialog), base = img.orig || img;
    let url = URL.createObjectURL(new Blob([base.bytes], { type: base.mime }));
    const here = partWith(img);
    const onPage = $$('#pages .dp img').find((i) => Preview.bytesIn(i) === img.bytes);
    const usual = onPage ? onPage.offsetWidth / onPage.parentElement.offsetWidth : { full: 1, half: 0.485 }[img.size] || Math.min(1, img.w / 660);
    // Sharpening is shown on the picture itself; the rest of its look is only styled here, and drawn after "Done".
    let shownSharp = 0, sharpening;
    const showSharp = async (sharp) => {
      const made = await applyLook({ ...base, sharp }).catch(() => null);
      if (!made || sharp !== shownSharp || !dialog.open) return;
      URL.revokeObjectURL(url);
      pic.src = url = URL.createObjectURL(new Blob([made.bytes], { type: made.mime }));
    };
    const look = () => {
      const auto = $('#picAuto').checked, share = +$('#picWidth').value, light = +$('#picLight').value, sharp = +$('#picSharp').value;
      $('#picWidth').disabled = auto;
      $$('.perrow button', dialog).forEach((b) => b.setAttribute('aria-pressed', !auto && share === Math.floor(100 / b.dataset.row)));
      $('#picWidthNow').textContent = auto ? 'Automatic' : `${share}%`;
      $('#picLightNow').textContent = light ? `${light}%` : 'Off';
      $('#picSharpNow').textContent = sharp ? `${sharp}%` : 'Off';
      if (sharp !== shownSharp) { shownSharp = sharp; clearTimeout(sharpening); sharpening = setTimeout(showSharp, 120, sharp); }
      pic.style.width = `${share}%`;
      pic.style.filter = $('#picInvert').checked ? 'invert(1)' : '';
      pic.style.opacity = 1 - light / 100;
      pic.parentElement.style.textAlign = $('#picAlign').value;
    };
    const places = () => {
      const part = $('#picPart').value;
      const list = placesIn(part, img);
      $('#picLine').replaceChildren(...(part === here ? [new Option('Where it is now', '')] : []), ...list.map(([line, name]) => new Option(name, line)));
      if (part !== here) $('#picLine').selectedIndex = list.length - 1;
    };
    pic.src = url;
    $('#picAuto').checked = !img.width;
    $('#picWidth').value = Math.round((img.width || usual) * 100);
    $('#picAlign').value = img.align || 'center';
    $('#picLight').value = img.light || 0;
    $('#picSharp').value = img.sharp || 0;
    $('#picInvert').checked = !!img.invert;
    $('#picPart').replaceChildren(...pictureParts().map((part) => new Option(partName(part), part, false, part === here)));
    $('#picPart').onchange = places;
    $$('.perrow button', dialog).forEach((b) => { b.onclick = () => { $('#picAuto').checked = false; $('#picWidth').value = Math.floor(100 / b.dataset.row); look(); }; });
    $('#picAll').checked = false;
    dialog.oninput = look;
    places();
    look();
    dialog.returnValue = '';
    dialog.showModal();
    dialog.onclose = async () => {
      clearTimeout(sharpening);
      URL.revokeObjectURL(url);
      pic.removeAttribute('src');
      if (dialog.returnValue !== 'ok') return;
      const align = $('#picAlign').value, light = +$('#picLight').value, sharp = +$('#picSharp').value, invert = $('#picInvert').checked;
      const next = { ...img, align: align === 'center' ? undefined : align, light, sharp, invert, width: $('#picAuto').checked ? undefined : +$('#picWidth').value / 100 };
      if (next.width) next.size = undefined;
      const line = $('#picLine').value, part = $('#picPart').value, forAll = $('#picAll').checked, doc = cur;
      try {
        const made = light !== (img.light || 0) || sharp !== (img.sharp || 0) || invert !== !!img.invert ? await applyLook(next) : next;
        if (cur !== doc) return;
        replacePicture(img, made);
        if (line !== '') movePicture(made, part, +line);
        if (forAll) for (const other of [...placeOf(part).list]) if (other !== made) replacePicture(other, { ...other, size: undefined, width: made.width });
        refresh('Picture changed. Undo takes it back.');
      } catch { status('Could not change this picture.'); }
    };
  }
  function replacePicture(img, next) {
    const { list } = placeOf(partWith(img));
    list[list.indexOf(img)] = next;
  }

  // Asks which part of a picture to keep. Resolves to a new picture, or to nothing if it stays as it is.
  function crop(img) {
    const dialog = $('#crop'), pic = $('img', dialog), box = $('.frame-box', dialog);
    const base = img.orig || img, url = URL.createObjectURL(new Blob([base.bytes], { type: base.mime }));
    const at = { l: 0, t: 0, r: 1, b: 1 }, LEAST = 0.05; // shares of the picture
    const draw = () => Object.assign(box.style, { left: `${at.l * 100}%`, top: `${at.t * 100}%`, width: `${(at.r - at.l) * 100}%`, height: `${(at.b - at.t) * 100}%` });
    const move = (sides, dx, dy) => {
      if (sides === 'ltrb') { // the whole frame
        dx = Math.max(-at.l, Math.min(1 - at.r, dx)); dy = Math.max(-at.t, Math.min(1 - at.b, dy));
        at.l += dx; at.r += dx; at.t += dy; at.b += dy;
      } else {
        if (sides.includes('l')) at.l = Math.max(0, Math.min(at.r - LEAST, at.l + dx));
        if (sides.includes('r')) at.r = Math.min(1, Math.max(at.l + LEAST, at.r + dx));
        if (sides.includes('t')) at.t = Math.max(0, Math.min(at.b - LEAST, at.t + dy));
        if (sides.includes('b')) at.b = Math.min(1, Math.max(at.t + LEAST, at.b + dy));
      }
      draw();
    };
    const names = { l: 'left side', r: 'right side', t: 'top', b: 'bottom', lt: 'top left corner', rt: 'top right corner', lb: 'bottom left corner', rb: 'bottom right corner' };
    box.replaceChildren(...Object.entries(names).map(([sides, name]) => {
      const h = document.createElement('button');
      h.type = 'button';
      h.className = `handle ${[...sides].join(' ')}`;
      h.dataset.sides = sides;
      h.setAttribute('aria-label', `Move the ${name}. Drag, or press the arrow keys`);
      return h;
    }));
    box.onkeydown = (e) => {
      const by = { ArrowLeft: [-0.01, 0], ArrowRight: [0.01, 0], ArrowUp: [0, -0.01], ArrowDown: [0, 0.01] }[e.key];
      if (by && e.target.dataset.sides) { e.preventDefault(); move(e.target.dataset.sides, ...by); }
    };
    box.onpointerdown = (e) => {
      if (e.button) return;
      const sides = e.target.dataset.sides || 'ltrb', size = pic.getBoundingClientRect(), start = { ...at };
      const [x, y] = [e.clientX, e.clientY];
      e.preventDefault();
      box.setPointerCapture(e.pointerId);
      box.onpointermove = (m) => { Object.assign(at, start); move(sides, (m.clientX - x) / size.width, (m.clientY - y) / size.height); };
      box.onpointerup = box.onpointercancel = () => { box.onpointermove = null; };
    };
    pic.src = url;
    draw();
    dialog.returnValue = '';
    dialog.showModal();
    return new Promise((ok) => {
      dialog.onclose = async () => {
        try {
          const w = Math.round((at.r - at.l) * img.w), h = Math.round((at.b - at.t) * img.h);
          if (dialog.returnValue !== 'ok' || (w >= img.w && h >= img.h)) { ok(); return; }
          const { orig, ...rest } = img;
          ok(await applyLook({ ...rest, ...await redraw(base, Math.round(at.l * img.w), Math.round(at.t * img.h), w, h) }));
        } catch { status('Could not crop this picture.'); ok(); } finally { URL.revokeObjectURL(url); pic.removeAttribute('src'); }
      };
    });
  }

  const LARGEST = 2400; // px; more than enough for print, and phone photos are far bigger
  async function readImage(file) {
    const url = URL.createObjectURL(file);
    try {
      const img = new Image();
      img.src = url;
      await img.decode();
      let w = img.naturalWidth || 800, h = img.naturalHeight || 600;
      let blob = file, mime = file.type;
      const jpeg = mime === 'image/jpeg' ? Pdf.jpegInfo(new Uint8Array(await file.arrayBuffer())) : null;
      // Redraw what Word would show wrongly: webp and svg, sideways or CMYK photos, and very large pictures.
      const plain = mime === 'image/png' || (jpeg && jpeg.rotation === 1 && jpeg.channels === 3);
      if (!plain || Math.max(w, h) > LARGEST) {
        const k = Math.min(1, LARGEST / Math.max(w, h));
        w = Math.round(w * k); h = Math.round(h * k);
        const c = document.createElement('canvas');
        c.width = w; c.height = h;
        c.getContext('2d').drawImage(img, 0, 0, w, h);
        mime = mime === 'image/jpeg' ? mime : 'image/png';
        blob = await new Promise((ok) => c.toBlob(ok, mime, 0.9));
        c.width = c.height = 0;
      }
      return { bytes: new Uint8Array(await blob.arrayBuffer()), mime, w, h };
    } finally { URL.revokeObjectURL(url); }
  }

  async function addImages(files, box, owner, key, text) {
    const failed = [];
    for (const f of files) {
      try {
        owner[key].push(await readImage(f));
        if (text && box.isConnected) {
          const at = text.selectionEnd ?? text.value.length;
          const before = text.value.slice(0, at), after = text.value.slice(at);
          const start = `${before}${before && !before.endsWith('\n') ? '\n' : ''}[image ${owner[key].length}]\n`;
          text.value = start + after.replace(/^\n/, '');
          text.setSelectionRange(start.length, start.length);
          text.dispatchEvent(new Event('input'));
        }
      } catch { failed.push(f.name || 'pasted picture'); }
    }
    if (box.isConnected) { renderImages(box, owner, key, text); changed(); }
    if (failed.length) { clearTimeout(timer); await save(); status(`Could not read ${failed.join(', ')}. Use a PNG or JPG.`); }
  }

  // ---------- formatting buttons above a text box ----------
  function addTools(t) {
    const bar = document.createElement('div');
    bar.className = 'tools';
    const lines = (fn) => () => { // changes every selected line
      const from = t.value.lastIndexOf('\n', t.selectionStart - 1) + 1;
      const end = t.value.indexOf('\n', t.selectionEnd), to = end < 0 ? t.value.length : end;
      const next = t.value.slice(from, to).split('\n').map(fn).join('\n');
      t.setRangeText(next, from, to, 'end');
    };
    const strip = (l) => l.replace(/^\s*(#{1,6}\s+|[-*•]\s+|\d{1,3}[.)]\s+)/, '');
    const toggle = (test, mark) => lines((l, i) => (test.test(l) ? strip(l) : mark(i) + strip(l)));
    const wrap = (m) => () => {
      const { selectionStart: a, selectionEnd: b } = t;
      t.setRangeText(m + t.value.slice(a, b) + m, a, b, 'end');
      if (a === b) t.setSelectionRange(a + m.length, a + m.length);
    };
    const table = () => {
      const at = t.selectionEnd, gap = at && t.value[at - 1] !== '\n' ? '\n' : '';
      t.setRangeText(`${gap}| Heading 1 | Heading 2 |\n| Text | Text |\n`, at, at, 'end');
    };
    const grid = '<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path d="M1.5 2.5h13v11h-13zM1.5 6.2h13M1.5 9.8h13M8 2.5v11" fill="none" stroke="currentColor" stroke-width="1.3"/></svg>';
    for (const [name, look, run] of [['Sub-heading', 'H', toggle(/^\s*#/, () => '## ')], ['Bullet', '•', toggle(/^\s*[-*•]\s/, () => '- ')], ['Numbered', '1.', toggle(/^\s*\d+[.)]\s/, (i) => `${i + 1}. `)], ['Bold', 'B', wrap('**')], ['Italic', 'I', wrap('*')], ['Table', grid, table]]) {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = `x ${{ B: 'b', H: 'b', I: 'i' }[look] || ''}`;
      b.innerHTML = look;
      b.title = name;
      b.setAttribute('aria-label', name);
      b.onpointerdown = (e) => e.preventDefault(); // keeps the text box and its selection active
      b.onclick = () => { t.focus(); run(); t.dispatchEvent(new Event('input')); };
      bar.append(b);
    }
    t.before(bar);
  }

  // ---------- report: team and sections ----------
  function renderMembers() {
    $('#members').replaceChildren(...cur.members.map((m, i) => {
      const el = document.createElement('div');
      el.className = 'member';
      el.innerHTML = '<input placeholder="Roll No." inputmode="numeric" aria-label="Roll number"><input placeholder="Name" autocapitalize="words" aria-label="Name"><button class="x">Remove</button>';
      const [roll, name] = $$('input', el);
      roll.value = m.roll; name.value = m.name;
      roll.oninput = () => { m.roll = roll.value; changed(); };
      name.oninput = () => { m.name = name.value; changed(); };
      $('.x', el).onclick = () => { cur.members.splice(i, 1); if (!cur.members.length) cur.members.push({ roll: '', name: '' }); renderMembers(); changed(); };
      return el;
    }));
  }

  let active = null; // the section last typed in; pasted pictures go there

  // One section with a name, text, pictures and code: in a report, or the user's own heading in a practical.
  const belowBox = (on, change) => {
    const el = document.createElement('label');
    el.className = 'check below';
    el.innerHTML = '<input type="checkbox"> Start beside this heading';
    $('input', el).checked = on;
    $('input', el).onchange = (e) => { change(!e.target.checked); changed(); };
    return el;
  };

  function partElement(s, move, remove) {
    const el = document.createElement('div');
    el.className = 'part';
    el.innerHTML = '<header><input class="name" placeholder="Heading" aria-label="Heading"><button class="x up">Move up</button><button class="x down">Move down</button><button class="x del">Remove</button></header>' +
      '<textarea class="text" aria-label="Text"></textarea><div class="thumbs"></div><div class="files"></div>' +
      '<label class="btn small">Add pictures<input type="file" accept="image/*" multiple hidden></label><button class="btn small code">Add code</button><label class="btn small">Load code files<input type="file" multiple hidden></label>';
    const name = $('.name', el), text = $('.text', el), thumbs = $('.thumbs', el), files = $('.files', el);
    const [pick, load] = $$('input[type=file]', el);
    name.value = s.name; text.value = s.text;
    $('header', el).after(belowBox(!s.below, (below) => { s.below = below; }));
    addTools(text);
    addGrip(el, () => name.value.trim() || 'this section');
    name.oninput = () => { s.name = name.value; changed(); };
    text.oninput = () => { s.text = text.value; grow(text); changed(); };
    const add = (list) => addImages(list, thumbs, s, 'images', text);
    el.addEventListener('focusin', () => { active = add; });
    pick.onchange = async () => { await add([...pick.files]); pick.value = ''; };
    $('.code', el).onclick = () => addFile(files, s);
    load.onchange = () => loadCode(load, files, s);
    $('.up', el).onclick = () => move(-1);
    $('.down', el).onclick = () => move(1);
    $('.del', el).onclick = () => remove(`Removed ${s.name || 'the section'}. Undo brings it back.`);
    renderFiles(files, s);
    renderImages(thumbs, s, 'images', text);
    return el;
  }

  function renderSections() {
    active = null;
    const all = cur.sections;
    $('#sections').replaceChildren(...all.map((s, i) => {
      const el = partElement(s,
        (by) => { all.splice(i + by, 0, all.splice(i, 1)[0]); renderSections(); changed(); },
        (message) => { all.splice(i, 1); renderSections(); changed(message); });
      el.dataset.s = i;
      $('.up', el).disabled = i === 0;
      $('.down', el).disabled = i === all.length - 1;
      return el;
    }));
    $$('#sections .text').forEach(grow);
  }

  // Puts the parts of a practical in their order, with the user's own headings among them.
  function renderParts() {
    active = null;
    $$('#sheet > .part').forEach((el) => el.remove());
    const end = $$('#sheet > .addrow').pop();
    for (const key of Docx.orderOf(cur)) {
      const s = cur.extra.find((x) => x.id === key);
      const el = s ? partElement(s, (by) => step(el, by), (message) => { cur.extra.splice(cur.extra.indexOf(s), 1); renderParts(); changed(message); }) : $(`#sheet > [data-s=${key}]`);
      if (s) el.dataset.s = key;
      end.before(el);
    }
    $$('#sheet .part .text').forEach(grow);
    renderRemoved();
  }

  // ---------- removing the college headings ----------
  const headingOf = (el) => $('h2 select', el)?.value || $('h2', el).textContent.replace(':', '').trim();
  const collegePart = (key) => $(`#sheet > section[data-s=${key}]`);
  const removedParts = () => Docx.orderOf(cur).filter((key) => Docx.isRemoved(cur, key));

  // Takes the removed headings off the page and lists them beside "Add heading", to bring them back.
  function renderRemoved() {
    $$('#sheet > section[data-s]').forEach((el) => { el.hidden = Docx.isRemoved(cur, el.dataset.s); });
    $$('.removed').forEach((box) => box.replaceChildren(...removedParts().map((key) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'btn small';
      b.textContent = `Bring back ${headingOf(collegePart(key))}`;
      b.onclick = () => {
        bringBack(key);
        collegePart(key).scrollIntoView({ block: 'center' });
        $('.grip', collegePart(key)).focus({ preventScroll: true });
      };
      return b;
    })));
  }
  function bringBack(key) {
    if (!Docx.isRemoved(cur, key)) return;
    cur.hidden = cur.hidden.filter((k) => k !== key);
    renderRemoved();
    $$('textarea', collegePart(key)).forEach(grow);
    changed();
  }
  function addRemove(el) {
    const key = el.dataset.s, b = document.createElement('button');
    b.type = 'button';
    b.className = 'x del';
    b.textContent = 'Remove';
    b.setAttribute('aria-label', `Remove ${headingOf(el)}`);
    b.onclick = () => {
      cur.hidden = [...cur.hidden, key];
      renderRemoved();
      changed(`Removed ${headingOf(el)}. Undo brings it back.`);
    };
    el.append(b);
  }

  // ---------- advanced mode: remembered on this device, for every document ----------
  function setAdvanced(on) {
    $('#advanced').checked = on;
    document.body.classList.toggle('advanced', on);
    try { localStorage.setItem('advanced', on ? '1' : ''); } catch { /* storage is blocked */ }
  }
  $('#advanced').onchange = (e) => setAdvanced(e.target.checked);
  try { setAdvanced(!!localStorage.getItem('advanced')); } catch { /* stays off */ }

  // ---------- space between the ruled lines of the conclusion ----------
  function renderLineSpace() {
    $('#ruled').hidden = !!(cur.conclusion || '').trim();
    const now = Docx.lineSpaceOf(cur);
    $('#lineSpace').textContent = now;
    $('#lineLess').disabled = now <= 1;
    $('#lineMore').disabled = now >= 3;
  }
  for (const [id, by] of [['#lineLess', -0.25], ['#lineMore', 0.25]]) {
    $(id).onclick = () => { cur.lineSpace = Docx.lineSpaceOf({ lineSpace: Docx.lineSpaceOf(cur) + by }); renderLineSpace(); changed(); };
  }

  // ---------- moving sections ----------
  const partsBeside = (el, removedToo) => [...el.parentElement.children].filter((c) => c.dataset.s !== undefined && (removedToo || !c.hidden));

  // Saves the order now on the page.
  function reordered(el) {
    const now = partsBeside(el, true).map((c) => c.dataset.s);
    if (isReport(cur)) {
      const was = cur.sections, at = now.indexOf(el.dataset.s);
      cur.sections = now.map((i) => was[i]);
      renderSections();
      el = $('#sections').children[at];
    } else cur.order = now;
    changed();
    return el;
  }
  // The neighbours move, never the section itself: taking it off the page would end the drag or the focus.
  function step(el, by) {
    const list = partsBeside(el), other = list[list.indexOf(el) + by];
    if (!other) return;
    if (by < 0) el.after(other); else el.before(other);
    el = reordered(el);
    el.scrollIntoView({ block: 'nearest' });
    return el;
  }

  function addGrip(el, name) {
    const grip = document.createElement('button');
    grip.type = 'button';
    grip.className = 'grip';
    grip.title = 'Drag to move';
    grip.innerHTML = '<svg viewBox="0 0 10 16" width="10" height="16" aria-hidden="true"><g fill="currentColor"><circle cx="2" cy="2" r="1.6"/><circle cx="8" cy="2" r="1.6"/><circle cx="2" cy="8" r="1.6"/><circle cx="8" cy="8" r="1.6"/><circle cx="2" cy="14" r="1.6"/><circle cx="8" cy="14" r="1.6"/></g></svg>';
    const label = () => grip.setAttribute('aria-label', `Move ${name()}. Drag, or press the up and down arrow keys`);
    label();
    grip.onfocus = label;
    grip.onkeydown = (e) => {
      const by = { ArrowUp: -1, ArrowDown: 1 }[e.key];
      if (!by) return;
      e.preventDefault();
      const moved = step(el, by);
      if (moved) $('.grip', moved).focus();
    };
    grip.onpointerdown = (e) => { if (!e.button) drag(e, el, grip); };
    el.append(grip);
  }

  // While a section is dragged the page folds up to its headings, so that nothing is far away.
  function drag(e, el, grip) {
    const sheet = el.closest('.sheet'), from = e.clientY, before = partsBeside(el).map((c) => c.dataset.s).join();
    let y = from, frame = 0;
    const middle = (c) => { const r = c.getBoundingClientRect(); return r.top + r.height / 2; };
    const place = () => {
      el.style.transform = '';
      for (;;) {
        const list = partsBeside(el), i = list.indexOf(el);
        if (i > 0 && y < middle(list[i - 1])) el.after(list[i - 1]);
        else if (i < list.length - 1 && y > middle(list[i + 1])) el.before(list[i + 1]);
        else break;
      }
      el.style.transform = `translateY(${y - middle(el)}px)`;
    };
    const tick = () => { // scrolls when the pointer is near the top or bottom of the screen
      const list = partsBeside(el), top = $('.bar').getBoundingClientRect().bottom + 70, bottom = innerHeight - 150;
      if (y < top && list[0].getBoundingClientRect().top < top) scrollBy(0, -7);
      else if (y > bottom && list[list.length - 1].getBoundingClientRect().bottom > bottom) scrollBy(0, 7);
      place();
      frame = requestAnimationFrame(tick);
    };
    const fold = () => {
      document.body.classList.add('arranging');
      sheet.classList.add('folded');
      el.classList.add('held');
      const to = scrollY + middle(el) - y; // keeps the heading under the finger
      if (to < 0) sheet.style.marginTop = `${-to}px`;
      scrollTo(0, Math.max(0, to));
      tick();
    };
    const move = (m) => { y = m.clientY; if (!frame && Math.abs(y - from) > 4) fold(); };
    const end = () => {
      grip.removeEventListener('pointermove', move);
      grip.removeEventListener('pointerup', end);
      grip.removeEventListener('pointercancel', end);
      if (!frame) return;
      cancelAnimationFrame(frame);
      document.body.classList.remove('arranging');
      sheet.classList.remove('folded');
      el.classList.remove('held');
      el.style.transform = sheet.style.marginTop = '';
      $$('textarea', sheet).forEach(grow);
      if (partsBeside(el).map((c) => c.dataset.s).join() !== before) el = reordered(el);
      scrollTo(0, scrollY + el.getBoundingClientRect().top - $('.bar').offsetHeight - 16);
    };
    e.preventDefault();
    grip.setPointerCapture(e.pointerId);
    grip.addEventListener('pointermove', move);
    grip.addEventListener('pointerup', end);
    grip.addEventListener('pointercancel', end);
  }

  // ---------- events ----------
  $$('[data-rich]').forEach(addTools);
  for (const key of OTHER_PICTURES) { // shows the pictures that were moved here
    const box = document.createElement('div');
    box.className = 'thumbs';
    box.dataset.pics = key;
    $(`#sheet [data-k=${key}]`).after(box);
  }
  $$('#sheet > [data-s]').forEach((el) => {
    const key = el.dataset.s;
    if (!['aim', 'output', 'faculty'].includes(key)) $('h2', el).after(belowBox(true, (below) => { cur.below = [...cur.below.filter((k) => k !== key), ...(below ? [key] : [])]; }));
    addRemove(el);
    addGrip(el, () => headingOf(el));
  });
  $$('[data-k]').forEach((el) => el.addEventListener('input', () => {
    if (el.dataset.k === 'layout') { changeLayout(el.value); show(cur); changed(); return; }
    cur[el.dataset.k] = el.type === 'checkbox' ? el.checked : el.value;
    if (el.dataset.k === 'compact' || el.dataset.k === 'beside') show(cur);
    if (el.dataset.k === 'conclusion') renderLineSpace();
    grow(el);
    changed();
  }));
  const toPractical = (files, key) => {
    bringBack(key === 'images' ? 'output' : 'theory'); // a picture must not go to a heading that is not printed
    return addImages(files, $(`#${key}`), cur, key, key === 'theoryImages' ? $('[data-k=theory]') : undefined);
  };
  $$('[data-pick]').forEach((el) => el.addEventListener('change', async () => { await toPractical([...el.files], el.dataset.pick); el.value = ''; }));
  $('#addFile').onclick = () => addFile($('#files'), cur, true);
  $('#loadCode').onchange = (e) => loadCode(e.target, $('#files'), cur, true);
  $('#addMember').onclick = () => { cur.members.push({ roll: '', name: '' }); renderMembers(); changed(); $('.member:last-child input').focus(); };
  $('#addSection').onclick = () => { cur.sections.push(section('')); renderSections(); changed(); $('.part:last-child .name').focus(); };
  $$('.addHeading').forEach((b) => {
    b.onclick = () => { // goes above the conclusion, ready to be named and moved
      const s = ownHeading(''), order = Docx.orderOf(cur);
      order.splice(order.indexOf('conclusion'), 0, s.id);
      cur.extra.push(s);
      cur.order = order;
      renderParts();
      changed();
      $(`#sheet > [data-s="${s.id}"] .name`).focus();
    };
  });
  $('#new').onclick = async () => {
    if (timer) await save();
    const p = create(cur.kind || 'practical', cur);
    all.push(p);
    backToEditing();
    show(p);
    menu(false);
    $(isReport(p) ? '#reportSheet [data-k=title]' : '[data-k=expNo]').focus();
  };
  const switchKind = (kind) => async () => { if (isReport(cur) === (kind === 'report')) return; if (timer) await save(); openKind(kind); };
  $('#kindPractical').onclick = switchKind('practical');
  $('#kindReport').onclick = switchKind('report');

  function takePictures(pics, target) {
    if (!isReport(cur) && !(active && target?.closest?.('.part'))) return toPractical(pics, target?.matches?.('[data-k=theory]') ? 'theoryImages' : 'images');
    if (active) return active(pics);
    status('Click inside a section first, then paste the picture.');
  }
  document.addEventListener('paste', (e) => {
    if ($('#paste').open) return;
    const pics = [...e.clipboardData.files].filter((f) => f.type.startsWith('image/'));
    // Copying from Word puts both text and a picture on the clipboard: inside a text box, the text wins.
    if (!pics.length || (e.target.matches?.('textarea, input') && e.clipboardData.getData('text/plain'))) return;
    e.preventDefault();
    takePictures(pics, e.target);
  });
  const hasFiles = (e) => e.dataTransfer.types.includes('Files');
  $$('.sheet').forEach((sheet) => {
    sheet.addEventListener('dragover', (e) => { if (hasFiles(e)) { e.preventDefault(); sheet.classList.add('dropping'); } });
    sheet.addEventListener('dragleave', () => sheet.classList.remove('dropping'));
    sheet.addEventListener('drop', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      sheet.classList.remove('dropping');
      const part = e.target.closest?.('.part');
      if (part) part.dispatchEvent(new Event('focusin'));
      takeFiles([...e.dataTransfer.files], part);
    });
  });
  const isText = (f) => /\.(txt|md|markdown)$/i.test(f.name);
  function takeFiles(files, target) {
    const pics = files.filter((f) => f.type.startsWith('image/')), texts = files.filter(isText);
    if (texts.length) importFiles(texts);
    if (pics.length) takePictures(pics, target);
  }
  // Beside the sheet the browser would open the file and leave the app.
  document.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  document.addEventListener('drop', (e) => { if (hasFiles(e) && !e.defaultPrevented) { e.preventDefault(); if (cur && !$('dialog[open]')) takeFiles([...e.dataTransfer.files]); } }); // `cur` is empty until the saved work is open

  // ---------- phone: the list and the text sizes open on demand ----------
  function menu(open) {
    document.body.classList.toggle('menu', open);
    $('#shade').hidden = !open;
    $('#menu').setAttribute('aria-expanded', open);
  }
  $('#menu').onclick = () => menu(!document.body.classList.contains('menu'));
  $('#shade').onclick = () => menu(false);
  addEventListener('keydown', (e) => { if (e.key === 'Escape') menu(false); });
  document.addEventListener('pointerdown', (e) => { if (!e.target.closest('#textSizes') && WIDE.matches) $('#textSizes').open = false; });
  $('#options').onclick = () => { const open = $('#sizes').classList.toggle('open'); $('#options').setAttribute('aria-expanded', open); };

  // ---------- paste everything at once ----------
  const NAMES = { expNo: 'Number', title: 'Title', aim: 'Aim', objective: 'Learning Objective', tools: 'Tools', theory: 'Theory', applications: 'Applications', procedure: 'Procedure', files: 'Code', result: 'Result', lo: 'Learning Outcomes', co: 'Course Outcomes', conclusion: 'Conclusion', viva: 'Viva Questions' };
  const COVER = { title: 'Title', className: 'Class', group: 'Group', faculty: 'Faculty', year: 'Year', members: 'Team' };
  const count = (n) => `${n} file${n > 1 ? 's' : ''}`;
  let parsed = {};
  $('#openPaste').onclick = () => {
    const report = isReport(cur);
    $('#pasteTitle').textContent = report ? 'Paste whole report' : 'Paste whole practical';
    $('#pasteHeads').textContent = report ? 'Abstract, Introduction, Methodology and References' : 'Aim, Theory, Code and Viva Questions';
    $('#pasteText').placeholder = report
      ? 'Topic: E-Learning Progress Tracker\n\nAbstract\nThis project…\n\nIntroduction\n2.1 Background\nOnline learning…\n\nReferences\n1. …'
      : 'Experiment 7 – Session handling\n\nAim: To write a…\n\nTheory:\nHTTP is a stateless protocol…\n\nCode:\n1. index.jsp\n…';
    $('#pasteText').value = '';
    $('#pasteText').dispatchEvent(new Event('input'));
    $('#paste').returnValue = '';
    $('#paste').showModal();
    $('#pasteText').focus();
  };
  const read = (text, p) => (isReport(p) ? Parse.parseReport(text) : Parse.parsePractical(text, (p.extra || []).map((s) => s.name)));
  const foundIn = (parsed, report) => (report
      ? [...Object.keys(COVER).filter((k) => parsed[k]).map((k) => COVER[k]), ...parsed.sections.map((s) => (s.files ? `${s.name} (${count(s.files.length)})` : s.name))]
      : [...Object.keys(NAMES).filter((k) => Docx.typedIn(parsed, k)).map((k) => (k === 'files' ? `Code (${count(parsed.files.length)})` : NAMES[k])), ...(parsed.extra || []).map((s) => s.name)]);
  $('#pasteText').oninput = (e) => {
    const report = isReport(cur);
    parsed = read(e.target.value, cur);
    const found = foundIn(parsed, report);
    const out = report ? [] : removedParts().filter((k) => Docx.typedIn(parsed, k === 'code' ? 'files' : k)).map((k) => headingOf(collegePart(k)));
    $('#pasteOk').disabled = !found.length;
    $('#pasteFound').textContent = found.length ? `Found: ${found.join(', ')}${out.length ? `. Filled in but not printed, because you removed the heading: ${out.join(', ')}` : ''}` : e.target.value.trim() ? `No headings found. Put each heading, such as "${report ? 'Abstract' : 'Theory:'}", on its own line.` : '';
  };
  $('#paste').addEventListener('close', () => {
    if ($('#paste').returnValue !== 'ok') return;
    fill(parsed);
    show(cur);
    changed('Filled in. Undo takes it back.');
  });
  function fill(parsed) { // into the open document
    if (isReport(cur)) {
      const { sections, ...cover } = parsed;
      Object.assign(cur, cover);
      const key = (s) => s.name.toLowerCase().replace(/\(.*\)/, '').replace(/&/g, 'and').replace(/[^a-z]/g, '').replace(/s$/, '').replace('abstraction', 'abstract');
      let at = 0;
      for (const s of sections) {
        const i = cur.sections.findIndex((x) => key(x) === key(s));
        if (i >= 0) { Object.assign(cur.sections[i], s); at = i + 1; } else cur.sections.splice(at++, 0, { ...section(s.name), ...s });
      }
    } else {
      const { extra = [], ...rest } = parsed;
      Object.assign(cur, rest);
      const order = Docx.orderOf(cur), ids = {};
      for (const { name, key, after, text } of extra) {
        let s = cur.extra.find((x) => x.name.trim().toLowerCase() === name.toLowerCase());
        if (!s) {
          cur.extra.push(s = ownHeading(name));
          order.splice(after ? order.indexOf(ids[after] || after) + 1 : 0, 0, s.id);
        }
        ids[key] = s.id;
        s.text = text;
      }
      cur.order = order;
    }
  }

  // ---------- filling everything from text files ----------
  async function textOf(file) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const wide = { '255,254': 'utf-16le', '254,255': 'utf-16be' }[bytes.slice(0, 2).join()]; // some versions of Notepad
    let text;
    try { text = new TextDecoder(wide || 'utf-8', { fatal: true }).decode(bytes); } catch { text = new TextDecoder('windows-1252').decode(bytes); }
    return text.includes('\0') ? '' : text; // not a text file, whatever its name says
  }
  // Nothing written yet. A title and number may be there already.
  const isBlank = (p) => (isReport(p) ? !p.sections.some(Docx.hasContent)
    : !['aim', 'objective', 'tools', 'theory', 'applications', 'procedure', 'result', 'lo', 'co', 'conclusion', 'viva'].some((k) => Docx.typedIn(p, k).trim())
      && !(p.files || []).some((f) => (f.code || '').trim()) && !(p.extra || []).some(Docx.hasContent) && !Docx.PICTURE_PARTS.some((k) => Docx.picturesOf(p, k).length));
  // The same practical or report, going by its number or title.
  const isSame = (p, parsed) => (isReport(p) ? !!parsed.title && p.title.trim().toLowerCase() === parsed.title.trim().toLowerCase() : !!parsed.expNo && +p.expNo === +parsed.expNo);
  const unnamed = (p) => !(isReport(p) ? p.title : p.expNo || '').trim();

  // Fills the open document if that is empty or the same one, and otherwise a new one, so nothing is lost.
  // Says what it did, or nothing if the text has no headings.
  async function importText(text, source) {
    const kind = Parse.kindOf(text) || cur.kind || 'practical';
    const like = isReport(cur) === (kind === 'report') ? cur : all.find((p) => isReport(p) === (kind === 'report')) || create(kind);
    let parsed = read(text, like);
    const found = foundIn(parsed, kind === 'report');
    if (!text || !found.length) return '';
    const fits = (p) => isReport(p) === (kind === 'report') && (isSame(p, parsed) || (isBlank(p) && (unnamed(p) || !(kind === 'report' ? parsed.title : parsed.expNo))));
    if (timer) await save();
    let p = fits(cur) ? cur : all.find((x) => isBlank(x) && fits(x));
    const fresh = !p;
    if (fresh) all.push(p = create(kind, like));
    if (p !== cur) show(p);
    parsed = read(text, cur); // again, now that its own headings are known
    fill(parsed);
    const out = kind === 'report' ? [] : removedParts().filter((k) => Docx.typedIn(parsed, k === 'code' ? 'files' : k));
    const note = `Filled ${found.length} parts from ${source}${fresh ? ` into a new ${kind}` : ''}. Undo takes it back.${out.length ? ` Not printed, because you removed the heading: ${out.map((k) => headingOf(collegePart(k))).join(', ')}.` : ''}`;
    show(cur);
    changed(note);
    backToEditing();
    scrollTo(0, 0);
    return note;
  }
  async function importFiles(files) {
    const failed = [], filled = [];
    for (const f of files) {
      const note = await importText(await textOf(f).catch(() => ''), f.name);
      if (note) filled.push(note); else failed.push(f.name);
    }
    if (!failed.length) { if (filled.length > 1) changed(`Filled ${filled.length} documents, one for each file.`); return; }
    if (timer) await save();
    status(`Found no headings in ${failed.join(', ')}. Choose the .txt file from your AI chat, with headings such as "Theory:" on their own line.${filled.length ? ` ${filled.pop()}` : ''}`);
  }
  // The same from the text box of Advanced mode.
  $('#textContent').oninput = (e) => {
    const text = e.target.value, kind = Parse.kindOf(text) || cur.kind || 'practical', report = kind === 'report';
    const found = foundIn(read(text, report === isReport(cur) ? cur : { kind }), report);
    $('#useText').disabled = !found.length;
    $('#textFound').textContent = found.length ? `Found a ${kind}: ${found.join(', ')}` : text.trim() ? 'No headings found. Put each heading, such as "Theory:", on its own line.' : '';
  };
  $('#useText').onclick = async () => {
    const box = $('#textContent');
    if (!await importText(box.value, 'your text')) return;
    box.value = '';
    box.dispatchEvent(new Event('input'));
  };
  $('#importHere').onclick = () => $('#importFile').click();
  $('#import').onclick = () => $('#importFile').click();
  $('#importFile').onchange = async (e) => { const files = [...e.target.files]; e.target.value = ''; await importFiles(files); };

  // ---------- preview ----------
  const WIDE = matchMedia('(min-width: 1180px)'); // room for the editor and the pages next to each other
  let tab = 'edit'; // or 'both' or 'preview'
  let home = 'edit'; // the view with the editor that was used last
  let drawing;
  let took = 0; // ms the last drawing needed
  let pageWidth = 816;
  let counting;
  const plainBy = new Map(); // document id -> pages without "Fewer pages", as last counted
  async function draw() { // resolves to true once the pages on screen are up to date
    clearTimeout(drawing);
    clearTimeout(counting);
    const start = performance.now(), p = cur, at = cur.updated;
    try {
      const made = await Preview.render($('#pages'), cur, TEMPLATE);
      if (!made) return false;
      pageWidth = made.width;
      took = performance.now() - start;
      zoom();
      if (tab === 'both') follow();
      const { picture, codeSize, rules } = made.step;
      const smaller = [picture && 'smaller pictures', codeSize && codeSize < Docx.sizesOf(cur).codeSize && `code at ${codeSize} pt`, rules && rules < 1.5 && 'closer ruled lines'].filter(Boolean).join(' and ');
      const say = (saved) => { $('#pageCount').textContent = `${made.count} page${made.count > 1 ? 's' : ''}${saved > 0 ? ` instead of ${made.count + saved}` : ''}${smaller ? `, saving space with ${smaller}` : ''}${p.clean ? `, spread out to fill ${made.count > 1 ? 'them' : 'it'}` : ''}. ${WIDE.matches ? 'Click' : 'Tap'} anything to edit it.`; };
      say(p.compact ? (plainBy.get(p.id) || 0) - made.count : 0);
      // Once nothing changes for a moment, see how many pages there would be without "Fewer pages".
      if (p.compact) counting = setTimeout(async () => {
        if (p !== cur || at !== p.updated) return;
        const plain = await Preview.count({ ...p, compact: false }, TEMPLATE).catch(() => 0);
        if (p !== cur || at !== p.updated) return;
        plainBy.set(p.id, plain);
        say(plain - made.count);
      }, 900);
      else plainBy.delete(p.id);
      return true;
    } catch (e) {
      $('#pageCount').textContent = `Could not draw the preview: ${e.message}`;
      return false;
    }
  }
  const zoom = () => { const w = $('#pages').clientWidth; if (w) $('#pages').style.setProperty('--zoom', Math.min(1, w / pageWidth)); };
  addEventListener('resize', () => { zoom(); if (tab !== 'preview') $$('.sheet textarea').forEach(grow); });

  function setTab(name) {
    if (name === 'both' && !WIDE.matches) name = 'edit';
    tab = name;
    if (name !== 'preview') home = name;
    const report = isReport(cur);
    document.body.classList.toggle('both', name === 'both');
    $('#sheet').hidden = name === 'preview' || report;
    $('#reportSheet').hidden = name === 'preview' || !report;
    $('#preview').hidden = name === 'edit';
    for (const [id, view] of TABS) {
      $(id).setAttribute('aria-selected', name === view);
      $(id).tabIndex = name === view ? 0 : -1;
    }
    if (name !== 'preview') $$('.sheet textarea').forEach(grow); // text boxes cannot be measured while hidden
    if (name !== 'edit') zoom();
  }
  const TABS = [['#tabEdit', 'edit'], ['#tabBoth', 'both'], ['#tabPreview', 'preview']];
  const backToEditing = () => { if (tab === 'preview') setTab(home); };
  for (const [id, view] of TABS) {
    $(id).onclick = () => {
      setTab(view);
      if (view === 'preview') scrollTo(0, 0);
      if (view !== 'edit') draw();
      if (WIDE.matches && view !== 'preview') try { localStorage.setItem('view', view); } catch { /* storage is blocked */ }
    };
  }
  $('[role=tablist]').addEventListener('keydown', (e) => {
    const by = { ArrowLeft: -1, ArrowRight: 1 }[e.key];
    if (!by) return;
    const list = TABS.map(([id]) => $(id)).filter((b) => b.offsetParent);
    const next = list[(list.indexOf(e.target) + by + list.length) % list.length];
    next.click();
    next.focus();
  });
  // Side by side is the usual view where there is room, unless Edit was chosen before.
  const usualView = () => { let view; try { view = localStorage.getItem('view'); } catch { /* storage is blocked */ } return WIDE.matches && view !== 'edit' ? 'both' : 'edit'; };
  WIDE.addEventListener('change', () => { if (cur && tab !== 'preview') { setTab(usualView()); if (tab === 'both') draw(); } });
  new ResizeObserver(([e]) => document.documentElement.style.setProperty('--bar', `${e.target.offsetHeight}px`)).observe($('.bar'));

  // ---------- the page and the box it was typed in ----------
  // Text as printed and as typed, made alike: no marks for bold, bullets, numbers or tables.
  const bare = (s) => s.replace(/^\s*(#{1,6}\s|[-*•]\s|\d{1,3}[.)]\s)/, '').replace(/[*`|\u200B]/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
  const printed = (el) => { const c = el.cloneNode(true); $$('.mark', c).forEach((m) => m.remove()); return bare(c.textContent); };
  const alike = (a, b) => (a === b ? 2 : a.length > 2 && b.length > 2 && (a.includes(b) || b.includes(a)) ? 1 : 0);
  const formPart = (part) => ({ title: $('.titleblock'), cover: $('.cover'), contents: $('[data-k=contents]').closest('label') }[part] ||
    (isReport(cur) ? $(`#sections > [data-s="${part.slice(1)}"]`) : collegeOrOwn(part)));

  // From the page to the editor.
  $('#pages').addEventListener('click', (e) => {
    const block = e.target.closest('[data-part]');
    if (!block || String(getSelection())) return; // selecting text to copy is not a click
    const box = formPart(block.dataset.part);
    if (!box || dragged) { dragged = false; return; }
    const picked = e.target.matches('img') && document.body.classList.contains('advanced') && pictureOnPage(e.target);
    if (picked) { editPicture(picked); return; }
    backToEditing();
    if (e.target.matches('img')) {
      const n = $$('#pages .dp img').filter((i) => i.closest('[data-part]').dataset.part === block.dataset.part).indexOf(e.target);
      ($$('.thumbs figure', box)[n] || box).scrollIntoView({ block: 'center' });
      return;
    }
    if (block.dataset.line && !e.target.closest('td:not(.cols td)')) { // the page knows the line
      const t = $(`textarea[data-k=${isReport(cur) || ownPart(block.dataset.part) ? 'none' : block.dataset.part}], .text`, box);
      if (t && t.offsetParent) {
        const end = t.value.split('\n').slice(0, +block.dataset.line + 1).join('\n').length;
        t.focus({ preventScroll: true });
        t.setSelectionRange(end, end);
        showLine(t, +block.dataset.line);
        return;
      }
    }
    const want = printed(e.target.closest('td:not(.cols td)') || block);
    // the same line can be there many times, as in code: count which one this is
    const nth = $$(`#pages .dp[data-part="${block.dataset.part}"]`).filter((x) => printed(x) === want).indexOf(block);
    const lines = $$('textarea, input:not([type=checkbox]):not([type=file])', box).filter((t) => t.offsetParent)
      .flatMap((t) => t.value.split('\n').map((l, i) => ({ t, i, like: alike(bare(l), want) })));
    const exact = lines.filter((l) => l.like === 2), hit = want && (exact[Math.max(0, nth)] || exact[0] || lines.find((l) => l.like));
    const t = hit ? hit.t : $$('textarea, input:not([type=checkbox]):not([type=file])', box).find((x) => x.offsetParent);
    if (!t) { box.scrollIntoView({ block: 'center' }); return; }
    t.focus({ preventScroll: true });
    const end = t.value.split('\n').slice(0, (hit ? hit.i : 0) + 1).join('\n').length;
    if (t.matches('textarea')) t.setSelectionRange(end, end);
    if (t.matches('textarea') && t.closest('.file, .part, [data-s]')) showLine(t, hit ? hit.i : 0); else t.scrollIntoView({ block: 'center' });
  });

  // ---------- advanced: pictures are moved and resized on the page itself, with a mouse or pen ----------
  let dragged = false; // the click that ends a drag is not a click
  function pictureOnPage(el) {
    const bytes = Preview.bytesIn(el);
    return bytes && pictureParts().flatMap((part) => placeOf(part).list).find((p) => p.bytes === bytes);
  }
  // The gap between two lines of the document that is nearest to a point on the screen.
  function gapAt(x, y) {
    const parts = pictureParts();
    let best, least = Infinity;
    for (const el of $$('#pages [data-part]')) {
      if (!parts.includes(el.dataset.part)) continue;
      const r = el.getBoundingClientRect();
      const away = Math.max(r.top - y, y - r.bottom, 0) + Math.max(r.left - x, x - r.right, 0) * 2;
      if (away < least) { least = away; best = { el, r }; }
    }
    if (!best || least > 120) return null;
    const { el, r } = best, { part, line, end } = el.dataset;
    if (line === undefined) { // a heading, or something without a place in the text
      const text = placeOf(part).owner, first = $$(`#pages [data-part="${part}"]`)[0] === el;
      return { part, line: first ? 0 : text ? (text[placeOf(part).key] || '').split('\n').length : placeOf(part).list.length, y: r.bottom, r };
    }
    const pics = $$('img', el);
    if (pics.length && y > r.top && y < r.bottom) { // beside a picture: they will share its row
      const boxes = pics.map((p) => p.getBoundingClientRect());
      const left = boxes.filter((b) => b.left + b.width / 2 < x).length;
      const over = boxes.length === 1 && x > boxes[0].left + boxes[0].width * 0.3 && x < boxes[0].right - boxes[0].width * 0.3; // the middle of a lone one: above or below it
      if (!over) {
        const b = boxes[Math.min(left, pics.length - 1)];
        return { part, line: Math.min(+line + left, +end + 1), x: left < pics.length ? b.left : b.right, r, row: pics };
      }
    }
    const above = y < r.top + r.height / 2;
    return { part, line: above ? +line : +end + 1, y: above ? r.top : r.bottom, r };
  }
  $('#pages').addEventListener('dragstart', (e) => e.preventDefault());
  $('#pages').addEventListener('pointerover', (e) => {
    const el = e.target;
    if (e.pointerType === 'touch' || !document.body.classList.contains('advanced') || !el.matches('.dp img') || !pictureOnPage(el)) return;
    $$('#pages .sizer').forEach((s) => s.remove());
    const grip = document.createElement('span');
    grip.className = 'sizer';
    grip.title = 'Drag to resize';
    grip.style.left = `${el.offsetLeft + el.offsetWidth}px`;
    grip.style.top = `${el.offsetTop + el.offsetHeight}px`;
    el.parentElement.append(grip);
    grip.onpointerdown = (down) => resizeOnPage(down, el, grip);
  });
  $('#pages').addEventListener('pointerout', (e) => {
    if (e.buttons || (e.relatedTarget && e.relatedTarget.closest?.('.dp') === e.target.closest('.dp'))) return;
    $$('#pages .sizer').forEach((s) => s.remove());
  });
  // Follows the pointer until it is let go. `done(moved)` runs at the end; Escape gives up.
  function track(down, el, move, done) {
    down.preventDefault();
    let moved = false;
    const go = (e) => {
      if (!moved && Math.hypot(e.clientX - down.clientX, e.clientY - down.clientY) < 5) return;
      if (!moved) { moved = true; clearTimeout(drawing); }
      move(e);
    };
    const stop = (ok) => {
      removeEventListener('pointermove', go);
      removeEventListener('pointerup', up);
      removeEventListener('pointercancel', no);
      removeEventListener('keydown', esc);
      if (moved) { dragged = true; setTimeout(() => { dragged = false; }, 50); }
      done(moved && ok);
    };
    const up = () => stop(true), no = () => stop(false), esc = (e) => { if (e.key === 'Escape') stop(false); };
    addEventListener('pointermove', go);
    addEventListener('pointerup', up);
    addEventListener('pointercancel', no);
    addEventListener('keydown', esc);
  }
  function resizeOnPage(down, el, grip) {
    down.stopPropagation();
    const img = pictureOnPage(el), row = el.parentElement, was = el.offsetWidth, ratio = el.offsetHeight / was;
    const scale = el.getBoundingClientRect().width / was;
    const both = getComputedStyle(row).textAlign === 'center' && $$('img', row).length === 1 ? 2 : 1; // grows to both sides
    let share = 0;
    track(down, el, (e) => {
      share = Math.min(1, Math.max(0.1, (was + both * (e.clientX - down.clientX) / scale) / row.offsetWidth));
      el.style.width = `${share * row.offsetWidth}px`;
      el.style.height = `${share * row.offsetWidth * ratio}px`;
      grip.style.left = `${el.offsetLeft + el.offsetWidth}px`;
      grip.style.top = `${el.offsetTop + el.offsetHeight}px`;
    }, (ok) => {
      if (!ok || !share) { if (share) draw(); return; }
      replacePicture(img, { ...img, size: undefined, width: Math.round(share * 100) / 100 });
      refresh('Picture resized. Undo takes it back.');
    });
  }
  $('#pages').addEventListener('pointerdown', (down) => {
    const el = down.target;
    if (down.button || down.pointerType === 'touch' || !document.body.classList.contains('advanced') || !el.matches('.dp img')) return;
    const img = pictureOnPage(el);
    if (!img) return;
    const r = el.getBoundingClientRect(), ghost = el.cloneNode(), mark = document.createElement('div');
    ghost.className = 'ghost';
    ghost.style.cssText = `width:${r.width}px;height:${r.height}px`;
    mark.className = 'dropmark';
    let gap, align;
    const rowWidth = el.parentElement.offsetWidth;
    track(down, el, (e) => {
      if (!ghost.isConnected) { document.body.append(ghost, mark); document.body.classList.add('placing'); }
      ghost.style.transform = `translate(${r.left + e.clientX - down.clientX}px, ${r.top + e.clientY - down.clientY}px)`;
      const pane = $('#preview').getBoundingClientRect();
      if (tab === 'both') { if (e.clientY < pane.top + 40) $('#preview').scrollBy(0, -24); else if (e.clientY > innerHeight - 40) $('#preview').scrollBy(0, 24); }
      else if (e.clientY < $('.bar').offsetHeight + 40) scrollBy(0, -24); else if (e.clientY > innerHeight - 40) scrollBy(0, 24);
      gap = gapAt(e.clientX, e.clientY);
      mark.hidden = !gap;
      if (!gap) return;
      const page = el.closest('.page') || $('#pages .page'), p = page.getBoundingClientRect(), middle = (r.left + r.width / 2 + e.clientX - down.clientX - p.left) / p.width;
      align = r.width > p.width * 0.7 || (middle > 0.36 && middle < 0.64) ? undefined : middle < 0.5 ? 'left' : 'right';
      if (gap.x !== undefined) Object.assign(mark.style, { left: `${gap.x - 2}px`, top: `${gap.r.top}px`, width: '4px', height: `${gap.r.height}px` });
      else {
        const w = p.width * 0.8, left = p.left + p.width * 0.1;
        Object.assign(mark.style, { left: `${align === 'right' ? left + w * 0.6 : align === 'left' ? left : left + (r.width > p.width * 0.7 ? 0 : w * 0.3)}px`, top: `${gap.y - 2}px`, width: `${w * (r.width > p.width * 0.7 ? 1 : 0.4)}px`, height: '4px' });
      }
    }, (ok) => {
      ghost.remove(); mark.remove();
      document.body.classList.remove('placing');
      if (!ok || !gap) return;
      let next = gap.x === undefined ? { ...img, align } : img;
      const others = (gap.row || []).map((p) => [pictureOnPage(p), p.offsetWidth / p.parentElement.offsetWidth]).filter(([p]) => p && p !== img);
      if (others.length && others.length === gap.row.length) { // new in this row: make them all fit
        const mine = el.offsetWidth / rowWidth, all = others.reduce((sum, [, w]) => sum + w, mine);
        const sized = (p, w) => ({ ...p, size: undefined, width: Math.max(0.1, Math.floor(100 * w / Math.max(1, all)) / 100) });
        next = { ...sized(img, mine), align: others[0][0].align };
        for (const [p, w] of others) replacePicture(p, sized(p, w));
      }
      replacePicture(img, next);
      movePicture(next, gap.part, gap.line);
      refresh(`Moved to ${partName(gap.part)}. Undo takes it back.`);
    });
  });

  // From the editor to the page: keeps the line being typed in sight.
  function follow() {
    const t = document.activeElement, box = t && t.closest('.titleblock, .cover, #sheet > [data-s], #sections > [data-s], #members');
    if (!box || tab !== 'both') return;
    const part = box.matches('.titleblock') ? 'title' : box.matches('.cover, #members') ? 'cover' : isReport(cur) ? `s${box.dataset.s}` : box.dataset.s;
    const blocks = $$(`#pages [data-part="${part}"]`);
    if (!blocks.length) return;
    let el = blocks[0];
    if (t.matches('textarea')) {
      const above = t.value.slice(0, t.selectionStart).split('\n').map(bare), now = bare(t.value.split('\n')[above.length - 1]);
      if (now) {
        const same2 = blocks.filter((b) => printed(b) === now);
        el = same2[above.slice(0, -1).filter((l) => l === now).length] || blocks.find((b) => alike(printed(b), now)) || el;
      }
    }
    const pane = $('#preview').getBoundingClientRect(), r = el.getBoundingClientRect();
    if (r.top < pane.top + 10 || r.bottom > Math.min(pane.bottom, innerHeight) - 10) $('#preview').scrollBy(0, r.top - pane.top - pane.height / 3);
  }
  let following;
  for (const type of ['focusin', 'keyup', 'click']) {
    $$('.sheet').forEach((s) => s.addEventListener(type, () => { clearTimeout(following); following = setTimeout(follow, 80); }));
  }

  $('#undo').onclick = () => travel(true);
  $('#redo').onclick = () => travel(false);
  for (const id of ['#undo', '#redo']) $(id).onpointerdown = (e) => e.preventDefault(); // keeps the cursor where it is
  for (const type of ['pointerdown', 'focusout', 'paste', 'drop']) document.addEventListener(type, () => finishTyping(), true);
  document.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || $('dialog[open]')) return;
    const key = e.key.toLowerCase();
    if (key !== 'z' && key !== 'y') return;
    e.preventDefault();
    travel(key === 'z' && !e.shiftKey);
  });
  $('#resetSizes').onclick = () => {
    const sizes = Docx.defaultSizes(cur);
    Object.assign(cur, sizes);
    Object.keys(sizes).forEach((k) => { $(`[data-k=${k}]`).value = cur[k]; });
    changed();
  };

  // ---------- export ----------
  const trim = (k) => String(cur[k] || '').trim();
  const exportName = () => (isReport(cur) ? `${trim('title')} - Report` : `EXP ${trim('expNo')}${trim('subject') ? ` - ${trim('subject')}` : ''}`).replace(/[\\/:*?"<>|]/g, '-');
  function ready() {
    const report = isReport(cur);
    const missing = !report && !trim('expNo') ? 'expNo' : !trim('title') ? 'title' : null;
    if (!missing) return true;
    backToEditing();
    status(report ? 'Add the project title first.' : 'Add the experiment number and title first.');
    $(`${report ? '#reportSheet' : '#sheet'} [data-k=${missing}]`).focus();
    return false;
  }
  function leftOut() {
    let empty;
    if (isReport(cur)) empty = cur.sections.filter((s) => !Docx.hasContent(s)).map((s) => s.name || 'unnamed section');
    else {
      const has = (k) => (k === 'files' ? cur.files.some((f) => f.code.trim()) : k === 'images' ? cur.images.length : Docx.typedIn(cur, k).trim());
      empty = Object.entries({ aim: 'Aim', objective: 'Learning Objective', tools: 'Tools', theory: 'Theory', files: cur.codeLabel, images: 'Output', result: 'Result', lo: 'Learning Outcomes', co: 'Course Outcomes', viva: 'Viva Questions' }).filter(([k]) => !has(k) && !Docx.isRemoved(cur, { files: 'code', images: 'output' }[k] || k)).map(([, v]) => v);
    }
    return empty.length ? ` Left out because empty: ${empty.join(', ')}.` : '';
  }
  function give(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    status(`Downloaded ${name}.${leftOut()}`);
  }
  // Runs one export at a time and reports what went wrong, if anything.
  const exporter = (what, work) => async () => {
    if (!ready()) return;
    const buttons = [$('#pdf'), $('#download'), $('#share')];
    buttons.forEach((b) => { b.disabled = true; });
    try {
      if (timer) await save();
      status(`Making the ${what}…`);
      await work();
    } catch (e) {
      status(`Could not make the ${what}: ${e.message}`);
    } finally { buttons.forEach((b) => { b.disabled = false; }); }
  };

  const make = {
    async pdf() {
      if (tab === 'edit') setTab('preview');
      if (!await draw()) throw new Error('the preview was still changing, try again');
      return [await Pdf.build($$('#pages .page'), exportName()), `${exportName()}.pdf`];
    },
    async docx() {
      const { refs, step } = await Preview.plan(cur, TEMPLATE);
      return [new Blob([Docx.buildDocx(cur, TEMPLATE, refs, step)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), `${exportName()}.docx`];
    },
  };
  $('#pdf').onclick = exporter('PDF', async () => give(...await make.pdf()));
  $('#download').onclick = exporter('Word file', async () => give(...await make.docx()));

  // ---------- share2.me ----------
  // The site takes no files from other websites, so this saves the file and opens the right page there; the file is chosen on that page.
  // The file is made as soon as the window opens: a browser only opens a new tab straight from a click.
  const share = { as: 'pdf', file: null, turn: 0 };
  // Safari on iPhone and iPad asks before it saves, and a new tab would hide that question
  const asksToSave = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const shareCode = () => $('#shareCode').value.trim().toUpperCase();
  function shareLinks() {
    const code = shareCode(), numbers = /^\d+$/.test(code), odd = /[^A-Z0-9]/.test(code);
    const able = { shareGet: !!share.file, shareTo: !!share.file && !!code && !numbers && !odd };
    Object.entries(able).forEach(([id, on]) => { $(`#${id}`).setAttribute('aria-disabled', !on); });
    $('#shareTo').href = `https://share2.me/g2p/${encodeURIComponent(code)}`;
    $('#shareWrong').textContent = numbers ? 'A code with only numbers is for getting a file from someone. To send yours, use Get a code.' : odd ? 'A code has only letters and numbers.' : '';
  }
  async function prepare() {
    const turn = ++share.turn;
    share.file = null;
    $('#shareNext').hidden = true;
    $$('#shareBox [data-as]').forEach((b) => b.setAttribute('aria-pressed', b.dataset.as === share.as));
    $('#shareState').textContent = 'Making the file…';
    shareLinks();
    try {
      if (timer) await save();
      const file = await make[share.as]();
      if (turn !== share.turn) return;
      share.file = file;
      $('#shareState').textContent = `${file[1]} is ready.${navigator.onLine ? '' : ' You are offline, and share2.me needs internet.'}`;
    } catch (e) {
      if (turn === share.turn) $('#shareState').textContent = `Could not make the file: ${e.message}`;
    }
    shareLinks();
  }
  $('#share').onclick = () => {
    if (!ready()) return;
    $('#shareCode').value = ''; // codes change every time, and an old one could send the file to the wrong place
    $('#shareBox').showModal();
    prepare();
  };
  $('#shareBox').addEventListener('close', () => { share.turn++; share.file = null; });
  $$('#shareBox [data-as]').forEach((b) => { b.onclick = () => { if (share.as !== b.dataset.as || !share.file) { share.as = b.dataset.as; prepare(); } }; });
  $('#shareCode').oninput = shareLinks;
  $('#shareCode').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('#shareTo').click(); } }; // not Close, the form's own button
  $$('#shareGet, #shareTo').forEach((link) => {
    link.onclick = (e) => {
      if (link.getAttribute('aria-disabled') === 'true') { e.preventDefault(); if (link.id === 'shareTo' && !shareCode()) $('#shareCode').focus(); return; }
      const [blob, name] = share.file, code = link.id === 'shareTo' && shareCode();
      give(blob, name);
      const steps = document.createElement('ol'), step = (...parts) => { const li = document.createElement('li'); li.append(...parts); steps.append(li); };
      const again = document.createElement('a');
      Object.assign(again, { href: link.href, target: '_blank', rel: 'noopener noreferrer', textContent: 'Open share2.me' });
      if (asksToSave) e.preventDefault();
      step(...(asksToSave ? ['Allow the download, then ', again, '.'] : [`${name} is saved and share2.me is open in a new tab. `, again, ' again if it did not.']));
      step(`${code ? 'Add' : 'Press the box there and choose'} ${name}${code ? ' there' : ''}. It is in your downloads.`);
      step(code ? `Check that the page shows the right place for ${code}, then send.` : 'Press Generate Share Code. Keep that page open until the other computer has the file.');
      $('#shareNext').replaceChildren(steps);
      $('#shareNext').hidden = false;
      $('#shareNext').scrollIntoView({ block: 'nearest' });
    };
  });

  // ---------- start ----------
  (async () => {
    $$('.banner').forEach((b) => { b.src = `data:image/jpeg;base64,${TEMPLATE.binary[TEMPLATE.banner]}`; });
    let problem = '';
    try { db = await openDb(); all = await store('readonly', (s) => s.getAll()); } catch { problem = 'This browser is blocking storage, so your work will not be kept after you close the page.'; }
    if (!all.length) all.push(createPractical());
    all.sort((a, b) => b.updated - a.updated);
    document.body.inert = false;
    tab = usualView();
    show(all[0]);
    window.appStarted = true; // see the script at the top of index.html
    try { sessionStorage.removeItem('again'); } catch { /* storage is blocked */ }
    if (problem) status(problem);
    if (isSecureContext && location.protocol.startsWith('http')) { // on the website: works offline and can be added to the home screen
      const link = document.createElement('link');
      link.rel = 'manifest';
      link.href = 'manifest.webmanifest';
      document.head.append(link);
      navigator.serviceWorker?.register('sw.js').catch(() => {});
      navigator.storage?.persist?.().catch(() => {});
    }
  })();
})();
