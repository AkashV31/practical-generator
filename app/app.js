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
    id: newId(), kind: 'practical', updated: Date.now(), compact: Docx.isCompact(from), subject: from.subject || '', ...Docx.sizesOf({ ...from, kind: 'practical' }), expNo: '', expType: '', title: '', codeLabel: 'Code',
    files: [{ name: '', code: '' }], images: [], theoryImages: [], stripBlank: true, clearWhite: false, lines: 4,
    lineSpace: Docx.lineSpaceOf(from), order: from.order && [...from.order], hidden: [...(from.hidden || [])], extra: (from.extra || []).map((s) => ({ ...section(s.name), id: s.id })), // the same headings, empty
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
    const r = { id: newId(), kind: 'report', updated: Date.now(), compact: Docx.isCompact(from), title: '', tagline: '', contents: true, stripBlank: true, clearWhite: false, ...layoutParts(from.layout || 'industry') };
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

  async function save() {
    clearTimeout(timer);
    timer = null;
    const p = cur;
    try {
      if (db) { await store('readwrite', (s) => s.put(p)); status('Saved'); }
    } catch (e) {
      status(`Could not save: ${e && e.message ? e.message : 'browser storage error'}. Download the Word file to keep your work.`);
    }
  }
  function changed() {
    cur.updated = Date.now();
    if (db) status('Saving…');
    clearTimeout(timer);
    timer = setTimeout(save, 400);
    renderList();
    if (tab === 'preview') { clearTimeout(drawing); drawing = setTimeout(draw, 250); }
  }
  addEventListener('visibilitychange', () => { if (document.hidden && timer) save(); });
  addEventListener('pagehide', () => { if (timer) save(); });

  // ---------- list ----------
  const labels = (p) => (isReport(p)
    ? [p.title || 'New report', LAYOUTS[p.layout].name]
    : [[p.expNo ? `EXP ${p.expNo}` : 'New practical', p.subject].filter(Boolean).join(' - '), p.title || 'No title yet']);

  function renderList() {
    all.sort((a, b) => b.updated - a.updated);
    $('#list').replaceChildren(...all.filter((p) => isReport(p) === isReport(cur)).map((p) => {
      const li = document.createElement('li');
      li.className = p === cur ? 'on' : '';
      li.innerHTML = '<button class="open"><b></b><span></span></button><button class="x">Delete</button>';
      [$('b', li).textContent, $('span', li).textContent] = labels(p);
      $('.open', li).onclick = async () => { if (timer) await save(); show(p); menu(false); };
      $('.x', li).onclick = () => remove(p);
      return li;
    }));
    const n = +cur.expNo || cur.expNo || 7;
    $('.lo').textContent = `LO ${n}.1`;
    $('.co').textContent = `CO ${n}.1`;
  }

  async function remove(p) {
    if (!confirm(`Delete "${p.title || (isReport(p) ? 'this report' : 'this practical')}"? This cannot be undone.`)) return;
    if (p === cur) { clearTimeout(timer); timer = null; }
    if (db) await store('readwrite', (s) => s.delete(p.id));
    all = all.filter((x) => x !== p);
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
    if (t.tagName !== 'TEXTAREA' || t.closest('.file') || !t.offsetParent) return;
    t.style.height = 'auto';
    t.style.height = `${t.scrollHeight + 2}px`;
  }

  function show(p) {
    cur = p;
    Object.assign(p, Docx.sizesOf(p), { compact: Docx.isCompact(p) }); // fills in what older drafts do not have
    const report = isReport(p);
    if (!report) { p.extra ||= []; p.hidden ||= []; }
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
    }
    renderList();
    status('');
    if (tab === 'preview') draw();
  }

  // Code files of a practical or of one report section. `always` keeps one empty box open.
  function renderFiles(box, owner, always) {
    box.replaceChildren(...owner.files.map((f, i) => {
      const el = document.createElement('div');
      el.className = 'file';
      el.innerHTML = `<header><b>${i + 1}.</b><input type="text" placeholder="index.html" aria-label="File name" autocapitalize="off" autocorrect="off"><label class="check"><input type="checkbox"> One column</label><button class="x">Remove</button></header><textarea spellcheck="false" autocapitalize="off" autocorrect="off" wrap="off" placeholder="Paste the code here" aria-label="Code"></textarea>`;
      const name = $('input[type=text]', el), one = $('input[type=checkbox]', el), code = $('textarea', el);
      const fitRows = () => { code.rows = Math.min(20, Math.max(4, f.code.split('\n').length)); };
      name.value = f.name; one.checked = !!f.oneCol; code.value = f.code;
      fitRows();
      name.oninput = () => { f.name = name.value; changed(); };
      one.onchange = () => { f.oneCol = one.checked; changed(); };
      code.oninput = () => { f.code = code.value; fitRows(); changed(); };
      $('.x', el).onclick = () => {
        if (f.code.trim() && !confirm(`Remove ${f.name || 'this file'}?`)) return;
        owner.files.splice(i, 1);
        if (always && !owner.files.length) owner.files.push({ name: '', code: '' });
        renderFiles(box, owner, always); changed();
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
      const again = () => { renderImages(box, owner, key, text); changed(); };
      const el = document.createElement('figure');
      el.className = size;
      el.innerHTML = '<img alt=""><figcaption><span></span><button class="x size"></button><button class="x up">Move up</button><button class="x del">Remove</button></figcaption>';
      $('img', el).src = url;
      $('img', el).alt = `Picture ${i + 1}`;
      $('span', el).textContent = text ? `[image ${i + 1}]` : `${i + 1}`;
      // With "Fewer pages" a picture is sized for you until you pick: automatic, full, half, automatic.
      const next = !Docx.isCompact(owner.kind ? owner : cur) ? (size === 'full' ? 'half' : 'full') : { full: 'half', half: undefined }[img.size || ''] ?? (img.size ? undefined : 'full');
      $('.size', el).textContent = next ? `Make ${next} width` : 'Size automatically';
      $('.size', el).onclick = () => { img.size = next; again(); };
      $('.up', el).hidden = !!text || i === 0; // marked pictures are ordered by their markers
      $('.up', el).onclick = () => { list.splice(i - 1, 0, list.splice(i, 1)[0]); again(); };
      $('.del', el).onclick = () => {
        if (!confirm(`Remove picture ${i + 1}?`)) return;
        list.splice(i, 1);
        if (text) { // drop its marker and renumber the later ones
          text.value = text.value.replace(/^\[image (\d+)\]\n?/gim, (m, n) => (+n === i + 1 ? '' : +n > i + 1 ? m.replace(n, n - 1) : m));
          text.dispatchEvent(new Event('input'));
        }
        again();
      };
      return el;
    }));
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
    for (const [name, run] of [['Sub-heading', toggle(/^\s*#/, () => '## ')], ['Bullet', toggle(/^\s*[-*•]\s/, () => '- ')], ['Numbered', toggle(/^\s*\d+[.)]\s/, (i) => `${i + 1}. `)], ['Bold', wrap('**')], ['Italic', wrap('*')], ['Table', table]]) {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'x';
      b.textContent = name;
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
  function partElement(s, move, remove) {
    const el = document.createElement('div');
    el.className = 'part';
    el.innerHTML = '<header><input class="name" placeholder="Heading" aria-label="Heading"><button class="x up">Move up</button><button class="x down">Move down</button><button class="x del">Remove</button></header>' +
      '<textarea class="text" aria-label="Text"></textarea><div class="thumbs"></div><div class="files"></div>' +
      '<label class="btn small">Add pictures<input type="file" accept="image/*" multiple hidden></label><button class="btn small code">Add code</button><label class="btn small">Load code files<input type="file" multiple hidden></label>';
    const name = $('.name', el), text = $('.text', el), thumbs = $('.thumbs', el), files = $('.files', el);
    const [pick, load] = $$('input[type=file]', el);
    name.value = s.name; text.value = s.text;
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
    $('.del', el).onclick = () => { if (!Docx.hasContent(s) || confirm(`Remove "${s.name || 'this section'}" and everything in it?`)) remove(); };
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
        () => { all.splice(i, 1); renderSections(); changed(); });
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
      const el = s ? partElement(s, (by) => step(el, by), () => { cur.extra.splice(cur.extra.indexOf(s), 1); renderParts(); changed(); }) : $(`#sheet > [data-s=${key}]`);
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
  function hasWork(key) {
    if (key === 'conclusion' || key === 'faculty') return false;
    if (key === 'code') return Docx.hasContent({ files: cur.files });
    if (key === 'output') return cur.images.length > 0;
    return !!(cur[key] || '').trim() || (key === 'theory' && cur.theoryImages.length > 0);
  }
  function addRemove(el) {
    const key = el.dataset.s, b = document.createElement('button');
    b.type = 'button';
    b.className = 'x del';
    b.textContent = 'Remove';
    b.setAttribute('aria-label', `Remove ${headingOf(el)}`);
    b.onclick = () => {
      const name = headingOf(el);
      if (hasWork(key) && !confirm(`Remove "${name}" from this practical?\n\nWhat is in it is kept. "Bring back ${name}", beside "Add heading", returns it.`)) return;
      cur.hidden = [...cur.hidden, key];
      renderRemoved();
      changed();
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
  $$('#sheet > [data-s]').forEach((el) => { addRemove(el); addGrip(el, () => headingOf(el)); });
  $$('[data-k]').forEach((el) => el.addEventListener('input', () => {
    if (el.dataset.k === 'layout') { changeLayout(el.value); show(cur); changed(); return; }
    cur[el.dataset.k] = el.type === 'checkbox' ? el.checked : el.value;
    if (el.dataset.k === 'compact') show(cur);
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
    setTab('edit');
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
      takePictures([...e.dataTransfer.files].filter((f) => f.type.startsWith('image/')), part);
    });
  });

  // ---------- phone: the list and the text sizes open on demand ----------
  function menu(open) {
    document.body.classList.toggle('menu', open);
    $('#shade').hidden = !open;
    $('#menu').setAttribute('aria-expanded', open);
  }
  $('#menu').onclick = () => menu(!document.body.classList.contains('menu'));
  $('#shade').onclick = () => menu(false);
  addEventListener('keydown', (e) => { if (e.key === 'Escape') menu(false); });
  $('#options').onclick = () => { const open = $('#sizes').classList.toggle('open'); $('#options').setAttribute('aria-expanded', open); };

  // ---------- paste everything at once ----------
  const NAMES = { expNo: 'Number', title: 'Title', aim: 'Aim', objective: 'Learning Objective', tools: 'Tools', theory: 'Theory', applications: 'Applications', procedure: 'Procedure', files: 'Code', result: 'Result', lo: 'Learning Outcomes', co: 'Course Outcomes', viva: 'Viva Questions' };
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
  $('#pasteText').oninput = (e) => {
    const report = isReport(cur);
    parsed = report ? Parse.parseReport(e.target.value) : Parse.parsePractical(e.target.value, cur.extra.map((s) => s.name));
    const found = report
      ? [...Object.keys(COVER).filter((k) => parsed[k]).map((k) => COVER[k]), ...parsed.sections.map((s) => (s.files ? `${s.name} (${count(s.files.length)})` : s.name))]
      : [...Object.keys(NAMES).filter((k) => parsed[k]).map((k) => (k === 'files' ? `Code (${count(parsed.files.length)})` : NAMES[k])), ...(parsed.extra || []).map((s) => s.name)];
    const out = report ? [] : removedParts().filter((k) => parsed[k === 'code' ? 'files' : k]).map((k) => headingOf(collegePart(k)));
    $('#pasteOk').disabled = !found.length;
    $('#pasteFound').textContent = found.length ? `Found: ${found.join(', ')}${out.length ? `. Filled in but not printed, because you removed the heading: ${out.join(', ')}` : ''}` : e.target.value.trim() ? `No headings found. Put each heading, such as "${report ? 'Abstract' : 'Theory:'}", on its own line.` : '';
  };
  $('#paste').addEventListener('close', () => {
    if ($('#paste').returnValue !== 'ok') return;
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
    show(cur);
    changed();
  });

  // ---------- preview ----------
  let tab = 'edit';
  let drawing;
  let pageWidth = 816;
  async function draw() { // resolves to true once the pages on screen are up to date
    clearTimeout(drawing);
    try {
      const made = await Preview.render($('#pages'), cur, TEMPLATE);
      if (!made) return false;
      pageWidth = made.width;
      zoom();
      const { picture, codeSize } = made.step;
      const smaller = [picture && 'smaller pictures', codeSize && codeSize < Docx.sizesOf(cur).codeSize && `code at ${codeSize} pt`].filter(Boolean).join(' and ');
      $('#pageCount').textContent = `${made.count} page${made.count > 1 ? 's' : ''}${smaller ? `, saving space with ${smaller}` : ''}. The PDF looks exactly like this. In Word, a few lines may move to another page.`;
      return true;
    } catch (e) {
      $('#pageCount').textContent = `Could not draw the preview: ${e.message}`;
      return false;
    }
  }
  const zoom = () => { const w = $('#preview').clientWidth; if (w) $('#pages').style.setProperty('--zoom', Math.min(1, w / pageWidth)); };
  addEventListener('resize', () => { zoom(); if (tab === 'edit') $$('.sheet textarea').forEach(grow); });

  function setTab(name) {
    tab = name;
    const report = isReport(cur);
    $('#sheet').hidden = name !== 'edit' || report;
    $('#reportSheet').hidden = name !== 'edit' || !report;
    $('#preview').hidden = name !== 'preview';
    $('#tabEdit').setAttribute('aria-selected', name === 'edit');
    $('#tabPreview').setAttribute('aria-selected', name === 'preview');
    if (name === 'edit') $$('.sheet textarea').forEach(grow); // text boxes cannot be measured while hidden
    else zoom();
  }
  $('#tabEdit').onclick = () => setTab('edit');
  $('#tabPreview').onclick = () => { setTab('preview'); scrollTo(0, 0); draw(); };
  $('[role=tablist]').addEventListener('keydown', (e) => {
    if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return;
    const other = $(tab === 'edit' ? '#tabPreview' : '#tabEdit');
    other.click();
    other.focus();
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
    setTab('edit');
    status(report ? 'Add the project title first.' : 'Add the experiment number and title first.');
    $(`${report ? '#reportSheet' : '#sheet'} [data-k=${missing}]`).focus();
    return false;
  }
  function leftOut() {
    let empty;
    if (isReport(cur)) empty = cur.sections.filter((s) => !Docx.hasContent(s)).map((s) => s.name || 'unnamed section');
    else {
      const has = (k) => (k === 'files' ? cur.files.some((f) => f.code.trim()) : k === 'images' ? cur.images.length : trim(k));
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
    const buttons = [$('#pdf'), $('#download')];
    buttons.forEach((b) => { b.disabled = true; });
    try {
      if (timer) await save();
      status(`Making the ${what}…`);
      await work();
    } catch (e) {
      status(`Could not make the ${what}: ${e.message}`);
    } finally { buttons.forEach((b) => { b.disabled = false; }); }
  };

  $('#pdf').onclick = exporter('PDF', async () => {
    setTab('preview');
    if (!await draw()) throw new Error('the preview was still changing, try again');
    give(await Pdf.build($$('#pages .page'), exportName()), `${exportName()}.pdf`);
  });
  $('#download').onclick = exporter('Word file', async () => {
    const { refs, step } = await Preview.plan(cur, TEMPLATE);
    give(new Blob([Docx.buildDocx(cur, TEMPLATE, refs, step)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), `${exportName()}.docx`);
  });

  // ---------- start ----------
  (async () => {
    $$('.banner').forEach((b) => { b.src = `data:image/jpeg;base64,${TEMPLATE.binary[TEMPLATE.banner]}`; });
    let problem = '';
    try { db = await openDb(); all = await store('readonly', (s) => s.getAll()); } catch { problem = 'This browser is blocking storage, so your work will not be kept after you close the page.'; }
    if (!all.length) all.push(createPractical());
    all.sort((a, b) => b.updated - a.updated);
    document.body.inert = false;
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
