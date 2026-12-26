// Draws the Word document as pages on screen. It reads the same document.xml that goes into the
// .docx, so whatever is in the Word file is what gets drawn. pdf.js turns these pages into the PDF.
// All positions are in points.
(function (root) {
  'use strict';

  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const PX = 0.75; // one CSS pixel in points
  const LINE = 1.149; // Times New Roman line height at "single" spacing

  const kids = (el, name) => (el ? [...el.children].filter((c) => c.localName === name) : []);
  const kid = (el, ...path) => path.reduce((e, n) => (e ? kids(e, n)[0] : undefined), el);
  const attr = (el, name) => (el ? el.getAttributeNS(W, name) || el.getAttribute(`w:${name}`) : null);
  const num = (el, name, or = 0) => { const v = attr(el, name); return v === null || v === '' ? or : +v; };
  const make = (tag, cls) => { const e = document.createElement(tag); if (cls) e.className = cls; return e; };
  const pt = (v) => `${v}pt`;

  const bytesOf = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));

  // ---------- fonts: bundled, because phones do not have Times New Roman ----------
  let fonts;
  const loadFonts = () => (fonts ||= Promise.all([['regular', '400', 'normal'], ['bold', '700', 'normal'], ['italic', '400', 'italic'], ['boldItalic', '700', 'italic']]
    .map(async ([face, weight, style]) => { document.fonts.add(await new FontFace('Practical Serif', bytesOf(FONTS[face]).buffer, { weight, style }).load()); })));

  // ---------- pictures ----------
  const jpegs = new WeakMap(); // <img> -> the JPEG it shows, so the PDF can reuse it untouched
  const shown = new WeakMap(); // <img> -> the bytes of the picture in it
  const urlCache = new WeakMap(); // bytes -> { plain, clear }
  async function pictureUrl(img, clear) {
    const made = urlCache.get(img.bytes) || {};
    urlCache.set(img.bytes, made);
    if (!made.plain) made.plain = URL.createObjectURL(new Blob([img.bytes], { type: img.mime }));
    if (!clear) return made.plain;
    if (!made.clear) { // Word makes pure white see-through; do the same
      const pic = new Image();
      pic.src = made.plain;
      await pic.decode();
      const c = make('canvas');
      c.width = pic.naturalWidth; c.height = pic.naturalHeight; // more than img.w after sharpening
      const g = c.getContext('2d');
      g.drawImage(pic, 0, 0);
      const px = g.getImageData(0, 0, c.width, c.height);
      for (let i = 0; i < px.data.length; i += 4) if (px.data[i] === 255 && px.data[i + 1] === 255 && px.data[i + 2] === 255) px.data[i + 3] = 0;
      g.putImageData(px, 0, 0);
      made.clear = URL.createObjectURL(await new Promise((ok) => c.toBlob(ok, 'image/png')));
    }
    return made.clear;
  }

  // ---------- header and watermark, placed as the template says ----------
  const washed = {};
  const art = {};
  // Word prints the watermark washed out: every channel becomes 0.8 + 0.3 x, capped at white.
  async function washOut(src) {
    const pic = new Image();
    pic.src = src;
    await pic.decode();
    const c = make('canvas');
    c.width = pic.naturalWidth; c.height = pic.naturalHeight;
    const g = c.getContext('2d');
    g.drawImage(pic, 0, 0);
    const px = g.getImageData(0, 0, c.width, c.height);
    for (let i = 0; i < px.data.length; i++) if (i % 4 !== 3) px.data[i] = 204 + 0.3 * px.data[i];
    g.putImageData(px, 0, 0);
    return c.toDataURL('image/png');
  }

  async function templateArt(d, tpl) {
    const kind = Docx.kindOf(d) + (d.clean ? ' clean' : '');
    if (art[kind]) return art[kind];
    const xml = Docx.headerXml(d, tpl);
    const target = (re) => {
      const id = xml.match(re)[1];
      const path = `word/${tpl.text['word/_rels/header.xml.rels'].match(new RegExp(`Id="${id}"[^>]*?Target="([^"]+)"`))[1]}`;
      return { path, url: `data:image/${path.endsWith('png') ? 'png' : 'jpeg'};base64,${tpl.binary[path]}` };
    };
    const [dx, dy] = [...xml.matchAll(/<wp:posOffset>(-?\d+)</g)].map((m) => m[1] / 12700);
    const ext = xml.match(/<wp:extent cx="(\d+)" cy="(\d+)"/);
    const mark = xml.match(/WordPictureWatermark[^>]*?width:([\d.]+)pt;height:([\d.]+)pt/);
    const banner = target(/r:embed="([^"]+)"/), wm = target(/<v:imagedata r:id="([^"]+)"/);
    washed[wm.path] ||= await washOut(wm.url);
    return art[kind] = {
      banner: { src: banner.url, bytes: bytesOf(tpl.binary[banner.path]), dx, dy, fromPage: /<wp:positionV relativeFrom="page"/.test(xml), w: ext[1] / 12700, h: ext[2] / 12700 },
      mark: { src: washed[wm.path], w: +mark[1], h: +mark[2] },
    };
  }

  // ---------- Word XML -> elements ----------
  function paragraph(p, ctx) {
    const pr = kid(p, 'pPr');
    const spacing = kid(pr, 'spacing');
    const size = num(kid(pr, 'rPr', 'sz'), 'val', ctx.textSize * 2) / 2;
    const jc = attr(kid(pr, 'jc'), 'val');
    const el = make('div', 'dp');
    el.style.fontSize = pt(size);
    el.style.lineHeight = LINE * num(spacing, 'line', 240) / 240;
    el.style.textAlign = { both: 'justify', center: 'center', right: 'right' }[jc] || 'left';

    if (jc === 'both') el.style.wordSpacing = '-0.03em'; // Word squeezes spaces a little to fit one more word
    if (kid(pr, 'textAlignment')) el.classList.add('tops');

    const list = kid(pr, 'numPr');
    if (list) {
      const id = num(kid(list, 'numId'), 'val'), level = num(kid(list, 'ilvl'), 'val');
      el.style.paddingLeft = pt(36 * (level + 1));
      const mark = make('span', 'mark');
      mark.style.left = pt(36 * (level + 1) - 18);
      if (id === 1) mark.textContent = level ? '○' : '•';
      else { ctx.count[id] = (ctx.count[id] ?? ctx.lists[id - 2] - 1) + 1; mark.textContent = `${ctx.count[id]}.`; }
      if (id === 1) { mark.classList.add(level ? 'ring' : 'dot'); mark.style.marginTop = pt(size * LINE * (num(spacing, 'line', 240) / 240 - 1) / 2); } // level with its text when lines are further apart
      el.append(mark);
    }
    let picture = false;
    const tabs = kids(kid(pr, 'tabs'), 'tab').map((t) => num(t, 'pos') / 20); // centred tab stops: captions under pictures
    if (tabs.length) el.append('\u200B');
    const runs = [...p.children].flatMap((c) => (c.localName === 'r' ? [[c]] : c.localName === 'fldSimple' ? kids(c, 'r').map((x) => [x, attr(c, 'instr').trim().split(/\s+/)[1]]) : []));
    for (const [r, ref] of runs) {
      const drawing = kid(r, 'drawing');
      if (drawing) {
        const ext = drawing.getElementsByTagNameNS('*', 'extent')[0];
        const id = drawing.getElementsByTagNameNS('*', 'blip')[0].getAttribute('r:embed').replace('rIdImg', '');
        const img = make('img');
        img.src = ctx.urls[id - 1];
        shown.set(img, ctx.images[id - 1].bytes);
        if (ctx.images[id - 1].mime === 'image/jpeg') jpegs.set(img, ctx.images[id - 1].bytes);
        img.alt = '';
        img.style.width = pt(ext.getAttribute('cx') / 12700);
        img.style.height = pt(ext.getAttribute('cy') / 12700);
        if (drawing.getElementsByTagNameNS('*', 'ln')[0]) img.classList.add('edged');
        el.append(img);
        picture = true;
        continue;
      }
      const f = kid(r, 'rPr');
      const span = make('span');
      if (ref) span.dataset.ref = ref; // a page number on the contents page
      if (tabs.length && kid(r, 'tab')) Object.assign(span.style, { position: 'absolute', left: pt(tabs.shift()), transform: 'translateX(-50%)', whiteSpace: 'nowrap' });
      span.textContent = kids(r, 't').map((t) => t.textContent).join('');
      if (kid(f, 'b')) span.style.fontWeight = '700';
      if (kid(f, 'i')) span.style.fontStyle = 'italic';
      if (kid(f, 'u')) span.style.textDecorationLine = 'underline';
      if (kid(f, 'spacing')) span.style.letterSpacing = pt(num(kid(f, 'spacing'), 'val') / 20); // the margin between two pictures
      if (kid(f, 'sz')) span.style.fontSize = pt(num(kid(f, 'sz'), 'val') / 2);
      el.append(span);
    }
    if (!el.textContent && !picture) el.append('\u200B'); // keeps an empty line's height
    const borders = kid(pr, 'pBdr');
    const rules = borders ? [...borders.children].filter((b) => attr(b, 'val') === 'single').map((b) => b.localName) : [];
    return { type: 'p', el, picture, rules, newPage: !!kid(pr, 'pageBreakBefore'), mark: attr(kid(p, 'bookmarkStart'), 'name'), keep: !!kid(pr, 'keepNext'), before: num(spacing, 'before') / 20, after: num(spacing, 'after') / 20 };
  }

  function tableBlock(tbl, ctx) {
    const pr = kid(tbl, 'tblPr');
    const el = make('table', 'dt');
    const widths = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => num(c, 'w') / 20);
    const cols = make('colgroup');
    cols.append(...widths.map((w) => { const c = make('col'); c.style.width = pt(w); return c; }));
    el.append(cols, make('tbody'));
    el.style.width = pt(widths.reduce((a, b) => a + b, 0));
    const merged = {};
    for (const tr of kids(tbl, 'tr')) {
      const row = make('tr');
      row.style.height = pt(num(kid(tr, 'trPr', 'trHeight'), 'val') / 20);
      kids(tr, 'tc').forEach((tc, col) => {
        const cp = kid(tc, 'tcPr');
        const merge = kid(cp, 'vMerge');
        if (merge && attr(merge, 'val') !== 'restart') { merged[col].rowSpan++; return; }
        const td = make('td');
        if (merge) merged[col] = td;
        const fill = attr(kid(cp, 'shd'), 'fill');
        if (fill) td.style.background = `#${fill}`;
        td.append(...kids(tc, 'p').map((p) => { const { el: cell, before, after } = paragraph(p, ctx); cell.style.paddingTop = pt(before); cell.style.paddingBottom = pt(after); return cell; }));
        row.append(td);
      });
      el.lastChild.append(row);
    }
    if (!kid(pr, 'tblBorders') && !kid(pr, 'tblStyle')) { // two columns of points
      el.classList.add('cols');
      const space = kid(tbl, 'tr', 'tc', 'tcPr', 'tcMar', 'right');
      el.rows[0].cells[0].style.paddingRight = pt(num(space, 'w') / 20);
    }
    return { type: 't', el, whole: tbl.getElementsByTagNameNS(W, 'keepNext').length > 0, width: widths.reduce((a, b) => a + b, 0), centre: attr(kid(pr, 'jc'), 'val') === 'center', x: num(kid(pr, 'tblInd'), 'w') / 20, before: 0, after: 0 };
  }

  // Splits a paragraph element so the first one holds `lines` lines.
  function splitLines(el, lines, lineH) {
    const top = el.getBoundingClientRect().top;
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const r = document.createRange();
    for (let n = walk.nextNode(); n; n = walk.nextNode()) {
      if (n.parentElement.classList.contains('mark')) continue;
      for (const m of n.data.matchAll(/\S+/g)) {
        r.setStart(n, m.index); r.setEnd(n, m.index + 1);
        const b = r.getBoundingClientRect();
        if (Math.floor((b.top + b.height / 2 - top) / lineH) < lines) continue;
        const part = (a, b2) => { const e = el.cloneNode(false); a(r); e.append(r.cloneContents()); b2?.(e); return e; };
        const at = [n, m.index];
        return [
          part(() => { r.setStart(el, 0); r.setEnd(...at); }, (e) => { if (e.style.textAlign === 'justify') e.style.textAlignLast = 'justify'; }),
          part(() => { r.setStart(...at); r.setEnd(el, el.childNodes.length); }),
        ];
      }
    }
    return null;
  }

  // ---------- pages ----------
  function layout(sections, { banner, mark }, host, geo, footer) {
    const { left: LEFT, top: TOP, height: HEIGHT, w: PAGE_W } = geo;
    const refs = {}; // bookmark -> page number
    const pages = [];
    const splits = []; // where short code that runs over a page edge begins, with its heading
    const rooms = []; // for each page, the height left at its foot and the blocks that have a gap above them
    let page, y, fresh;

    function newPage(sec) {
      if (page) rooms[rooms.length - 1].room = HEIGHT - y;
      rooms.push({ room: 0, spots: [] });
      page = make('div', 'page');
      page.style.width = pt(geo.w);
      page.style.height = pt(geo.h);
      const head = make('img'), wm = make('img', 'wm');
      const put = (e, x, top, w, h) => Object.assign(e.style, { left: pt(x), top: pt(top), width: pt(w), height: pt(h) });
      head.src = banner.src; wm.src = mark.src; head.alt = wm.alt = '';
      jpegs.set(head, banner.bytes);
      put(head, LEFT + banner.dx, (banner.fromPage ? 0 : geo.header) + banner.dy, banner.w, banner.h);
      put(wm, LEFT + (PAGE_W - LEFT - sec.right - mark.w) / 2, TOP + (HEIGHT - mark.h) / 2, mark.w, mark.h);
      page.append(wm, head);
      pages.push(page);
      if (footer) {
        const foot = make('div', 'foot'), left = make('span'), right = make('span');
        left.textContent = footer;
        right.textContent = `Page ${pages.length}`;
        foot.append(left, right);
        Object.assign(foot.style, { left: pt(LEFT), width: pt(PAGE_W - LEFT - sec.right), bottom: pt(geo.footer) });
        page.append(foot);
      }
      y = 0; fresh = true;
    }
    const place = (el, x, top, w) => {
      Object.assign(el.style, { position: 'absolute', left: pt(LEFT + x), top: pt(TOP + top) });
      if (w) el.style.width = pt(w);
      page.append(el);
      fresh = false;
    };
    const ruleLine = (top, w) => { const l = make('div', 'rule'); place(l, -1, top, w + 2); };

    // measure everything in one go
    const flat = [];
    for (const sec of sections) {
      const box = make('div');
      box.style.width = pt(sec.width);
      host.append(box);
      for (const b of sec.blocks) { b.sec = sec; flat.push(b); box.append(b.el); }
    }
    const measure = (b) => {
      b.h = b.el.getBoundingClientRect().height * PX;
      if (b.type === 'p') {
        b.lineH = parseFloat(getComputedStyle(b.el).lineHeight) * PX;
        b.lines = b.picture ? 1 : Math.max(1, Math.round(b.h / b.lineH));
      } else b.rows = [...b.el.rows].map((r) => r.getBoundingClientRect().height * PX);
    };
    flat.forEach(measure);
    flat.forEach((b, i) => {
      b.i = i;
      b.topRule = 0; b.bottomRule = 0;
      if (!b.rules || !b.rules.length) return;
      const same = (o) => o && o.rules && o.rules.join() === b.rules.join();
      if (b.rules.includes('top') && !same(flat[i - 1])) b.topRule = Docx.RULE + 1;
      if (b.rules.includes(same(flat[i + 1]) ? 'between' : 'bottom')) b.bottomRule = Docx.RULE + 1;
    });
    const full = (b) => b.topRule + b.h + b.bottomRule;
    // the least of a block that may stand at the foot of a page, with everything it must stay with
    function least(b) {
      const next = flat[b.i + 1];
      if (b.keep && next && !next.newPage) return full(b) + b.after + next.before + least(next);
      if (b.type === 't') return b.whole ? b.h : b.rows[0];
      return b.lines > 3 ? b.lineH * 2 : full(b);
    }

    function flow(sec) {
      const queue = [...sec.blocks];
      while (queue.length) {
        const b = queue.shift();
        if (b.newPage && !fresh) newPage(sec);
        if (b.centre) b.x = (sec.width - b.width) / 2;
        let gap = fresh ? 0 : b.before;
        const need = least(b);
        if (!fresh && y + gap + need > HEIGHT + 0.5 && need < HEIGHT) { newPage(sec); gap = 0; }
        const room = HEIGHT - y - gap;
        if (full(b) <= room + 0.5 || (b.type === 'p' && b.lines < 4) || b.whole) {
          if (fresh) rooms[rooms.length - 1].first = b.i;
          if (gap) rooms[rooms.length - 1].spots.push(b.i);
          y += gap;
          if (b.mark) refs[b.mark] = pages.length;
          if (b.topRule) ruleLine(y, sec.width);
          y += b.topRule;
          place(b.el, b.x || 0, y, b.type === 'p' ? sec.width : 0);
          y += b.h;
          if (b.bottomRule) ruleLine(y + 1, sec.width);
          y += b.bottomRule + b.after;
          continue;
        }
        let first, rest;
        if (b.type === 'p') {
          let n = Math.floor((room + 0.5) / b.lineH);
          n = Math.max(2, Math.min(n, b.lines - 2)); // never leave a single line behind
          [first, rest] = splitLines(b.el, n, b.lineH / PX) || [b.el];
        } else {
          let n = 0, h = 0;
          while (n < b.rows.length && h + b.rows[n] <= room + 0.5) h += b.rows[n++];
          if (n && n < b.rows.length) {
            rest = b.el.cloneNode(true);
            for (let k = 0; k < n; k++) rest.deleteRow(0);
            while (b.el.rows.length > n) b.el.deleteRow(n);
          }
          first = b.el;
        }
        place(first, b.x || 0, y + gap, b.type === 'p' ? sec.width : 0);
        if (rest) {
          const box = make('div');
          box.style.width = pt(sec.width);
          host.append(box);
          box.append(rest);
          const r = { ...b, el: rest, before: 0 };
          measure(r);
          queue.unshift(r);
          y = HEIGHT; // the page is full
          newPage(sec);
        } else y += gap + b.h;
      }
    }

    // Two balanced columns, as Word does before a continuous break
    function columns(sec) {
      let left = sec.blocks;
      const fill = (h) => { // how many blocks fit when both columns are h tall
        let n = 0, first = 0, tall = 0;
        for (let c = 0; c < 2; c++) {
          let used = 0;
          while (n < left.length && used + left[n].h <= h + 0.1) used += left[n++].h;
          if (c === 0) first = n;
          tall = Math.max(tall, used);
        }
        return { n, first, tall };
      };
      while (left.length) {
        if (!fresh && y + left[0].h > HEIGHT + 0.5) newPage(sec);
        const room = HEIGHT - y + 0.5;
        let got = fill(room);
        if (!got.n) got = { n: 1, first: 1, tall: left[0].h };
        else if (got.n === left.length) {
          let h = 0;
          for (const b of left) { h += b.h; const t = fill(h); if (t.n === left.length) { got = t; break; } }
        }
        const top = y;
        let at = top;
        left.slice(0, got.n).forEach((b, i) => {
          if (i === got.first) at = top;
          place(b.el, i < got.first ? 0 : sec.width + sec.space, at, sec.width);
          at += b.h;
        });
        y = top + got.tall;
        left = left.slice(got.n);
        if (left.length) {
          if (left.length + got.n === sec.blocks.length && sec.blocks.reduce((sum, b) => sum + b.h, 0) / 2 < HEIGHT * 0.5) {
            let i = sec.blocks[0].i;
            while (i && flat[i - 1].keep) i--;
            if (i && flat[i].el.parentElement === page && rooms[rooms.length - 1].first !== i) splits.push(i);
          }
          newPage(sec);
        }
      }
    }

    newPage(sections[0]);
    for (const sec of sections) (sec.cols > 1 ? columns : flow)(sec);
    rooms[rooms.length - 1].room = HEIGHT - y;
    return { pages, refs, rooms, splits };
  }

  // Lays the document out. Returns the page elements and the page each report section starts on.
  async function build(d, tpl, step, shorter = 0) { // `shorter`: points taken off the height of every page
    await loadFonts();
    const { xml, images, lists, from } = Docx.buildDocument(d, tpl, {}, step);
    const pictures = await templateArt(d, tpl);
    const urls = await Promise.all(images.map((img) => pictureUrl(img, d.clearWhite)));
    const body = new DOMParser().parseFromString(xml, 'application/xml').documentElement.firstElementChild;
    const ctx = { textSize: Docx.sizesOf(d).textSize, lists, urls, images, count: {} };
    const size = kid(body.lastElementChild, 'pgSz'), margin = kid(body.lastElementChild, 'pgMar');
    const tw = (el, n) => num(el, n) / 20;
    const geo = { w: tw(size, 'w'), h: tw(size, 'h'), left: tw(margin, 'left'), top: tw(margin, 'top'), header: tw(margin, 'header'), footer: tw(margin, 'footer') };
    geo.height = geo.h - geo.top - tw(margin, 'bottom') - shorter;

    const sections = [];
    let blocks = [];
    const close = (sect) => {
      const cols = num(kid(sect, 'cols'), 'num', 1), space = num(kid(sect, 'cols'), 'space') / 20;
      const right = num(kid(sect, 'pgMar'), 'right') / 20;
      const total = geo.w - geo.left - right;
      sections.push({ blocks, cols, right, space, width: cols > 1 ? (total - space) / 2 : total });
      blocks = [];
    };
    [...body.children].forEach((el, i) => {
      if (el.localName === 'sectPr') { close(el); return; }
      const block = (el.localName === 'tbl' ? tableBlock : paragraph)(el, ctx);
      // lets a click on the page find the box and the line it was typed in
      const mark = (e, { part, line, end }) => { e.dataset.part = part; if (line !== undefined) { e.dataset.line = line; e.dataset.end = end; } };
      if (from[i].points) block.el.querySelectorAll('.dp').forEach((e, n) => { if (from[i].points[n]) mark(e, from[i].points[n]); }); else mark(block.el, from[i]);
      blocks.push(block);
      const s = kid(el, 'pPr', 'sectPr');
      if (s) close(s);
    });

    const host = make('div', 'measure page');
    document.body.append(host);
    try {
      const { pages, refs, rooms, splits } = layout(sections, pictures, host, geo, Docx.kindOf(d) === 'report' ? Docx.FOOTER : '');
      for (const p of pages) p.querySelectorAll('[data-ref]').forEach((e) => { e.textContent = refs[e.dataset.ref] || ''; });
      const spare = rooms[rooms.length - 1].room;
      const { part } = from[0]; // a report's cover keeps its look
      if (part === 'cover') rooms[0].spots = [];
      return { pages, refs, geo, step, rooms, splits, spare, size: pages.length + (spare < SPARE ? 0.5 : 0) };
    } finally { host.remove(); }
  }

  // Finds the fewest pages, then loosens each choice as far as it goes without adding one.
  // Gives up with null once `stale()` is true.
  const SLACK = 8; // pt every page can lose without the document getting longer, because Word may move a line that only just fits
  const steady = async (d, tpl, b) => (await build(d, tpl, b.step, SLACK)).pages.length <= b.pages.length;
  const SPARE = 16; // pt left on the last page, because Word's lines can fall a little lower
  async function best(d, tpl, stale = () => false) {
    const got = await tighten(d, tpl, stale, {});
    if (!got || !Docx.inColumns(d)) return got;
    // A pair of columns stays on one page, which can cost more than it saves. Then the points stay in one.
    const least = Object.fromEntries(Object.entries(Docx.fitChoices(d)).map(([k, v]) => [k, v.at(-1)]));
    if ((await build(d, tpl, { ...least, single: true })).pages.length >= got.pages.length) return got;
    const plain = await tighten(d, tpl, stale, { single: true });
    return plain && plain.pages.length < got.pages.length ? plain : plain && got;
  }
  async function tighten(d, tpl, stale, base) {
    const choices = Object.entries(Docx.fitChoices(d));
    const all = (at) => ({ ...base, ...Object.fromEntries(choices.map(([k, v]) => [k, v.at(at)])) });
    const gentle = await build(d, tpl, all(0));
    if (!choices.length || stale()) return gentle;
    let got = await build(d, tpl, all(-1));
    const { size } = got, firm = await steady(d, tpl, got);
    const good = async (b) => b.size <= size && (!firm || steady(d, tpl, b));
    if (await good(gentle)) return gentle;
    for (const [k, values] of choices) {
      for (const v of values.slice(0, -1)) {
        if (stale()) return null;
        const b = await build(d, tpl, { ...got.step, [k]: v });
        if (await good(b)) { got = b; break; }
      }
    }
    return got;
  }

  // "Visually clean": opens up the spacing as far as it goes without adding a page, then shares what is
  // left at the foot of each page between the headings on it.
  const MOST = 20; // pt added above one heading
  const EMPTY = 0.14; // the share of a page that may stay empty to keep code together
  const found = new Map(); // document -> how far it opened up last time
  async function fill(d, tpl, got, stale = () => false) {
    if (!d.clean || !got) return got;
    const enough = Math.min(SPARE, got.spare);
    const fits = (b) => b.pages.length <= got.pages.length && b.spare >= enough;
    const firm = await steady(d, tpl, got); // if not, there is nothing to keep
    const ok = async (b) => fits(b) && (!firm || steady(d, tpl, b));
    // Opens up `from`, a layout that fits. Resolves with null if a newer drawing has started.
    async function open(from) {
      // `loose` in 64 steps. Starting from the last answer for this document, most redraws need two tries.
      const STEPS = 64, key = `${d.id} ${from.step.breaks || ''}`;
      let full = from, low = 0, high = STEPS + 1, n = Math.max(1, found.get(key) ?? STEPS);
      for (let tries = 0; high - low > 1; tries++) {
        if (stale()) return null;
        const b = await build(d, tpl, { ...from.step, loose: n / STEPS });
        const good = await ok(b);
        if (good) { full = b; low = n; } else high = n;
        const near = n + (good ? 1 : -1);
        n = !tries && near > low && near < high ? near : (low + high) >> 1;
      }
      found.set(key, low);
      const extra = {};
      for (const { room, spots } of full.rooms) {
        const each = Math.floor(Math.min(MOST, (room - SPARE) / spots.length) * 20);
        if (each > 0) for (const i of spots) extra[i] = each;
      }
      if (!Object.keys(extra).length) return full;
      const spread = await build(d, tpl, { ...full.step, extra });
      return await ok(spread) ? spread : full;
    }
    let made = await open(got);
    // Short code that runs over a page edge starts on the next page instead, as long as every page still looks full.
    for (let i = 0; made && made.splits.length && i < 3; i++) {
      const from = await build(d, tpl, { ...got.step, breaks: [...(made.step.breaks || []), made.splits[0]] });
      if (!await ok(from)) break;
      const kept = await open(from);
      if (!kept) return null;
      if (kept.rooms.some(({ room }, n) => room > EMPTY * kept.geo.height && room > made.rooms[n]?.room + 1)) break;
      made = kept;
    }
    return made;
  }

  // Draws the pages into `target`. Resolves with { count, width in CSS px, step }, or null if a newer drawing has started.
  let turn = 0;
  async function render(target, d, tpl) {
    const mine = ++turn;
    const stale = () => mine !== turn;
    const made = await fill(d, tpl, await best(d, tpl, stale), stale);
    if (!made || mine !== turn) return null;
    const { pages, geo, step } = made;
    target.style.setProperty('--w', pt(geo.w));
    target.style.setProperty('--h', pt(geo.h));
    target.replaceChildren(...pages.map((p, i) => {
      const frame = make('div', `frame ${Docx.kindOf(d)}`);
      frame.setAttribute('role', 'group');
      frame.setAttribute('aria-label', `Page ${i + 1} of ${pages.length}`);
      frame.append(p);
      return frame;
    }));
    await Promise.all([...target.querySelectorAll('img')].map((i) => i.decode().catch(() => {})));
    return { count: pages.length, width: geo.w / PX, step };
  }

  // What the Word file needs to match the preview: page numbers for the contents page and the chosen step.
  const plan = async (d, tpl) => { const { refs, step } = await fill(d, tpl, await best(d, tpl)); return { refs, step }; };
  const count = async (d, tpl) => (await build(d, tpl, {})).pages.length; // without tightening anything

  root.Preview = { render, plan, count, bytesOf, jpegOf: (img) => jpegs.get(img), bytesIn: (img) => shown.get(img) };
})(this);
