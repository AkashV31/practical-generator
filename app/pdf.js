// Turns the pages drawn by preview.js into a PDF file: real text in the bundled fonts, lines and
// pictures, each placed exactly where it is on screen.
(function (root) {
  'use strict';

  const UNDERLINE = 0.055; // of the text size; the bold font asks for twice that, which prints as a bar

  const enc = new TextEncoder();
  const n2 = (v) => String(Math.round(v * 1000) / 1000);
  const hex4 = (v) => v.toString(16).padStart(4, '0');

  async function deflate(bytes) { // returns null in browsers too old to compress
    if (typeof CompressionStream === 'undefined') return null;
    return new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate'))).arrayBuffer());
  }

  // ---------- fonts ----------
  function readFont(bytes) {
    const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const at = {};
    for (let i = 0, n = v.getUint16(4); i < n; i++) {
      const o = 12 + i * 16;
      at[String.fromCharCode(...bytes.subarray(o, o + 4))] = v.getUint32(o + 8);
    }
    const em = v.getUint16(at.head + 18);
    const count = v.getUint16(at.hhea + 34);
    let map = 0;
    for (let i = 0, n = v.getUint16(at.cmap + 2); i < n; i++) {
      const o = at.cmap + v.getUint32(at.cmap + 8 + i * 8);
      if (v.getUint16(o) === 4) map = o;
    }
    const segs = v.getUint16(map + 6) / 2;
    function glyph(c) {
      for (let i = 0; i < segs; i++) {
        if (c > v.getUint16(map + 14 + i * 2)) continue;
        const start = v.getUint16(map + 16 + segs * 2 + i * 2);
        if (c < start) return 0;
        const delta = v.getUint16(map + 16 + segs * 4 + i * 2), ro = map + 16 + segs * 6 + i * 2, range = v.getUint16(ro);
        if (!range) return (c + delta) & 0xFFFF;
        const g = v.getUint16(ro + range + (c - start) * 2);
        return g ? (g + delta) & 0xFFFF : 0;
      }
      return 0;
    }
    const k = 1000 / em;
    return {
      bytes, glyph,
      width: (g) => v.getUint16(at.hmtx + Math.min(g, count - 1) * 4) * k,
      ascent: v.getInt16(at.hhea + 4) * k, descent: v.getInt16(at.hhea + 6) * k,
      lineAt: v.getInt16(at.post + 8) / em,
      box: [36, 38, 40, 42].map((o) => Math.round(v.getInt16(at.head + o) * k)),
      used: new Map(),
    };
  }

  // ---------- pictures ----------
  // Size, colour channels and camera rotation of a JPEG, or null if it is not one.
  function jpegInfo(b) {
    if (b[0] !== 0xFF || b[1] !== 0xD8) return null;
    const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
    let rotation = 1;
    for (let i = 2; i + 4 < b.length;) {
      if (b[i] !== 0xFF) return null;
      const m = b[i + 1], len = v.getUint16(i + 2);
      if (m === 0xE1 && v.getUint32(i + 4) === 0x45786966) { // "Exif"
        const t = i + 10, le = v.getUint16(t) === 0x4949, dir = t + v.getUint32(t + 4, le);
        for (let k = 0, n = v.getUint16(dir, le); k < n; k++) if (v.getUint16(dir + 2 + k * 12, le) === 0x112) rotation = v.getUint16(dir + 10 + k * 12, le);
      }
      if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return { h: v.getUint16(i + 5), w: v.getUint16(i + 7), channels: b[i + 9], rotation };
      i += 2 + len;
    }
    return null;
  }

  function pixels(w, h, draw) {
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const g = c.getContext('2d');
    draw(g);
    const px = g.getImageData(0, 0, w, h).data;
    const rgb = new Uint8Array(w * h * 3), alpha = new Uint8Array(w * h);
    let clear = false;
    for (let i = 0, j = 0, k = 0; i < px.length; i += 4) {
      const none = px[i + 3] === 0; // fully clear pixels become white, or their black would bleed into the edges
      rgb[j++] = none ? 255 : px[i]; rgb[j++] = none ? 255 : px[i + 1]; rgb[j++] = none ? 255 : px[i + 2];
      alpha[k++] = px[i + 3];
      if (px[i + 3] < 255) clear = true;
    }
    c.width = c.height = 0; // phones run out of canvas memory otherwise
    return { w, h, rgb, alpha: clear ? alpha : null };
  }

  // ---------- the file ----------
  async function build(pages, title) {
    const faces = {};
    for (const [k, b64] of Object.entries(FONTS)) faces[k] = readFont(Preview.bytesOf(b64));
    const names = { regular: 'F1', bold: 'F2', italic: 'F3', boldItalic: 'F4' };

    const parts = [];
    const offsets = [];
    let size = 0;
    const put = (x) => { const b = typeof x === 'string' ? enc.encode(x) : x; parts.push(b); size += b.length; };
    const reserve = () => offsets.push(0);
    const write = (id, dict, stream) => {
      offsets[id - 1] = size;
      put(`${id} 0 obj\n`);
      if (stream) { put(`<<${dict} /Length ${stream.length}>>\nstream\n`); put(stream); put('\nendstream'); } else put(dict);
      put('\nendobj\n');
    };
    const object = (dict, stream) => { const id = reserve(); write(id, dict, stream); return id; };
    const packed = async (dict, bytes) => { const z = await deflate(bytes); return object(z ? `${dict} /Filter /FlateDecode` : dict, z || bytes); };

    put('%PDF-1.5\n%\u00e2\u00e3\u00cf\u00d3\n');
    const catalog = reserve(), tree = reserve();
    const fontIds = Object.fromEntries(Object.keys(names).map((k) => [k, reserve()]));

    const images = new Map(); // picture address -> object id
    async function pixelImage({ w, h, rgb, alpha }) {
      const head = `/Type /XObject /Subtype /Image /Width ${w} /Height ${h} /BitsPerComponent 8`;
      const mask = alpha ? ` /SMask ${await packed(`${head} /ColorSpace /DeviceGray`, alpha)} 0 R` : '';
      return packed(`${head} /ColorSpace /DeviceRGB${mask}`, rgb);
    }
    async function picture(img) {
      if (images.has(img.src)) return images.get(img.src);
      const raw = Preview.jpegOf(img), info = raw && jpegInfo(raw);
      const id = info && info.channels === 3 && info.rotation === 1
        ? object(`/Type /XObject /Subtype /Image /Width ${info.w} /Height ${info.h} /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /DCTDecode`, raw)
        : await pixelImage(pixels(img.naturalWidth, img.naturalHeight, (g) => g.drawImage(img, 0, 0)));
      images.set(img.src, id);
      return id;
    }

    const pageIds = [];
    for (const page of pages) {
      const box = page.getBoundingClientRect();
      const W = parseFloat(page.style.width), H = parseFloat(page.style.height);
      const k = W / box.width; // screen pixels -> points
      const X = (x) => (x - box.left) * k, Y = (y) => H - (y - box.top) * k;
      const out = [];
      const used = new Map();
      const colour = (css) => { const m = css[0] === '#' ? css.match(/[0-9a-f]{2}/gi).map((h) => parseInt(h, 16)) : css.match(/[\d.]+/g).map(Number); return m[3] === 0 ? null : m.slice(0, 3).map((v) => n2(v / 255)).join(' '); };
      const fill = (l, t, r, b, c) => out.push(`${c} rg ${n2(X(l))} ${n2(Y(b))} ${n2((r - l) * k)} ${n2((b - t) * k)} re f`);
      // Lines are strokes, not thin filled boxes: viewers widen a box to whole pixels, so some lines came out heavier than others.
      const line = (x1, y1, x2, y2, wide, c) => out.push(`${c} RG ${n2(wide)} w ${n2(x1)} ${n2(y1)} m ${n2(x2)} ${n2(y2)} l S`);
      const place = (id, r) => { used.set(`I${id}`, id); out.push(`q ${n2(r.width * k)} 0 0 ${n2(r.height * k)} ${n2(X(r.left))} ${n2(Y(r.bottom))} cm /I${id} Do Q`); };
      const range = document.createRange();

      async function text(node) {
        const style = getComputedStyle(node.parentElement);
        const px = parseFloat(style.fontSize), pt = px * 0.75;
        const bold = style.fontWeight >= 600, italic = style.fontStyle === 'italic';
        const key = bold ? (italic ? 'boldItalic' : 'bold') : italic ? 'italic' : 'regular';
        const face = faces[key], ink = colour(style.color);
        const up = Math.round(px * face.ascent / 1000) * 0.75; // browsers round this to whole pixels
        const baseline = (r) => Y(r.top) - up;

        if (node.parentElement.style.textDecorationLine === 'underline') {
          range.selectNodeContents(node);
          for (const r of range.getClientRects()) {
            const at = baseline(r) + face.lineAt * pt;
            if (r.width) line(X(r.left), at, X(r.right), at, Math.max(0.5, UNDERLINE * pt), ink);
          }
        }
        const show = async (from, to, withSpace) => {
          range.setStart(node, from); range.setEnd(node, to);
          const r = range.getClientRects()[0];
          const word = node.data.slice(from, to);
          if (!r || !r.width) return;
          const ids = [...word].map((c) => [face.glyph(c.codePointAt(0) > 0xFFFF ? 0 : c.codePointAt(0)), c]);
          if (ids.some(([g, c]) => !g && !/[\u200B-\u200D\uFE0F]/.test(c))) { // emoji and the like: drawn as a small picture
            const z = 4, w = Math.ceil(px * [...word].length * 1.6 + 8), h = Math.ceil(px * 1.6);
            const art = pixels(w * z, h * z, (g) => { g.scale(z, z); g.fillStyle = style.color; g.font = `${style.fontStyle} ${style.fontWeight} ${px}px ${style.fontFamily}`; g.fillText(word, 0, px * 1.2); });
            const id = await pixelImage(art);
            used.set(`I${id}`, id);
            out.push(`q ${n2(w * 0.75)} 0 0 ${n2(h * 0.75)} ${n2(X(r.left))} ${n2(baseline(r) - (h - px * 1.2) * 0.75)} cm /I${id} Do Q`);
            return;
          }
          if (withSpace) ids.push([face.glyph(32), ' ']);
          ids.forEach(([g, c]) => face.used.set(g, c));
          out.push(`BT ${ink} rg /${names[key]} ${n2(pt)} Tf ${n2(X(r.left))} ${n2(baseline(r))} Td <${ids.map(([g]) => hex4(g)).join('')}> Tj ET`);
        };
        for (const m of node.data.matchAll(/[^\s\u200B]+/g)) {
          const from = m.index, to = from + m[0].length;
          range.setStart(node, from); range.setEnd(node, to);
          const rects = [...range.getClientRects()].filter((r) => r.width);
          if (rects.length < 2) { await show(from, to, /\s/.test(node.data[to] || '')); continue; }
          // a word too long for its line: one piece per line
          let start = from, top = null;
          for (let i = from; i < to; i++) {
            range.setStart(node, i); range.setEnd(node, i + 1);
            const r = range.getClientRects()[0];
            if (!r || !r.width) continue;
            if (top !== null && Math.abs(r.top - top) > r.height / 2) { await show(start, i); start = i; }
            top = r.top;
          }
          await show(start, to);
        }
      }

      // Neighbouring cells share a border but report it up to a pixel apart; draw it once, in one place.
      const edges = new Map(); // table -> where its columns and rows meet, and the pieces of line between them
      const snap = (list, v) => { const near = list.find((e) => Math.abs(e - v) < 1.2); if (near !== undefined) return near; list.push(v); return v; };
      function borders(td, r) {
        const table = td.closest('table');
        if (!edges.has(table)) edges.set(table, { x: [], y: [], across: new Map(), down: new Map() });
        const e = edges.get(table);
        const l = snap(e.x, r.left), t = snap(e.y, r.top), rt = snap(e.x, r.right), b = snap(e.y, r.bottom);
        const add = (lines, at, from, to) => { if (!lines.has(at)) lines.set(at, []); lines.get(at).push([from, to]); };
        add(e.across, t, l, rt); add(e.across, b, l, rt); add(e.down, l, t, b); add(e.down, rt, t, b);
      }
      // Once all cells are filled, each line of the grid is drawn once, from end to end.
      function grid(table) {
        const e = edges.get(table);
        if (!e) return;
        const joined = (pieces) => pieces.sort((a, b) => a[0] - b[0]).reduce((all, [from, to]) => {
          const last = all[all.length - 1];
          if (last && from <= last[1] + 0.01) last[1] = Math.max(last[1], to); else all.push([from, to]);
          return all;
        }, []);
        out.push('q 2 J'); // square ends close the corners
        e.across.forEach((pieces, y) => joined(pieces).forEach(([from, to]) => line(X(from), Y(y), X(to), Y(y), 0.5, '0 0 0')));
        e.down.forEach((pieces, x) => joined(pieces).forEach(([from, to]) => line(X(x), Y(from), X(x), Y(to), 0.5, '0 0 0')));
        out.push('Q');
      }

      async function walk(el) {
        for (const n of el.childNodes) {
          if (n.nodeType === 3) { await text(n); continue; }
          if (n.tagName === 'IMG') { const r = n.getBoundingClientRect(); place(await picture(n), r); if (n.classList.contains('edged')) out.push(`${colour(`#${Docx.EDGE}`)} RG 0.5 w ${n2(X(r.left))} ${n2(Y(r.bottom))} ${n2(r.width * k)} ${n2(r.height * k)} re S`); continue; }
          if (n.tagName === 'COLGROUP') continue;
          const r = n.getBoundingClientRect();
          if (n.tagName === 'TD') { const c = colour(getComputedStyle(n).backgroundColor); if (c) fill(r.left, r.top, r.right, r.bottom, c); }
          if (n.className === 'rule') line(X(r.left), Y((r.top + r.bottom) / 2), X(r.right), Y((r.top + r.bottom) / 2), Docx.RULE, '0 0 0');
          if (n.className === 'foot') out.push(`0.651 G 0.5 w ${n2(X(r.left))} ${n2(Y(r.top))} m ${n2(X(r.right))} ${n2(Y(r.top))} l S`);
          await walk(n);
          if (n.tagName === 'TD' && !n.closest('.cols')) borders(n, r);
          if (n.tagName === 'TABLE') grid(n);
        }
      }
      await walk(page);

      const content = await packed('', enc.encode(out.join('\n')));
      const xobjects = [...used].map(([name, id]) => `/${name} ${id} 0 R`).join(' ');
      const fonts = Object.entries(names).map(([f, name]) => `/${name} ${fontIds[f]} 0 R`).join(' ');
      pageIds.push(object(`<</Type /Page /Parent ${tree} 0 R /MediaBox [0 0 ${n2(W)} ${n2(H)}] /Contents ${content} 0 R /Resources <</Font <<${fonts}>> /XObject <<${xobjects}>>>>>>`));
    }

    for (const [key, id] of Object.entries(fontIds)) {
      const f = faces[key], name = `PracticalSerif-${key}`;
      const file = await packed(`/Length1 ${f.bytes.length}`, f.bytes);
      const desc = object(`<</Type /FontDescriptor /FontName /${name} /Flags ${key.includes('talic') ? 70 : 6} /FontBBox [${f.box.join(' ')}] /ItalicAngle ${key.includes('talic') ? -16 : 0} /Ascent ${n2(f.ascent)} /Descent ${n2(f.descent)} /CapHeight 662 /StemV ${key.startsWith('bold') ? 140 : 80} /FontFile2 ${file} 0 R>>`);
      const glyphs = [...f.used].sort((a, b) => a[0] - b[0]);
      const cid = object(`<</Type /Font /Subtype /CIDFontType2 /BaseFont /${name} /CIDSystemInfo <</Registry (Adobe) /Ordering (Identity) /Supplement 0>> /FontDescriptor ${desc} 0 R /CIDToGIDMap /Identity /W [${glyphs.map(([g]) => `${g} [${n2(f.width(g))}]`).join(' ')}]>>`);
      let map = '/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CIDSystemInfo <</Registry (Adobe) /Ordering (UCS) /Supplement 0>> def /CMapName /Adobe-Identity-UCS def /CMapType 2 def 1 begincodespacerange <0000> <ffff> endcodespacerange\n';
      for (let i = 0; i < glyphs.length; i += 100) {
        const some = glyphs.slice(i, i + 100);
        map += `${some.length} beginbfchar\n${some.map(([g, c]) => `<${hex4(g)}> <${hex4(c.charCodeAt(0))}>`).join('\n')}\nendbfchar\n`;
      }
      const uni = await packed('', enc.encode(`${map}endcmap CMapName currentdict /CMap defineresource pop end end`));
      write(id, `<</Type /Font /Subtype /Type0 /BaseFont /${name} /Encoding /Identity-H /DescendantFonts [${cid} 0 R] /ToUnicode ${uni} 0 R>>`);
    }
    write(catalog, `<</Type /Catalog /Pages ${tree} 0 R>>`);
    write(tree, `<</Type /Pages /Count ${pageIds.length} /Kids [${pageIds.map((i) => `${i} 0 R`).join(' ')}]>>`);
    const info = object(`<</Title <feff${[...Array(title.length).keys()].map((i) => hex4(title.charCodeAt(i))).join('')}>>>`);
    const xref = size;
    put(`xref\n0 ${offsets.length + 1}\n0000000000 65535 f \n${offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<</Size ${offsets.length + 1} /Root ${catalog} 0 R /Info ${info} 0 R>>\nstartxref\n${xref}\n%%EOF\n`);
    return new Blob(parts, { type: 'application/pdf' });
  }

  root.Pdf = { build, jpegInfo };
})(this);
