// Turns a practical or a report (plain object) into a .docx in the TCET format.
// Measurements and paragraph formatting are copied from "EXP 10 - NWT.docx" and the two sample reports.
(function (root) {
  'use strict';

  const EMU_PER_TWIP = 635;
  // Page sizes and margins in twips (1/20 pt). colRight is the right margin of two-column code.
  const PAGES = {
    practical: { w: 12240, h: 15840, top: 1440, right: 1041, bottom: 993, left: 993, header: 144, footer: 720, colRight: 758 },
    report: { w: 11909, h: 16834, top: 1872, right: 1181, bottom: 1037, left: 1181, header: 230, footer: 432, colRight: 1181 },
  };
  // "Visually clean": narrower margins, and the college banner in its own shape across the text, a quarter inch down. The space for
  // text is a little lower than in the usual pages but wider. `banner` is its distance from the top of the page.
  const CLEAN_PAGES = {
    practical: { w: 12240, h: 15840, top: 2190, right: 720, bottom: 580, left: 720, header: 144, footer: 120, colRight: 720, banner: 360 },
    report: { w: 11909, h: 16834, top: 2110, right: 900, bottom: 1037, left: 900, header: 230, footer: 432, colRight: 900, banner: 360 },
  };
  // Word keeps text above the footer, which is an empty line in practicals, so that has to fit in the bottom margin.
  const BANNER_SHAPE = 2394 / 362; // width / height of the picture; the college template squeezes it
  const sheetOf = (d) => (d.clean ? CLEAN_PAGES : PAGES)[kindOf(d)];
  const FOOTER = 'Department of Artificial Intelligence & Data Science  |  TCET';
  const EDGE = 'B4BAC8'; // the thin line around pictures in "Visually clean"
  const SHORT_FILE = 6; // lines; these stay in one column and are never split across pages
  // Point sizes in the college format. Each practical or report can override them.
  const SIZES = {
    practical: { titleSize: 14, headSize: 12, textSize: 12, codeSize: 10 },
    industry: { titleSize: 20, headSize: 16, subSize: 14, textSize: 12, codeSize: 10 },
    pbl: { titleSize: 16, headSize: 16, subSize: 13, textSize: 12, codeSize: 10 },
  };
  const MAX_HEIGHT = { full: 4600000, half: 3600000 };
  // "Fewer pages": sizes for pictures whose size was not picked, as [share of the text width, greatest height].
  const PICTURE_STEPS = [[1, 4600000], [0.85, 4000000], [0.7, 3400000], [0.6, 2900000], [0.485, 2500000]];
  // Margin between pictures in twips: at least 8 pt, up to 30 pt where a row has room. Rows are 8 pt apart.
  const PICTURE_GAP = 160, WIDEST_GAP = 600;
  const CODE_STEPS = [10, 9, 8]; // the same for code, unless its size was changed by hand
  const GAP_STEPS = [100, 60], CLEAN_GAPS = [170, 100, 60]; // twips between the headings of a practical
  // "Points in two columns": the space between them in twips, and the most lines one column may have before a new pair starts.
  const COLUMN_GAP = 284, TALLEST_COLUMN = 10;
  const RULE = 0.75; // points, how thick those lines are; preview.css has the same
  const RULE_STEPS = [1.5, 1.25]; // between the ruled lines of the conclusion, unless changed by hand

  // ---------- small XML helpers ----------

  const esc = (s) => String(s)
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  function run(text, f = {}) {
    const props =
      (f.b ? '<w:b/><w:bCs/>' : '') + (f.i ? '<w:i/><w:iCs/>' : '') +
      (f.sz ? `<w:sz w:val="${f.sz}"/><w:szCs w:val="${f.sz}"/>` : '') +
      (f.u ? '<w:u w:val="single"/>' : '');
    return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  }

  // **bold**, *italic* and `command` (italic, as in the references)
  const INLINE = /\*\*(.+?)\*\*|`([^`]+)`|(?<![\w*])\*(?![\s*])([^*]+?)(?<![\s*])\*(?![\w*])/g;
  function inline(text, base = {}) {
    let out = '', at = 0;
    for (const m of text.matchAll(INLINE)) {
      if (m.index > at) out += run(text.slice(at, m.index), base);
      out += m[1] !== undefined ? run(m[1], { ...base, b: true }) : run(m[2] ?? m[3], { ...base, i: true });
      at = m.index + m[0].length;
    }
    return at < text.length ? out + run(text.slice(at), base) : out;
  }

  // Paragraphs stay objects until the end so a section break can be attached to the last one.
  const para = (runs = '', o = {}) => ({ runs, line: 240, after: 0, jc: 'both', ...o });

  function paraXml(p) {
    return '<w:p><w:pPr>' +
      (p.keepNext ? '<w:keepNext/>' : '') +
      (p.newPage ? '<w:pageBreakBefore/>' : '') +
      (p.num ? `<w:numPr><w:ilvl w:val="${p.level || 0}"/><w:numId w:val="${p.num}"/></w:numPr>` : '') +
      (p.border || '') +
      (p.tabs ? `<w:tabs>${p.tabs.map((x) => `<w:tab w:val="center" w:pos="${Math.round(x)}"/>`).join('')}</w:tabs>` : '') +
      `<w:spacing ${p.before ? `w:before="${p.before}" ` : ''}w:after="${p.after}" w:line="${p.line}" w:lineRule="auto"/>` +
      (p.jc ? `<w:jc w:val="${p.jc}"/>` : '') +
      (p.alignTop ? '<w:textAlignment w:val="top"/>' : '') +
      (p.outline !== undefined ? `<w:outlineLvl w:val="${p.outline}"/>` : '') +
      (p.markSize ? `<w:rPr><w:sz w:val="${p.markSize}"/><w:szCs w:val="${p.markSize}"/></w:rPr>` : '') +
      (p.sect || '') +
      `</w:pPr>${p.runs}</w:p>`;
  }

  function sectPr(g, { first, continuous, columns = 1 }) {
    return '<w:sectPr>' +
      (first ? '<w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/>' : '') +
      (continuous ? '<w:type w:val="continuous"/>' : '') +
      `<w:pgSz w:w="${g.w}" w:h="${g.h}"/>` +
      `<w:pgMar w:top="${g.top}" w:right="${columns > 1 ? g.colRight : g.right}" w:bottom="${g.bottom}" w:left="${g.left}" w:header="${g.header}" w:footer="${g.footer}" w:gutter="0"/>` +
      (columns > 1 ? `<w:cols w:num="${columns}" w:space="284"/>` : '<w:cols w:space="720"/>') +
      '</w:sectPr>';
  }

  // ---------- pictures ----------

  // Until a size is picked, a lone screenshot is full width and several go two per row.
  const effectiveSize = (img, list) => img.size || (list.length === 1 ? 'full' : 'half');

  const isCompact = (d) => d.compact !== false;
  const inColumns = (d) => isCompact(d) && !!d.columns; // "Points in two columns"

  // About how many lines a text takes, from the letter widths of Times in thousandths, space to "~".
  const WIDTHS = [250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
    921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
    333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541];
  function linesIn(runs, size, width) { // `width` in points
    const words = [0]; // the width of each
    for (const [, props, text] of runs.matchAll(/<w:r>(?:<w:rPr>(.*?)<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t>/g)) {
      const bold = (props || '').includes('<w:b/>') ? 1.06 : 1;
      text.replace(/&(amp|lt|gt|quot);/g, (_, n) => ({ amp: '&', lt: '<', gt: '>', quot: '"' }[n])).split(/( )/).forEach((piece) => {
        if (piece === ' ') { words.push(0); return; }
        words[words.length - 1] += [...piece].reduce((w, c) => w + (WIDTHS[c.charCodeAt(0) - 32] || 600), 0) * bold * size / 1000;
      });
    }
    let lines = 1, used = 0;
    for (const w of words) {
      if (used && used + w > width) { lines++; used = 0; }
      used += w + size / 4;
      if (w > width) { lines += Math.ceil(w / width) - 1; used = w % width; }
    }
    return lines;
  }
  // "Visually clean": how far spacing may open up to fill the pages, at step.loose = 1. Sizes set by hand are kept.
  const LOOSEST = { line: 1.3, code: 1.2, after: 80, itemAfter: 40, before: 220, minor: 90, cell: 80, marks: 1.4, rules: 4 / 3 };
  // With "Fewer pages", text starts on the line of its heading. Practicals do so unless told not to, reports only if asked.
  const besideOf = (d) => d.beside ?? kindOf(d) === 'practical';

  // The parts of a practical in the college order. `d.order` rearranges them and also holds the ids of
  // the user's own headings, which are in `d.extra` as { id, name, text, images, files }.
  const PARTS = ['aim', 'objective', 'tools', 'theory', 'applications', 'procedure', 'code', 'output', 'result', 'lo', 'co', 'conclusion', 'viva', 'faculty'];
  function orderOf(d) {
    const own = (d.extra || []).map((s) => s.id);
    const order = [...new Set(d.order || [])].filter((k) => PARTS.includes(k) || own.includes(k));
    PARTS.forEach((k, i) => { if (!order.includes(k)) order.splice(i ? order.indexOf(PARTS[i - 1]) + 1 : 0, 0, k); });
    own.forEach((k) => { if (!order.includes(k)) order.splice(order.indexOf('conclusion'), 0, k); });
    return order;
  }

  // What may be tightened to save a page, each from the college look to the smallest. The preview picks the values.
  // The college headings that can hold pictures. In all but the output, "[image 1]" in the text says where each goes.
  const PICTURE_PARTS = ['objective', 'tools', 'theory', 'applications', 'procedure', 'output', 'result', 'lo', 'co', 'conclusion', 'viva'];
  const picturesOf = (d, part) => (part === 'theory' ? d.theoryImages : part === 'output' ? d.images : (d.pics || {})[part]) || [];
  // What is typed under a heading of a practical. The learning objective has a second box, for text without bullets.
  const typedIn = (d, part) => [part === 'objective' && d.objectiveText, d[part]].filter(Boolean).join('\n');
  const isRemoved = (d, part) => (d.hidden || []).includes(part); // a college heading the user took out; its content is kept
  const lineSpaceOf = (d) => Math.min(3, Math.max(1, +d.lineSpace || 1.5)); // between the ruled lines of the conclusion

  // The conclusion is ruled lines for handwriting until something is typed.
  const isRuled = (d) => !isRemoved(d, 'conclusion') && !(d.conclusion || '').trim() && !picturesOf(d, 'conclusion').length;

  function fitChoices(d) {
    if (!isCompact(d)) return {};
    const practical = kindOf(d) === 'practical';
    const inUse = (part, list) => (isRemoved(d, part) ? [] : list);
    const parts = practical ? [{ images: PICTURE_PARTS.flatMap((k) => inUse(k, picturesOf(d, k))), files: inUse('code', d.files) }, ...(d.extra || [])] : d.sections || [];
    const out = {};
    if (besideOf(d)) out.lists = [0, 1]; // lists start below their heading, or beside it if that saves a page
    if (parts.some((p) => (p.images || []).some((i) => !i.size && !i.width))) out.picture = PICTURE_STEPS.map((_, i) => i);
    if (sizesOf(d).codeSize === CODE_STEPS[0] && parts.some((p) => (p.files || []).some((f) => (f.code || '').trim()))) out.codeSize = CODE_STEPS;
    if (practical && !isRemoved(d, 'faculty')) out.marks = [1, 0.55]; // row height of the faculty marks table
    if (practical && isRuled(d) && lineSpaceOf(d) === RULE_STEPS[0]) out.rules = RULE_STEPS;
    if (practical) out.gap = d.clean ? CLEAN_GAPS : GAP_STEPS;
    return out;
  }

  function fit(img, size, textWidth) {
    const maxW = Math.floor(textWidth * EMU_PER_TWIP * (size === 'full' ? 1 : 0.485));
    const scale = Math.min(maxW / img.w, MAX_HEIGHT[size] / img.h);
    return { cx: Math.round(img.w * scale), cy: Math.round(img.h * scale) };
  }

  function pictureRun(id, { cx, cy }, clear, edge) {
    const clr = '<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>';
    return '<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>' +
      `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${1000 + id}" name="Picture ${id}"/>` +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      `<pic:nvPicPr><pic:cNvPr id="${1000 + id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="rIdImg${id}">${clear ? clr : ''}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${edge ? `<a:ln w="6350"><a:solidFill><a:srgbClr val="${EDGE}"/></a:solidFill></a:ln>` : ''}</pic:spPr>` +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  }

  // ---------- text -> lines ----------

  const linesOf = (s) => (s || '').replace(/\r\n?/g, '\n').split('\n').map((l) => l.replace(/\s+$/, '')).filter((l) => l.trim());
  const lineNumbers = (s) => (s || '').replace(/\r\n?/g, '\n').split('\n').flatMap((l, i) => (l.trim() ? [i] : [])); // where linesOf found them
  const BULLET = /^(\s*)[-*•●▪○◦]\s+(.*)$/;
  const NUMBER = /^(\s*)(\d{1,3})[.)]\s+(.*)$/;
  const unmark = (l) => l.trim().replace(/^[-*•●▪○◦]\s+/, '').replace(/^\d{1,3}[.)]\s+/, '');
  // Accepts "LO 7.1:", "**LO7.1** ", "CO8.2 -" and drops it; the app numbers these itself.
  const unlabel = (l) => unmark(l).replace(/^\**\s*[LC]O\s*\d+(\.\d+)?\s*\**\s*[:.\-–]?\s*\**\s*/i, '');

  const kindOf = (d) => (d.kind === 'report' ? 'report' : 'practical');
  const defaultSizes = (d) => SIZES[kindOf(d) === 'practical' ? 'practical' : d.layout] || SIZES.industry;
  const sizesOf = (d) => Object.fromEntries(Object.entries(defaultSizes(d)).map(([k, v]) => [k, Math.min(40, Math.max(6, +d[k] || v))]));
  const hasContent = (s) => !!((s.text || '').trim() || (s.images || []).length || (s.files || []).some((f) => (f.code || '').trim()));

  // ---------- document ----------

  // `pageOf` (bookmark -> page number) fills in a report's contents page; the preview works it out.
  // `step` holds one value for each of fitChoices(d). For "Visually clean" it also has `loose`, from 0 to 1,
  // `extra`: the twips to add above single blocks, by their place in the document, and `breaks`: the blocks that start a page.
  // `single` keeps lists in one column.
  function buildDocument(d, tpl, pageOf = {}, step = {}) {
    const report = kindOf(d) === 'report';
    const compact = isCompact(d);
    const beside = compact && besideOf(d);
    const geo = sheetOf(d);
    const textWidth = geo.w - geo.left - geo.right;
    const blocks = [];
    const from = []; // the part of the form each block comes from, for the preview
    let part = report ? 'cover' : 'title';
    let span = []; // the first and last line of its text, or picture of the output, that the next block shows
    let figures = 0;
    const images = [];
    const lists = []; // start number of each numbered list; numId = index + 2 (1 is the bullet list)
    let sections = 0;
    let before = 0;
    const tableFill = !report ? 'D9EAF7' : d.layout === 'pbl' ? 'F0F0F0' : 'D9E2F3';
    const { titleSize, headSize, subSize = headSize, textSize, codeSize: fullCode } = sizesOf(d);
    const codeSize = step.codeSize || fullCode;
    const loosen = (k) => 1 + (LOOSEST[k] - 1) * (step.loose || 0);
    const head = { b: true, sz: headSize * 2 };

    const push = (b) => { blocks.push(b); from.push({ part, line: span[0], end: span[1] }); };
    // A heading that is not printed yet, because the text under it may start on its line: { runs, o, line }.
    let lead = null;
    const flushLead = () => { // nothing could: the heading gets a line of its own
      if (!lead) return;
      const { runs, o, line } = lead, was = span;
      lead = null;
      span = line === undefined ? [] : [line, line];
      add(runs, o);
      span = was;
    };
    // Adds a line of text, beside the heading if one is waiting. There its bullet or number, `mark`, is typed out.
    const addText = (runs, o = {}, mark = '') => {
      if (!lead) return add(runs, o);
      const { runs: name, line, o: { keepNext, after, outline, ...kept } } = lead, { num, level, ...rest } = o;
      lead = null;
      if (line !== undefined) span = [line, span[1]];
      const b = add(name + run(mark ? ` ${mark} ` : ' ') + runs, { ...kept, jc: 'both', ...rest });
      if (mark && num) b.apart = { name, first: { runs, num, level, ...rest } }; // for twoColumns(), which may take the two apart again
      return b;
    };
    const add = (runs, o) => {
      flushLead();
      const p = para(runs, { before, ...o });
      const last = blocks[blocks.length - 1];
      if (report && p.before && last && last.after) { p.before = Math.max(p.before, last.after); last.after = 0; } // Word would add the two up
      before = 0;
      push(p);
      return p;
    };
    // One empty line before whatever comes next. Unlike a blank paragraph, Word drops it at the top of a page.
    const gap = () => { before = compact ? step.gap || GAP_STEPS[0] : 23 * textSize; };
    const blank = (o) => add('', o);
    const heading = (label, extra = '', o = {}) => add(run(label, { ...head, u: true }) + extra, { keepNext: true, ...o });
    const isBeside = (s) => beside && !(s ? s.below : (d.below || []).includes(part)); // `s` is an own heading or a report section
    const startHeading = (label, s) => { if (isBeside(s)) lead = { runs: run(label, { ...head, u: true }), o: { keepNext: true } }; else heading(label); };
    const itemGap = report && !compact ? { after: 60 } : {};
    const bullet = (t, level = 0) => { listStarts(); return addText(inline(t), { num: 1, level, ...itemGap }, '•'); };
    // All items of a list line up: none of them shares the line of the heading, unless that saves a page.
    const listStarts = () => { if (!step.lists) flushLead(); };
    const newList = (start = 1) => lists.push(start) + 1;

    function endSection(columns) {
      flushLead();
      const last = blocks[blocks.length - 1];
      const target = !last || typeof last === 'string' || last.sect ? blank() : last;
      target.sect = sectPr(geo, { first: sections === 0, continuous: sections > 0, columns });
      sections++;
    }

    // Adds one row of pictures, [{ img, cx, cy }], with the captions of those that have one in a line below it.
    const sides = ['left', 'center', 'right'], sideOf = (r) => sides.indexOf(r.img.align || 'center');
    function addRow(row, last) {
      const n = row.length, width = textWidth - 20; // 1 pt to spare, so that Word never wraps the row
      const twips = row.reduce((sum, r) => sum + r.cx, 0) / EMU_PER_TWIP;
      // Sizes picked by hand may fill the whole width. The margins then come out of the pictures.
      const k = n > 1 ? Math.min(1, (width - PICTURE_GAP * (n - 1)) / twips) : 1;
      const free = width - twips * k;
      const mixed = row.some((r) => sideOf(r) !== sideOf(row[0]));
      if (mixed) row = [...row].sort((a, b) => sideOf(a) - sideOf(b));
      // The free width is shared evenly between and around the pictures. If they are on different sides, it all goes between.
      const gap = mixed ? free / (n - 1) : Math.min(WIDEST_GAP, Math.max(PICTURE_GAP, free / (n + 1)));
      const space = `<w:r><w:rPr><w:spacing w:val="${Math.max(0, Math.floor(gap - textSize * 5))}"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>`; // a space is a quarter of the text size wide
      const runs = row.map((r) => pictureRun(images.push(r.img), { cx: Math.floor(r.cx * k), cy: Math.floor(r.cy * k) }, d.clearWhite, d.clean)).join(space);
      const jc = mixed ? 'left' : sides[sideOf(row[0])], after = !last ? PICTURE_GAP : compact ? 60 : 100;
      const labels = row.map((r) => ((r.img.caption || '').trim() ? `Fig. ${++figures}: ${r.img.caption.trim()}` : ''));
      const any = labels.some(Boolean), sz = Math.max(6, textSize - 1) * 2;
      add(runs, { jc, after: any ? 20 : after, alignTop: true, keepNext: any });
      if (!any) return;
      // Each caption goes under the middle of its picture, if all are short enough for that.
      const wide = row.map((r) => r.cx * k / EMU_PER_TWIP), total = wide.reduce((a, b) => a + b, 0) + gap * (n - 1);
      let x = { left: 0, center: (textWidth - total) / 2, right: textWidth - total }[jc];
      const middles = wide.map((w) => { const at = x + w / 2; x += w + gap; return at; });
      const fits = n > 1 && labels.every((l, i) => l.length * sz / 2 * 0.5 * 20 < wide[i]);
      if (fits) {
        const shown = labels.flatMap((l, i) => (l ? [i] : []));
        add(shown.map((i) => run(labels[i], { sz }).replace('<w:t ', '<w:tab/><w:t ')).join(''), { jc: 'left', after, tabs: shown.map((i) => middles[i]) });
      } else add(run(labels.filter(Boolean).join('      '), { sz }), { jc: mixed ? 'center' : jc, after });
    }

    // As many pictures per row as fit. A picked size is kept; the others follow the current step.
    function packImages(list) {
      const space = PICTURE_GAP * EMU_PER_TWIP, width = textWidth * EMU_PER_TWIP;
      before = Math.max(before, 60);
      const [share, tallest] = PICTURE_STEPS[step.picture || 0];
      const page = (geo.h - geo.top - geo.bottom) * EMU_PER_TWIP * 0.93; // the tallest a picture sized by hand can be
      let row = [], used = 0; // [{ img, cx, cy }] and their widths together
      const flush = (last) => {
        if (part === 'output') span = [list.indexOf(row[0].img), list.indexOf(row[row.length - 1].img)];
        addRow(row, last);
        row = []; used = 0;
      };
      for (const img of list) {
        let size;
        if (img.width) {
          const k = Math.min(width * Math.min(1, img.width) / img.w, page / img.h);
          size = { cx: Math.round(img.w * k), cy: Math.round(img.h * k) };
        } else if (img.size) size = fit(img, img.size, textWidth);
        else {
          const several = list.length > 1;
          const k = Math.min(width * (several ? Math.min(share, 0.485) : share) / img.w, (several ? Math.min(tallest, MAX_HEIGHT.half) : tallest) / img.h, 9525); // 9525: actual size, never blown up
          size = { cx: Math.round(img.w * k), cy: Math.round(img.h * k) };
        }
        const byHand = img.width && row.every((r) => r.img.width);
        if (row.length && used + size.cx + (byHand ? 0 : space * row.length) > width * (byHand ? 1.001 : 1)) flush();
        row.push({ img, ...size });
        used += size.cx;
      }
      if (row.length) flush(true);
    }

    function placeImages(list) {
      flushLead();
      if (compact) { packImages(list); return; }
      if (list.some((img) => img.width || img.align)) { packImages(list.map((img) => (img.width ? img : { ...img, size: effectiveSize(img, list) }))); return; }
      const pics = list.map((img) => { const size = effectiveSize(img, list); return { img, size, ...fit(img, size, textWidth) }; });
      for (let i = 0; i < pics.length;) {
        const n = pics[i].size === 'half' && pics[i + 1] && pics[i + 1].size === 'half' ? 2 : 1;
        if (part === 'output') span = [i, i + n - 1];
        addRow(pics.slice(i, i + n), i + n === pics.length);
        i += n;
      }
    }

    // rows hold ready-made runs; the first row is the heading
    function grid(rows, { widths, fill = 'D9EAF7', jc = 'left', height = 0, centre = false, pad = 0 }) {
      flushLead();
      const edge = (n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
      push(`<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/>${centre ? '<w:jc w:val="center"/>' : ''}<w:tblBorders>` +
        ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge).join('') +
        '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' +
        widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid>' +
        rows.map((r, ri) => `<w:tr><w:trPr><w:cantSplit/>${height ? `<w:trHeight w:val="${height}"/>` : ''}</w:trPr>` + widths.map((w, ci) =>
          `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${ri === 0 ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>` +
          paraXml(para(r[ci] || '', { jc, before: pad, after: pad })) + '</w:tc>').join('') + '</w:tr>').join('') +
        '</w:tbl>');
      blank({ markSize: 8 });
    }

    function table(rows) {
      const cells = rows.map((r) => r.trim().replace(/^\||\|$/g, '').split('|').map((c) => c.trim()))
        .filter((r) => !r.every((c) => /^:?-+:?$/.test(c)));
      const cols = Math.max(...cells.map((r) => r.length));
      grid(cells.map((r, ri) => r.map((c) => inline(c, { b: ri === 0 }))), { widths: Array(cols).fill(Math.floor(textWidth / cols)), fill: tableFill, pad: Math.round(LOOSEST.cell * (step.loose || 0)) });
    }

    // If line i says "[image n]", places that picture and gives the last line it used. Otherwise -1.
    const MARKER = /^\[image (\d+)\]$/i;
    function markedPicture(lines, nos, i, pics, used) {
      let m = lines[i].trim().match(MARKER);
      if (!m) return -1;
      const group = [], first = i;
      for (;;) {
        const img = pics[m[1] - 1];
        if (img && !used.has(img)) { used.add(img); group.push(compact || img.width ? img : { ...img, size: img.size || 'full' }); }
        m = (lines[i + 1] || '').trim().match(MARKER); // markers on consecutive lines share rows
        if (m && !compact && !(img && img.width && (pics[m[1] - 1] || {}).width)) m = null; // without "Fewer pages", only if sized by hand
        if (!m) break;
        i++;
      }
      span = [nos[first], nos[i]];
      placeImages(group);
      return i;
    }
    // Calls fn(line, n) for each line of a list, with its pictures in between and the unplaced ones after it.
    function eachLine(text, pics, fn) {
      const lines = linesOf(text), nos = lineNumbers(text), used = new Set();
      let n = 0;
      for (let i = 0; i < lines.length; i++) {
        const to = markedPicture(lines, nos, i, pics, used);
        if (to >= 0) { i = to; continue; }
        span = [nos[i], nos[i]];
        fn(lines[i], n++);
      }
      span = [];
      const rest = pics.filter((p) => !used.has(p));
      if (rest.length) placeImages(rest);
    }

    // Free text: paragraphs, "- " bullets, "1. " numbering, | tables |, [image 1], ``` code ```
    // `number` gives the number for each sub-heading of a numbered report section.
    const SUB = /^\s*#{1,6}\s+(.*)$/;
    const isPlain = (l) => !!l && !SUB.test(l) && !BULLET.test(l) && !NUMBER.test(l) && !MARKER.test(l.trim()) && !/^\s*(\||```|~~~)/.test(l);
    function rich(text, pics = [], number, runOn = beside) {
      const lines = linesOf(text), nos = lineNumbers(text);
      const used = new Set();
      let list = 0, broken = true;
      for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        const to = markedPicture(lines, nos, i, pics, used);
        if (to >= 0) { i = to; continue; }
        span = [nos[i], nos[i]];
        if (/^\s*\|.*\|$/.test(line)) {
          let end = i;
          while (end + 1 < lines.length && /^\s*\|.*\|$/.test(lines[end + 1])) end++;
          span = [nos[i], nos[end]];
          table(lines.slice(i, end + 1));
          i = end;
          continue;
        }
        if (/^\s*(```|~~~)/.test(line)) {
          const code = [], first = nos[i];
          while (++i < lines.length && !/^\s*(```|~~~)/.test(lines[i])) code.push(lines[i]);
          span = [first, nos[Math.min(i, nos.length - 1)]];
          code.forEach((l) => add(run(l.replace(/\t/g, '    '), { sz: codeSize * 2 }), { code: true, jc: '', markSize: codeSize * 2 }));
          if (report && code.length) before = 120;
          continue;
        }
        // In reports "2.1 Background" on its own line is a sub-heading as well.
        const sub = line.match(SUB) || (report && line.length < 90 && line.match(/^\s*\**(\d+(?:\.\d+)+\.?\s+.*[^.\s])$/));
        const b = line.match(BULLET);
        const n = line.match(NUMBER);
        if (sub) {
          const name = sub[1].replace(/\*\*/g, '').trim();
          const above = d.clean ? 80 : compact && step.gap !== GAP_STEPS[1] ? 60 : 0;
          const room = above && !report && !lead && !(blocks[blocks.length - 1] || {}).keepNext ? { before: above, minor: true } : {}; // unless it follows its heading
          if (!report && runOn && isPlain(lines[i + 1])) { flushLead(); lead = { runs: run(/[:.?!]$/.test(name) ? name : `${name}:`, head), o: { keepNext: true, ...room }, line: nos[i] }; }
          else if (!report) add(run(name, head), { keepNext: true, ...room });
          else {
            flushLead();
            const top = blocks[blocks.length - 1].outline === 0; // straight after the section heading
            add(run(number ? `${number()} ${name.replace(/^\d+(\.\d+)*[.)]?\s+/, '')}` : name, { b: true, sz: subSize * 2 }), { keepNext: true, before: top ? 0 : compact ? 80 : 200, after: compact ? 20 : 60, outline: 1 });
          }
          broken = true;
        }
        else if (b) bullet(b[2], b[1].replace(/\t/g, '  ').length >= 2 ? 1 : 0);
        else if (n) {
          listStarts();
          if (!list || lead || (n[2] === '1' && broken)) list = newList(+n[2] + (lead ? 1 : 0)); // beside a heading the first number is typed out
          broken = false;
          addText(inline(n[3]), { num: list, ...itemGap }, `${n[2]}.`);
        } else { addText(inline(line.trim()), report ? { after: compact ? 40 : 120 } : {}); broken = true; }
      }
      span = [];
      const rest = pics.filter((p) => !used.has(p));
      if (rest.length) placeImages(rest);
    }

    const section = (label, body) => { startHeading(label); body(); flushLead(); gap(); };
    const filled = (s) => linesOf(s).length > 0;
    const has = (key) => filled(typedIn(d, key)) || picturesOf(d, key).length > 0;

    // Each file is a name plus its code in two columns, or one if it is short.
    function codeFiles(list, name) {
      const files = (list || []).filter((f) => (f.code || '').trim());
      files.forEach((f, i) => {
        name(f, i, files.length);
        let code = f.code.replace(/\r\n?/g, '\n').replace(/\t/g, '    ').split('\n').map((l) => l.replace(/\s+$/, ''));
        if (d.stripBlank !== false) code = code.filter((l) => l);
        while (code.length && !code[0]) code.shift();
        while (code.length && !code[code.length - 1]) code.pop();
        const oneCol = f.oneCol || code.length <= SHORT_FILE;
        if (!oneCol) endSection(1);
        code.forEach((l, n) => add(l ? run(l, { sz: codeSize * 2 }) : '', { code: true, jc: '', markSize: codeSize * 2, keepNext: code.length <= SHORT_FILE && n < code.length - 1 }));
        if (!oneCol) endSection(2);
        gap();
      });
    }

    // Puts the short points of each list in two columns, where that makes the list clearly shorter.
    // The columns are the two cells of a table without lines, so Word cannot break them anywhere else.
    function twoColumns() {
      const isPoint = (b) => b && b.num && !b.sect && !b.runs.includes('<w:drawing>');
      const wide = (textWidth - COLUMN_GAP) / 2;
      const linesOfPoint = (b, w) => linesIn(b.runs, textSize, w / 20 - 36 * ((b.level || 0) + 1));
      // The best place to start the second column: [its first point, lines of the taller column].
      const cut = (points) => {
        const lines = points.map((b) => linesOfPoint(b, wide)), all = lines.reduce((a, b) => a + b, 0);
        let best = null, left = 0;
        for (let k = 1; k < points.length; k++) {
          left += lines[k - 1];
          if (points[k].level) continue; // a sub-point stays with its point
          const tall = Math.max(left, all - left);
          if (!best || tall < best[1] || (tall === best[1] && left >= all - left)) best = [k, tall];
        }
        return best;
      };
      const cell = (points, w, space) => `<w:tc><w:tcPr><w:tcW w:w="${w + space}" w:type="dxa"/>${space ? `<w:tcMar><w:right w:w="${space}" w:type="dxa"/></w:tcMar>` : ''}</w:tcPr>` +
        points.map((b) => paraXml({ ...b, jc: 'left', keepNext: false, before: 0, line: Math.round(b.line * loosen('line')), after: b.after + Math.round(LOOSEST.itemAfter * (step.loose || 0)) })).join('') + '</w:tc>';
      for (let i = 0; i < blocks.length; i++) {
        if (typeof blocks[i] === 'string' || !isPoint(blocks[i])) continue;
        let end = i;
        while (isPoint(blocks[end + 1]) && from[end + 1].part === from[i].part && (blocks[end + 1].level || blocks[end + 1].num === blocks[i].num)) end++; // one list with its sub-points
        // The lines of the taller column, or 0 if columns would not make the list clearly shorter.
        const single = (some) => some.reduce((sum, b) => sum + linesOfPoint(b, textWidth), 0);
        const tall = (some) => { const best = some.length > 2 && cut(some); return best && best[1] <= single(some) * 0.8 ? best[1] : 0; };
        // The first point may be beside the heading. It joins the others if that takes no more lines.
        const { apart } = blocks[i - 1] || {};
        if (apart) {
          const rest = blocks.slice(i, end + 1), first = para(apart.first.runs, apart.first), all = tall([first, ...rest]);
          if (all && all <= (tall(rest) || single(rest))) {
            Object.assign(blocks[i - 1], { runs: apart.name, keepNext: true });
            if (first.num > 1) lists[first.num - 2]--;
            blocks.splice(i, 0, first);
            from.splice(i, 0, from[i - 1]);
            from[i - 1] = { part: from[i].part };
            end++;
          }
        }
        const points = blocks.slice(i, end + 1), places = from.slice(i, end + 1), whole = cut(points);
        if (!tall(points)) { i = end; continue; }
        const made = [], madeFrom = [];
        for (let at = 0; at < points.length;) { // a long list becomes several pairs of columns, so that pages can break between them
          let n = points.length - at;
          if (whole[1] > TALLEST_COLUMN) for (let k = 2, t; k <= points.length - at; k++) { t = cut(points.slice(at, at + k)); if (t && t[1] > TALLEST_COLUMN) break; if (!(points[at + k] || {}).level) n = k; }
          const some = points.slice(at, at + n), spots = places.slice(at, at + n), k = (cut(some) || [some.length])[0];
          if (made.length) { made.push(para('', { markSize: 2, before: 80 })); madeFrom.push({ part: from[i].part }); }
          const w = Math.floor(wide);
          made.push(`<w:tbl><w:tblPr><w:tblW w:w="${w * 2 + COLUMN_GAP}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
            `<w:tblGrid><w:gridCol w:w="${w + COLUMN_GAP}"/><w:gridCol w:w="${w}"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(some.slice(0, k), w, COLUMN_GAP)}${k < n ? cell(some.slice(k), w, 0) : `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`}</w:tr></w:tbl>`);
          madeFrom.push({ part: from[i].part, points: spots });
          at += n;
        }
        if (typeof blocks[end + 1] === 'string') { made.push(para('', { markSize: 2 })); madeFrom.push({ part: from[i].part }); }
        // Word would join two tables in a row
        if (points[0].before || typeof blocks[i - 1] === 'string') { made.unshift(para('', { markSize: 2, before: points[0].before, keepNext: true })); madeFrom.unshift({ part: from[i].part }); }
        blocks.splice(i, points.length, ...made);
        from.splice(i, points.length, ...madeFrom);
        i += made.length - 1;
      }
    }

    if (report) reportBody(); else practicalBody();
    if (inColumns(d) && !step.single) twoColumns();
    if (step.loose) blocks.forEach((b, i) => {
      if (typeof b === 'string' || ['cover', 'contents'].includes(from[i].part)) return;
      if (b.before) b.before += Math.round((b.minor ? LOOSEST.minor : LOOSEST.before) * step.loose);
      if (b.code) b.line = Math.round(b.line * loosen('code'));
      else if (b.runs && b.line < 300 && !b.runs.includes('<w:drawing>') && from[i].part !== 'title') {
        b.line = Math.round(b.line * loosen('line'));
        b.after += Math.round((b.num ? LOOSEST.itemAfter : LOOSEST.after) * step.loose);
      }
    });
    for (const [i, more] of Object.entries(step.extra || {})) blocks[i].before += blocks[i].minor ? Math.round(more / 2) : more;
    for (const i of step.breaks || []) { blocks[i].newPage = true; blocks[i].before = 0; }

    const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + tpl.documentTag + '<w:body>' +
      blocks.map((b) => (typeof b === 'string' ? b : paraXml(b))).join('') +
      sectPr(geo, { first: sections === 0, continuous: sections > 0 }) + '</w:body></w:document>';
    return { xml, images, lists, from };

    // ---------- report ----------
    function reportBody() {
      const pbl = d.layout === 'pbl';
      const text = (k) => String(d[k] || '').trim();
      const line = (t, f = {}, o = {}) => add(run(t, f), { jc: 'center', ...o });
      const space = (n, size) => { for (let i = 0; i < n; i++) blank({ jc: 'center', markSize: size * 2 }); };
      const pt = (delta) => Math.max(6, titleSize + delta) * 2;
      const members = (d.members || []).filter((m) => (m.roll || '').trim() || (m.name || '').trim());
      const rows = (sign) => [['Roll No.', 'Name', ...(sign ? ['Signature'] : [])].map((t) => run(t, { b: true, sz: 22 })),
        ...members.map((m) => [run((m.roll || '').trim(), { sz: 22 }), run((m.name || '').trim(), { sz: 22 })])];
      const height = members.length > 6 ? 440 : 720;

      // --- cover page ---
      if (pbl) {
        space(3, 16);
        line(text('reportType') || 'Report (Project Based Learning)', { b: true, sz: pt(0) }, { after: 280 });
        const rolls = members.map((m) => (m.roll || '').trim()).filter(Boolean).join(', ');
        const bold = (t) => t && line(t, { b: true }, { after: 200 });
        bold(text('faculty') && `By Faculty: ${text('faculty')}`);
        bold(text('className'));
        bold(text('group') && `By Group No. ${text('group')}${rolls ? ` (${rolls})` : ''}`);
        bold('Project Title:');
        line(text('title'), { b: true }, { after: 120 });
        if (text('tagline')) line(text('tagline'), { b: true }, { after: 200 });
        if (members.length) {
          add(run('Team Members:'), { jc: 'left', after: 40 });
          grid(rows(true), { widths: [1400, 4700, 3300], jc: 'center', fill: tableFill, height, centre: true });
        }
        space(1, 12);
        line(`Report submitted for the subject ${text('subject') || 'Project Based Learning'}`, {}, { after: 80 });
        if (text('faculty')) line(`Under the guidance of Faculty: ${text('faculty')}`, {}, { after: 80 });
        if (text('year')) line(`A.Y. ${text('year')}`);
      } else {
        space(3, 16);
        line((text('reportType') || 'Industry Practice Project').toUpperCase(), { b: true, sz: pt(0) });
        line('REPORT', { b: true, sz: pt(-2) });
        space(2, 14);
        line(`Topic: ${text('title')}`, { b: true, sz: pt(-3) });
        if (text('tagline')) line(text('tagline'), { i: true, sz: pt(-7) });
        space(1, 12);
        const group = text('className') + (text('year') ? ` (AY ${text('year')})` : '');
        if (group.trim()) line(group.trim());
        if (text('group')) line(`Group No. ${text('group')}`);
        if (text('faculty')) line(`Under the guidance of ${text('faculty')}`);
        space(2, 12);
        if (members.length) {
          line('Group Details:', { b: true }, { after: 60 });
          grid(rows(false), { widths: [2495, 6899], jc: 'center', fill: tableFill, height, centre: true });
        }
        space(3, 12);
        line('Department of Artificial Intelligence & Data Science', { b: true, sz: pt(-7) });
        line('Thakur College of Engineering and Technology (TCET)');
        line('University of Mumbai');
        if (text('year')) line(`Academic Year ${text('year')}`, { b: true, sz: pt(-7) });
      }

      // --- contents page ---
      const list = (d.sections || []).map((s, i) => ({ ...s, part: `s${i}` })).filter(hasContent).map((s, i) => ({ ...s, name: (s.name || '').trim() || `Section ${i + 1}`, ref: `_sec${i + 1}` }));
      const heading1 = { b: true, sz: headSize * 2 };
      if (d.contents !== false && list.length) {
        part = 'contents';
        line(pbl ? 'Table of Contents' : 'INDEX', heading1, { jc: 'left', after: 160, newPage: true });
        const pageRef = (ref) => `<w:fldSimple w:instr=" PAGEREF ${ref} \\h ">${run(pageOf[ref] || '')}</w:fldSimple>`;
        grid([['Sr. No.', 'Content', 'Pg. No.'].map((t) => run(t, { b: true })), ...list.map((s, i) => [run(`${i + 1}`), run(s.name), pageRef(s.ref)])],
          { widths: [1700, textWidth - 3400, 1700], jc: 'center', fill: tableFill, height: compact ? 0 : Math.min(1000, Math.floor(12000 / (list.length + 1))) });
      }

      // --- sections ---
      list.forEach((s, i) => {
        part = s.part;
        const label = d.numbered ? `${i + 1}. ${s.name.replace(/^\d+[.)]\s*/, '').toUpperCase()}` : s.name;
        // In compact reports only the cover keeps a page to itself.
        const newPage = compact ? i === 0 && d.contents === false : i === 0 || !!d.newPages;
        if (newPage) before = 0;
        lead = { runs: `<w:bookmarkStart w:id="${i + 1}" w:name="${s.ref}"/>${run(label, heading1)}<w:bookmarkEnd w:id="${i + 1}"/>`,
          o: { jc: 'left', keepNext: true, newPage, before: newPage ? 0 : compact ? 160 : 320, after: compact ? 40 : 120, outline: 0 } };
        if (!isBeside(s)) flushLead();
        let sub = 0;
        rich(s.text, s.images || [], d.numbered ? () => `${i + 1}.${++sub}` : undefined);
        codeFiles(s.files, (f) => { if ((f.name || '').trim()) add(run(f.name.trim(), { b: true }), { jc: 'left', keepNext: true, after: 40 }); });
        flushLead();
        before = 0;
      });
    }

    // ---------- practical ----------
    function practicalBody() {
      // --- title ---
      const no = String(d.expNo || '').trim().replace(/^\d$/, '0$&');
      const title = { b: true, u: true, sz: titleSize * 2 };
      const centred = { jc: 'center', keepNext: true };
      blank({ jc: 'center', markSize: 16 });
      if (filled(d.expType)) {
        add(run(`Experiment ${no} – ${d.expType.trim()}`, title), centred);
        if (compact) before = 60; else blank(centred);
        add(run(`Title: ${(d.title || '').trim()}`, title), centred);
      } else add(run(`Experiment ${no} – ${(d.title || '').trim()}`, title), centred);
      gap();

      const outcomes = (label, intro, code, text, pics) => section(label, () => {
        addText(run(intro), { keepNext: true });
        eachLine(text, pics, (l, i) => add(run(`${code} ${+no || no}.${i + 1}:`, { b: true }) + run(' ') + inline(unlabel(l)), { num: 1 }));
      });
      const parts = {
        aim() { if (filled(d.aim)) { add(run('Aim:', { ...head, u: true }) + run(' ') + inline(linesOf(d.aim).map((l) => l.trim()).join(' '))); gap(); } },
        objective() {
          if (has('objective')) section('Learning Objective:', () => {
            linesOf(d.objectiveText).forEach((l) => addText(inline(l.trim())));
            eachLine(d.objective, picturesOf(d, 'objective'), (l) => bullet(unmark(l)));
          });
        },
        tools() { if (has('tools')) section('Tools:', () => rich(d.tools, picturesOf(d, 'tools'))); },
        theory() { if (has('theory')) section('Theory:', () => rich(d.theory, picturesOf(d, 'theory'))); },
        applications() { if (has('applications')) section('Applications:', () => rich(d.applications, picturesOf(d, 'applications'))); },
        procedure() {
          if (has('procedure')) section('Procedure:', () => {
            listStarts();
            const num = newList(lead ? 2 : 1);
            eachLine(d.procedure, picturesOf(d, 'procedure'), (l, i) => {
              if (!i && !lead && beside) lists[num - 2] = 1; // a picture came first, so step 1 is not beside the heading
              addText(inline(unmark(l)), { num }, '1.');
            });
          });
        },
        code() {
          if (!(d.files || []).some((f) => (f.code || '').trim())) return;
          startHeading((d.codeLabel || 'Code') + ':');
          codeFiles(d.files, (f, i, count) => {
            const name = (f.name || '').trim();
            if (name || count > 1) addText(run(`${i + 1}. ${name}`.trim(), head), { jc: 'left', keepNext: true });
          });
        },
        output() { if ((d.images || []).length) section('Output:', () => placeImages(d.images)); },
        result() { if (has('result')) section('Result and Discussion:', () => eachLine(d.result, picturesOf(d, 'result'), (l) => bullet(unmark(l)))); },
        lo() { if (has('lo')) outcomes('Learning Outcomes:', 'The student should have the ability to:', 'LO', d.lo, picturesOf(d, 'lo')); },
        co() { if (has('co')) outcomes('Course Outcomes:', 'Upon completion of the experiment, students will be able to:', 'CO', d.co, picturesOf(d, 'co')); },
        conclusion() { // typed, or ruled lines for handwriting
          if (has('conclusion')) { section('Conclusion:', () => rich(d.conclusion, picturesOf(d, 'conclusion'))); return; }
          const rule = (n) => `<w:${n} w:val="single" w:sz="${RULE * 8}" w:space="1" w:color="auto"/>`;
          const ruled = { line: Math.round((step.rules || lineSpaceOf(d)) * (lineSpaceOf(d) === RULE_STEPS[0] ? loosen('rules') : 1) * 240), keepNext: true };
          heading('Conclusion:', '', { line: Math.max(360, ruled.line) });
          if (!isBeside()) blank(ruled); // otherwise writing starts beside the heading
          blank({ ...ruled, border: `<w:pBdr>${rule('top')}${rule('bottom')}</w:pBdr>` });
          const ruleCount = Math.min(20, Math.max(3, +d.lines || 4));
          for (let i = 2; i < ruleCount; i++) blank({ ...ruled, border: `<w:pBdr>${rule('bottom')}${rule('between')}</w:pBdr>` });
          blocks[blocks.length - 1].keepNext = false;
          gap();
        },
        viva() {
          if (!has('viva')) return;
          startHeading('Viva Questions:');
          listStarts();
          const tidy = d.clean || compact, num = tidy && newList(lead ? 2 : 1), line = compact ? 240 : 276;
          eachLine(d.viva, picturesOf(d, 'viva'), (l, i) => (tidy ? addText(inline(unmark(l)), { num, line }, '1.') : addText(run(`${i + 1}. `) + inline(unmark(l)), { jc: '', line })));
          flushLead();
          gap();
        },
        faculty() {
          heading('For Faculty Use:', '', { jc: '' });
          blank({ jc: '', markSize: compact ? 8 : 16, keepNext: true });
          // keepNext in the first row stops the table splitting across two pages
          let marksTable = tpl.facultyTable;
          if (d.clean) { // as wide as the text
            const k = textWidth / marksTable.match(/<w:tblW w:w="(\d+)"/)[1];
            marksTable = marksTable.replace(/(<w:(?:tblW|gridCol|tcW) w:w=")(\d+)/g, (_, a, w) => a + Math.round(w * k)).replace(/(<w:tblInd w:w=")-?\d+/, '$10');
          }
          push(marksTable.replace(/<w:pPr><w:jc/g, '<w:pPr><w:keepNext/><w:jc').replace(/(<w:trHeight [^>]*w:val=")(\d+)/g, (_, a, h) => a + Math.round(h * (step.marks || 1) * loosen('marks'))));
          blank(compact ? { markSize: 2 } : {}); // Word needs a paragraph after a table; it must not start a page of its own
          gap();
        },
      };
      // a heading of the user's own, with everything a report section can hold
      const own = (s) => {
        if (!s || !hasContent(s)) return;
        const name = (s.name || '').trim();
        if (name) startHeading(/[:?]$/.test(name) ? name : `${name}:`, s);
        rich(s.text, s.images || []);
        codeFiles(s.files, (f) => { if ((f.name || '').trim()) add(run(f.name.trim(), { b: true }), { jc: 'left', keepNext: true }); });
        flushLead();
        gap();
      };
      for (const key of orderOf(d).filter((k) => !isRemoved(d, k))) {
        part = key;
        span = [];
        if (parts[key]) parts[key](); else own((d.extra || []).find((s) => s.id === key));
      }
    }
  }

  // Body text takes its size from the Normal style, so it is changed there.
  const stylesXml = (xml, size) => xml.replace(/(<w:style [^>]*w:styleId="Normal"[\s\S]*?<w:sz w:val=")\d+/, (_, start) => start + size * 2);

  // Reports use the same banner and watermark as practicals, at the sizes in the sample report.
  function headerXml(d, tpl) {
    let xml = tpl.text['word/header.xml'];
    const report = kindOf(d) === 'report';
    if (d.clean) {
      const g = sheetOf(d), width = (g.w - g.left - g.right) * EMU_PER_TWIP;
      xml = xml.replace(/<wp:positionH[\s\S]*?<\/wp:positionV>/, `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${g.banner * EMU_PER_TWIP}</wp:posOffset></wp:positionV>`)
        .replace(/(<(?:wp:extent|a:ext)) cx="\d+" cy="\d+"/g, `$1 cx="${width}" cy="${Math.round(width / BANNER_SHAPE)}"`);
      return report ? xml.replace(/width:[\d.]+pt;height:[\d.]+pt/, 'width:274.75pt;height:307.95pt') : xml;
    }
    if (!report) return xml;
    return xml.replace(/<wp:positionH[\s\S]*?<\/wp:positionV>/, '<wp:positionH relativeFrom="column"><wp:posOffset>-445135</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>160020</wp:posOffset></wp:positionV>')
      .replace(/(<(?:wp:extent|a:ext)) cx="\d+" cy="\d+"/g, '$1 cx="6968490" cy="873125"')
      .replace(/width:[\d.]+pt;height:[\d.]+pt/, 'width:274.75pt;height:307.95pt');
  }

  function footerXml(d, tpl) {
    const xml = tpl.text['word/footer.xml'];
    if (kindOf(d) === 'practical') return xml;
    const g = sheetOf(d);
    const small = (t) => `<w:r><w:rPr><w:color w:val="464646"/><w:sz w:val="16"/></w:rPr>${t}</w:r>`;
    return xml.replace(/<w:p [\s\S]*<\/w:p>/, '<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="3" w:color="A6A6A6"/></w:pBdr>' +
      `<w:tabs><w:tab w:val="right" w:pos="${g.w - g.left - g.right}"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr>` +
      small(`<w:t xml:space="preserve">${esc(FOOTER)}</w:t>`) + small('<w:tab/><w:t xml:space="preserve">Page </w:t>') +
      small('<w:fldChar w:fldCharType="begin"/>') + small('<w:instrText xml:space="preserve"> PAGE </w:instrText>') + small('<w:fldChar w:fldCharType="separate"/>') +
      small('<w:t>1</w:t>') + small('<w:fldChar w:fldCharType="end"/>') + '</w:p>');
  }

  function numberingXml(lists) {
    const lvl = (i, fmt, text, left, font) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
      `<w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:hint="default"/><w:sz w:val="20"/></w:rPr>` : ''}</w:lvl>`;
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>' + lvl(0, 'bullet', '\uF0B7', 720, 'Symbol') + lvl(1, 'bullet', 'o', 1440, 'Courier New') + '</w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>' + lvl(0, 'decimal', '%1.', 720) + '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      lists.map((start, i) => `<w:num w:numId="${i + 2}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="${start}"/></w:lvlOverride></w:num>`).join('') +
      '</w:numbering>';
  }

  // ---------- zip (stored, no compression: the pictures are already compressed) ----------

  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = CRC[(c ^ bytes[i]) & 255] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function zip(entries) {
    const enc = new TextEncoder();
    const parts = [], central = [];
    let offset = 0, centralSize = 0;
    const header = (size, fill) => { const v = new DataView(new ArrayBuffer(size)); fill(v); return new Uint8Array(v.buffer); };
    for (const [path, data] of entries) {
      const name = enc.encode(path);
      const bytes = typeof data === 'string' ? enc.encode(data) : data;
      const crc = crc32(bytes);
      const common = (v, at) => { // version .. name length
        v.setUint16(at, 20, true); v.setUint16(at + 2, 0x0800, true); v.setUint16(at + 4, 0, true);
        v.setUint16(at + 6, 0, true); v.setUint16(at + 8, 0x21, true);
        v.setUint32(at + 10, crc, true); v.setUint32(at + 14, bytes.length, true); v.setUint32(at + 18, bytes.length, true);
        v.setUint16(at + 22, name.length, true);
      };
      parts.push(header(30, (v) => { v.setUint32(0, 0x04034B50, true); common(v, 4); }), name, bytes);
      const at = offset;
      central.push(header(46, (v) => { v.setUint32(0, 0x02014B50, true); v.setUint16(4, 20, true); common(v, 6); v.setUint32(42, at, true); }), name);
      offset += 30 + name.length + bytes.length;
      centralSize += 46 + name.length;
    }
    const n = entries.length;
    const end = header(22, (v) => {
      v.setUint32(0, 0x06054B50, true); v.setUint16(8, n, true); v.setUint16(10, n, true);
      v.setUint32(12, centralSize, true); v.setUint32(16, offset, true);
    });
    const all = [...parts, ...central, end];
    const out = new Uint8Array(all.reduce((s, p) => s + p.length, 0));
    let pos = 0;
    for (const p of all) { out.set(p, pos); pos += p.length; }
    return out;
  }

  // ---------- package ----------

  function buildDocx(d, tpl, pageOf, step) {
    const { xml, images, lists } = buildDocument(d, tpl, pageOf, step);
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
    const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const parts = ['styles', 'numbering', 'settings', 'webSettings', 'fontTable', 'footnotes', 'endnotes'];
    const media = (img, i) => `media/output${i + 1}.${img.mime === 'image/png' ? 'png' : 'jpeg'}`;
    const rel = (id, type, target) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;
    const override = (part, type) => `<Override PartName="/word/${part}.xml" ContentType="${type}+xml"/>`;

    const entries = [
      ['[Content_Types].xml', decl + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="jpg" ContentType="image/jpeg"/>' +
        override('document', `${WML}.document.main`) + parts.map((p) => override(p, `${WML}.${p}`)).join('') +
        override('header', `${WML}.header`) + override('footer', `${WML}.footer`) +
        override('theme/theme1', 'application/vnd.openxmlformats-officedocument.theme') + '</Types>'],
      ['_rels/.rels', decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rel('rId1', 'officeDocument', 'word/document.xml') + '</Relationships>'],
      ['word/document.xml', xml],
      ['word/_rels/document.xml.rels', decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        parts.map((p, i) => rel(`rIdPart${i}`, p, `${p}.xml`)).join('') +
        rel('rIdTheme', 'theme', 'theme/theme1.xml') + rel('rIdHeader', 'header', 'header.xml') + rel('rIdFooter', 'footer', 'footer.xml') +
        images.map((img, i) => rel(`rIdImg${i + 1}`, 'image', media(img, i))).join('') + '</Relationships>'],
      ['word/numbering.xml', numberingXml(lists)],
      ...Object.entries({ ...tpl.text, 'word/header.xml': headerXml(d, tpl), 'word/footer.xml': footerXml(d, tpl), 'word/styles.xml': stylesXml(tpl.text['word/styles.xml'], sizesOf(d).textSize) }),
      ...Object.entries(tpl.binary).map(([p, b64]) => [p, Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))]),
      ...images.map((img, i) => [`word/${media(img, i)}`, img.bytes]),
    ];
    return zip(entries);
  }

  const api = { EDGE, RULE, buildDocx, buildDocument, headerXml, effectiveSize, isCompact, inColumns, besideOf, isRuled, typedIn, orderOf, isRemoved, PICTURE_PARTS, picturesOf, lineSpaceOf, fitChoices, sizesOf, defaultSizes, kindOf, hasContent, FOOTER };
  if (typeof module !== 'undefined') module.exports = api; else root.Docx = api;
})(this);
