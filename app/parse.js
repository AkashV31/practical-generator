// Splits one pasted block of text into sections by looking for their headings.
(function (root) {
  'use strict';

  const HEADINGS = [
    ['aim', /^aim$/i],
    ['title', /^title$/i],
    ['lo', /^learning outcomes?$/i],
    ['co', /^course outcomes?$/i],
    ['objective', /^(learning )?objectives?$/i],
    ['tools', /^(tools( used| required)?|software( used| required| requirements?)?|requirements|tools (and|&) technologies)$/i],
    ['theory', /^theory$/i],
    ['applications', /^applications?$/i],
    ['procedure', /^(procedure|steps|algorithm)$/i],
    ['code', /^(code|commands?|program|source code)$/i],
    ['output', /^outputs?$/i],
    ['result', /^results?( (and|&) discussions?)?$/i],
    ['conclusion', /^conclusions?$/i],
    ['viva', /^viva([- ]voce)?( questions?)?$/i],
    ['faculty', /^for faculty use$/i],
  ];
  // Only these may carry their text on the heading line ("Aim: To develop ...").
  const SAME_LINE = new Set(['aim', 'title', 'objective', 'tools', 'lo', 'co', 'conclusion']);
  const INTRO = /(ability to|able to)\s*:?\s*\**$/i;
  const FENCE = /^\s*(```|~~~)/;

  const plain = (l) => l.trim().replace(/^#{1,6}\s*/, '').replace(/\*\*|__/g, '').trim();

  // `own` lists the user's own headings, which win over the ones above. "# Any name" makes a new one.
  function ownHeading(line, own, mayBeNew, taken) {
    const name = plain(line).replace(/^\d+[.)]\s+/, '').replace(/\s*:$/, '').trim();
    const known = name && own.find((n) => n.trim().toLowerCase() === name.toLowerCase());
    if (known) return known;
    return mayBeNew && /^#\s+\S/.test(line) && !(headingOf(line) && !taken(headingOf(line))) ? name : null;
  }

  function headingOf(line) {
    const [, name, colon, rest] = plain(line).replace(/^\d+[.)]\s+/, '').match(/^([^:]*)(:?)\s*(.*)$/);
    const hit = HEADINGS.find(([, re]) => re.test(name.trim()));
    if (!hit || (rest && !SAME_LINE.has(hit[0]))) return null;
    // A bare lowercase word such as "output" is far more likely to be content than a heading.
    if (!colon && !/^\s*(#|\*\*)/.test(line) && !/^[A-Z]/.test(plain(line).replace(/^\d+[.)]\s+/, ''))) return null;
    return { key: hit[0], label: name.trim(), rest };
  }

  // AI chats often wrap the whole answer in a code block, with some talk around it. Keeps only what is inside.
  function unwrap(text, isHeading) {
    const lines = text.replace(/\r\n?/g, '\n').split('\n');
    const fences = lines.flatMap((l, i) => (FENCE.test(l) ? [i] : []));
    const head = lines.findIndex(isHeading);
    if (!fences.length || head < 0 || fences[0] > head) return lines;
    return lines.slice(fences[0] + 1, fences.length % 2 ? lines.length : fences[fences.length - 1]);
  }

  const fileName = (l) => plain(l).replace(/^\d+[.)]\s*/, '').replace(/`/g, '').replace(/:$/, '').trim();

  // A line that is nothing but a file name or path: "src/main/java/App.java", "pom.xml".
  // One-letter endings can also be code ("self.c"), so those need an empty line above.
  const BARE_FILE = /^(?:[\w@.()[\]-]+[/\\])*[\w.-]*\.(?:html?|css|scss|jsx?|mjs|tsx?|json|java|jsp|py|ipynb|rb|erb|ru|php|cpp|hpp|cs|go|rs|kt|swift|dart|sql|sh|bat|ps1|xml|ya?ml|properties|toml|ini|env|txt|md|gradle|vue|svelte|([chrm]))$/i;
  const isBareFile = (l, above) => { const m = plain(l) && l === l.trimStart() && plain(l).replace(/:$/, '').match(BARE_FILE); return !!m && (!m[1] || !(above || '').trim()); };

  function parseFiles(lines) {
    const files = [];
    if (lines.some((l) => FENCE.test(l))) {
      let name = '', code = null;
      for (const l of lines) {
        if (FENCE.test(l)) {
          if (code) { files.push({ name, code: code.join('\n') }); name = ''; code = null; } else code = [];
        } else if (code) code.push(l);
        else if (l.trim()) name = fileName(l);
      }
      if (code) files.push({ name, code: code.join('\n') });
    } else {
      let cur = null;
      for (const [i, l] of lines.entries()) {
        // "1. index.html", "**2. app/models/student.rb**", "4. Rakefile"
        if (/^\s*(#+\s*)?(\*\*)?\s*\d+[.)]\s+(\S+\.\w{1,8}|[A-Z]\w*file)\s*:?\s*(\*\*)?\s*:?\s*$/.test(l) || isBareFile(l, lines[i - 1])) files.push(cur = { name: fileName(l), code: '' });
        else {
          if (!cur) { if (!l.trim()) continue; files.push(cur = { name: '', code: '' }); }
          cur.code += (cur.code ? '\n' : '') + l;
        }
      }
    }
    return files.map((f) => ({ name: f.name, code: f.code.replace(/^(\s*\n)+|\s+$/g, '') })).filter((f) => f.code);
  }

  const EXPERIMENT = /^experiment\s*(?:no\.?\s*)?[-–—:.]?\s*(\d+)\s*[-–—:.]?\s*(.*)$/i;

  function parsePractical(text, own = []) {
    const out = {};
    const body = {};
    const extra = [];
    let key = null, fenced = false;
    const lines = unwrap(text, (l) => EXPERIMENT.test(plain(l)) || headingOf(l));
    // "# Algorithm" is a heading of its own when there is a plain "Procedure:" too, although it can mean the same.
    const heads = (marked) => lines.filter((l) => /^\s*#/.test(l) === marked).map(headingOf).filter(Boolean);
    const plainHeads = heads(false);
    // With headings such as "Theory:", a line like "### Steps" is a sub-heading and does not start the procedure.
    const subsOnly = plainHeads.length > heads(true).length;
    const taken = (h) => plainHeads.some((o) => o.key === h.key && o.label.toLowerCase() !== h.label.toLowerCase());
    for (const line of lines) {
      if (FENCE.test(line)) fenced = !fenced;
      else if (!fenced) {
        const exp = !key && plain(line).match(EXPERIMENT);
        if (exp) { out.expNo = exp[1]; if (exp[2]) out.title = exp[2]; continue; }
        const mine = ownHeading(line, own, key ? key !== 'code' : !!out.title, taken);
        if (mine) {
          const after = key; // where a new heading goes: below the one before it
          key = `own ${extra.length}`;
          body[key] = [];
          extra.push({ name: mine, key, after });
          continue;
        }
        const h = subsOnly && /^\s*##/.test(line) ? null : headingOf(line);
        if (h) {
          if (h.key === 'title') { if (out.title) out.expType = out.title; out.title = h.rest; key = null; continue; }
          key = h.key;
          body[key] = [];
          if (key === 'code') out.codeLabel = /^command/i.test(h.label) ? 'Command' : 'Code';
          if (h.rest && !INTRO.test(h.rest)) body[key].push(h.rest);
          continue;
        }
      }
      if (key && !((key === 'lo' || key === 'co') && INTRO.test(line)) && !/^\s*(---+|\*\*\*+)\s*$/.test(line)) body[key].push(line);
    }
    for (const k of ['aim', 'objective', 'tools', 'theory', 'applications', 'procedure', 'result', 'lo', 'co', 'viva']) {
      const t = (body[k] || []).join('\n').trim();
      if (t) out[k] = t;
    }
    if (out.objective) { // lines without a bullet go to the box for plain text, unless they are a list of points without marks
      const lines = out.objective.split('\n').filter((l) => l.trim()), isPoint = (l) => /^\s*([-*•●▪]|\d{1,3}[.)])\s+/.test(l);
      const marked = lines.some(isPoint), text = lines.filter((l, i) => (marked ? !isPoint(l) : lines.length === 1 || (i === 0 && /:\**\s*$/.test(l))));
      out.objectiveText = text.join('\n');
      out.objective = lines.filter((l) => !text.includes(l)).join('\n');
    }
    const conclusion = (body.conclusion || []).filter((l) => !/^[\s_.\-–—]*$/.test(l)).join('\n').trim(); // not the blank lines of a sheet
    if (conclusion) out.conclusion = conclusion;
    const files = parseFiles(body.code || []);
    if (files.length) out.files = files; else delete out.codeLabel;
    const filled = extra.map((e) => ({ ...e, text: body[e.key].join('\n').replace(/\n(\s*\n)+/g, '\n\n').trim() })).filter((e) => e.text);
    if (filled.length) out.extra = filled;
    return out;
  }

  // ---------- reports ----------
  const AND = '(?: ?(?:and|&|/) ?)';
  const REPORT = new RegExp('^(' + [
    'abstract(ion)?', 'introduction', '(theoretical )?background', 'literature (review|survey)', '(problem statement|objectives?)(' + AND + 'objectives?)?', 'scope',
    '(project |system )?(description|overview)(' + AND + 'methodology)?', '(proposed )?(methodology|system|solution)', '(system )?(design|architecture)(' + AND + '(design|architecture|implementation))?',
    'implementation', '(technolog(y|ies)|tools)( used| stack)?(' + AND + 'technologies)?', '(requirements?|requirement analysis)', 'work(ing)? ?flow', 'testing',
    'results?(' + AND + '(discussions?|analysis))?', 'discussions?', 'conclusions?(' + AND + 'future (scope|work))?', 'future (scope|work|enhancements?)', 'references?', 'bibliography',
    'annexures?( ?\\(.*\\))?', 'appendi(x|ces)( ?\\(.*\\))?', 'acknowledge?ments?',
  ].join('|') + ')$', 'i');
  const CONTENTS = /^(table of contents|contents|index)$/i;
  const CODE_SECTION = /^(annexure|appendi|(source )?code\b)/i;

  function parseReport(text) {
    const out = { members: [], sections: [] };
    const lines = unwrap(text, (l) => /^\s*#+\s+\S/.test(l) || /^(project )?(topic|title)\s*[:–-]/i.test(plain(l)) || REPORT.test(plain(l).replace(/^\d+[.)]?\s+/, '')));
    const levels = {};
    let fenced = false;
    const level = (l) => (l.match(/^\s*(#{1,6})\s+\S/) || ['', ''])[1].length;
    for (const l of lines) { if (FENCE.test(l)) fenced = !fenced; else if (!fenced && level(l)) levels[level(l)] = (levels[level(l)] || 0) + 1; }
    const used = Object.keys(levels).map(Number);
    const main = used.length ? used.find((n) => levels[n] > 1) || used[0] : 0; // the "#" level that marks sections

    const bare = (l) => plain(l).replace(/^\d+[.)]?\s+/, '').replace(/\s*:$/, '').trim();
    const nice = (t) => (t === t.toUpperCase() ? t.toLowerCase().replace(/(^|[\s(/-])([a-z])/g, (m, a, b) => a + b.toUpperCase()).replace(/ (And|Of|The|For|In|To|Using) /g, (m) => m.toLowerCase()) : t);
    function isSection(l) {
      const name = bare(l);
      if (!name) return false;
      if (CONTENTS.test(name)) return true;
      if (main) return level(l) === main;
      return (REPORT.test(name) && /^[A-Z]/.test(name)) || /^\s*\**\d+[.)]\s+[A-Z][A-Z0-9 &(),\/-]{3,}\**\s*:?\s*$/.test(l);
    }

    let cur = null, skip = false, titleNext = false;
    fenced = false;
    for (const line of lines) {
      if (FENCE.test(line)) fenced = !fenced;
      else if (!fenced) {
        if (isSection(line)) {
          const name = bare(line);
          skip = CONTENTS.test(name);
          cur = skip ? null : { name: nice(name), lines: [] };
          if (cur) out.sections.push(cur);
          continue;
        }
        if (skip) continue;
        if (!cur) { about(plain(line), level(line)); continue; }
        if (/^\s*(---+|\*\*\*+|page \d+)\s*$/i.test(line)) continue;
        const whole = line.match(/^\s*\*\*([^*]{2,80}[^*.:])\*\*\s*$/); // a line that is all bold is a sub-heading
        if (whole) { cur.lines.push(`## ${whole[1]}`); continue; }
      }
      if (cur) cur.lines.push(line);
    }

    // what comes before the first section: cover page details
    function about(l, hash) {
      if (!l) return;
      let m;
      if (titleNext) { out.title = l; titleNext = false; return; }
      if (/(?:topic|title)\s*[:–-]+$/i.test(l)) titleNext = true; // the title is on the line below
      if (/^\(?SDG\b/i.test(l)) out.tagline = l;
      if ((m = l.match(/^(?:project\s+)?(?:topic|title)\s*[:–-]+\s*([^:–\s-].*)$/i))) out.title = m[1];
      else if ((m = l.match(/^\|?\s*(\d{1,3})\s*(?:[|.):,–-]\s*|\s+)([A-Za-z][A-Za-z .']+?)\s*\|?\s*\|?$/))) out.members.push({ roll: m[1], name: m[2] });
      else if ((m = l.match(/(?:faculty|guide|guidance of|guided by)\s*[:–-]*\s*(?:faculty\s*[:–-]*\s*)?([A-Z].+)$/i))) out.faculty = m[1];
      else if ((m = l.match(/group\s*(?:no\.?|number)?\s*[:–-]*\s*(\d+)/i))) out.group = m[1];
      else if ((m = l.match(/^(?:class|division)\s*[:–-]+\s*(.+)$/i) || l.match(/^((?:FE|SE|TE|BE|TT)\b.*)$/))) out.className = m[1].replace(/\s*\(.*\)$/, '');
      else if (hash && !out.title) out.title = l;
      if ((m = l.match(/(20\d\d)\s*[-–]\s*((?:20)?\d\d)\b/))) out.year = `${m[1]}-${m[2]}`;
    }

    out.sections = out.sections.map(({ name, lines: ls }) => {
      const s = { name, text: ls.join('\n').replace(/\n(\s*\n)+/g, '\n\n').trim() };
      if (CODE_SECTION.test(name) && s.text) { const files = parseFiles(ls); if (files.some((f) => f.name)) { s.files = files; s.text = ''; } }
      return s;
    }).filter((s) => s.text || s.files);
    if (!out.members.length) delete out.members;
    return out;
  }

  // Which of the two a text is, from the headings that only one of them has. Nothing if there are none.
  function kindOf(text) {
    let fenced = false, practical = 0, report = 0;
    for (const l of unwrap(text, (x) => EXPERIMENT.test(plain(x)) || headingOf(x) || /^\s*#+\s+\S/.test(x))) {
      if (FENCE.test(l)) fenced = !fenced;
      if (fenced) continue;
      const h = headingOf(l), name = plain(l).replace(/^\d+[.)]?\s+/, '').replace(/\s*:$/, '');
      if (EXPERIMENT.test(plain(l)) || (h && ['aim', 'viva', 'lo', 'co', 'procedure', 'theory'].includes(h.key))) practical++;
      if (/^(project )?topic\s*[:–-]/i.test(name) || /^(Abstract|Introduction|Literature|Project Description|Proposed|Methodology|Future Scope|References|Annexure|ABSTRACT|INTRODUCTION|LITERATURE|PROJECT DESCRIPTION|PROPOSED|METHODOLOGY|FUTURE SCOPE|REFERENCES|ANNEXURE)\b.{0,30}$/.test(name)) report++;
    }
    return practical || report ? (report > practical ? 'report' : 'practical') : null;
  }

  const api = { parsePractical, parseReport, kindOf };
  if (typeof module !== 'undefined') module.exports = api; else root.Parse = api;
})(this);
