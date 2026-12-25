// Writes the prompt that teaches any AI chat the notation parse.js and docx.js read.
(function (root) {
  'use strict';

  const Docx = root.Docx || require('./docx.js');
  const LENGTH = {
    practical: {
      short: 'Keep it short: Theory about 120 words, 3 to 4 points in each list.',
      normal: 'Theory about 250 words, 4 to 6 points in each list.',
      detailed: 'Be detailed: Theory about 500 words with sub-headings, 6 to 8 points in each list.',
    },
    report: {
      short: 'Keep it short: about 100 words in each section.',
      normal: 'About 200 to 300 words in each section.',
      detailed: 'Be detailed: about 500 words in each main section, with sub-headings.',
    },
  };

  const text = (v) => String(v || '').trim();
  const list = (a) => a.map((x) => `- ${x}`).join('\n');
  const join = (a) => `${a.filter(Boolean).join('\n\n')}\n`;

  // `sub` is the mark for a sub-heading: "###" in practicals, "##" in reports, where "#" is a section.
  const notation = (sub) => `HOW TO WRITE EACH THING

Sub-heading:
${sub} Types of joins

Paragraph: one line of plain text for each paragraph.

Points and sub-points (two spaces before a sub-point, no deeper than that):
- Main point
  - Sub-point

Numbered points:
1. First
2. Second

Table (every row starts and ends with |, and has the same number of columns):
| Name | Use |
|---|---|
| HTML | Structure |

Code or commands (between two lines of ~~~):
~~~
print("Hello")
~~~

Bold and italic: **important word**, *term*`;

  const RULES = [
    'Put the whole answer inside one ``` code block, with nothing before or after it, so the marks above are not lost when I copy it.',
    'Inside that block never use ```. Use ~~~ around code.',
    'Use only the marks shown above. No HTML, LaTeX, emojis, links, pictures or horizontal lines. Write formulas as plain text, such as y = mx + c.',
    'Leave out a heading if there is nothing to write under it.',
  ];

  const opening = (what, d, title) => [
    `Give me the content of a college ${what} in the exact format below. An app reads your answer and makes the Word file, so the headings and marks must match.`,
    title
      ? `${title}\n\nIf I also give you my own content, keep my facts and wording and only arrange it in this format. Otherwise write it yourself, in simple, correct English.`
      : 'I will give you either a topic or my own content. For a topic, write the content yourself in simple, correct English. For my own content, keep my facts and wording and only arrange it in this format. If I have not given you either yet, ask me for it.',
    text(d.aiNotes) && `What I need in it:\n${text(d.aiNotes)}`,
  ];

  function practical(d) {
    const code = (d.files || []).filter((f) => text(f.code));
    const command = d.codeLabel === 'Command';
    const title = text(d.title), no = text(d.expNo);
    const parts = {
      aim: ['Aim: <one or two sentences, on this line>'],
      objective: ['Learning Objective:', '<one per line>'],
      tools: ['Tools:', '<software and hardware used>'],
      theory: ['Theory:', '<paragraphs, sub-headings, points, tables>'],
      applications: ['Applications:', '- <one per line>'],
      procedure: ['Procedure:', '1. <one step per line>'],
      code: code.length ? null : [command ? 'Command:' : 'Code:', `1. <file name, such as ${command ? 'commands.sh' : 'main.py'}>`, '~~~', `<complete, working ${command ? 'commands' : 'code'}>`, '~~~', '2. <next file, only if there is one>', '~~~', '<code>', '~~~'],
      result: ['Result and Discussion:', '<one point per line>'],
      lo: ['Learning Outcomes:', '<one per line, without LO numbers>'],
      co: ['Course Outcomes:', '<one per line, without CO numbers>'],
      viva: ['Viva Questions:', '<one question per line, without answers>'],
    };
    const own = (id) => { const s = (d.extra || []).find((x) => x.id === id); return s && text(s.name) ? [`# ${text(s.name).replace(/:$/, '')}`, '<paragraphs, sub-headings, points, tables>'] : null; };
    const format = [no ? `Experiment ${no} – ${title || '<title>'}` : `Title: ${title || '<title>'}`,
      ...Docx.orderOf(d).map((k) => parts[k] || own(k)).filter(Boolean).map((l) => l.join('\n'))];
    return join([
      ...opening('practical', d, title && `Topic: ${title}${text(d.subject) ? `\nSubject: ${text(d.subject)}` : ''}${text(d.expType) ? `\nType: ${text(d.expType)}` : ''}`),
      LENGTH.practical[d.aiLength] || LENGTH.practical.normal,
      `THE FORMAT\nUse these headings, in this order, each on its own line. Replace each <...> with the content.\n\n${format.join('\n\n')}`,
      notation('###'),
      `RULES\n${list([...RULES,
        'Sub-headings, sub-points and tables work only under Tools, Theory, Applications and headings that start with #. Under the other headings write plain lines, one item on each.',
        'Add a heading of your own only if I ask for one. Write it on its own line as # Heading name.',
        'Leave out Output and Conclusion. I add those myself.',
        ...(code.length ? ['I already have the code, shown below. Base the content on it, and do not add a Code heading.'] : [])])}`,
      code.length && `MY CODE\n\n${code.map((f, i) => `${text(f.name) || `File ${i + 1}`}\n~~~\n${f.code.trimEnd()}\n~~~`).join('\n\n')}`,
    ]);
  }

  function report(d) {
    const title = text(d.title);
    const names = (d.sections || []).map((s) => text(s.name)).filter(Boolean);
    const hint = (n) => (/^(annexure|appendi|(source )?code\b)/i.test(n) ? '1. <file name, such as src/app.py>\n~~~\n<the main code of that file>\n~~~\n2. <next file, only if there is one>\n~~~\n<code>\n~~~'
      : /^(reference|bibliograph)/i.test(n) ? '1. <one source per line, only sources you are sure exist>' : '<paragraphs, sub-headings, points, tables>');
    return join([
      ...opening('project report', d, title && `Project: ${title}${text(d.tagline) ? `\nAbout: ${text(d.tagline)}` : ''}\nReport type: ${text(d.reportType) || 'Project report'}`),
      LENGTH.report[d.aiLength] || LENGTH.report.normal,
      `THE FORMAT\nUse these section names, in this order, each on its own line after one #. Replace each <...> with the content.\n\nTopic: ${title || '<project title>'}\n\n${names.map((n) => `# ${n}\n${hint(n)}`).join('\n\n')}`,
      notation('##'),
      `RULES\n${list([...RULES,
        'Use one # only for the section names above. Do not number the headings. The app does that.',
        'Do not write a cover page or a table of contents. The app makes both.',
        'Do not make up test results, survey numbers or names. Write [fill in: what is needed] instead.'])}`,
    ]);
  }

  const api = { build: (d) => (d.kind === 'report' ? report(d) : practical(d)) };
  if (typeof module !== 'undefined') module.exports = api; else root.Prompt = api;
})(this);
