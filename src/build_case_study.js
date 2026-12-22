// Builds the one-page case study. Usage: node build_case_study.js <output.docx>
const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle, AlignmentType, LevelFormat, Footer } = require('docx');

const INK = '1F2A2E', TEAL = '1F5C5C', SAND = 'F3EEE4', LINE = 'D5CFC2', GREY = '5C6468', F = 'Arial';
// **bold** inside a string becomes a bold run
const runs = (t, o = {}) => t.split('**').map((x, i) => new TextRun({ text: x, font: F, size: 22, color: INK, bold: i % 2 === 1, ...o }));
const p = (t, after = 80, o) => new Paragraph({ spacing: { after, line: 276 }, children: runs(t, o) });
const h = (t) => new Paragraph({ heading: 'Heading2', children: [new TextRun({ text: t })] });
const li = (t, ref) => new Paragraph({ numbering: { reference: ref, level: 0 }, spacing: { after: 60, line: 271 }, children: runs(t) });

const none = { style: BorderStyle.NONE, size: 0, color: 'auto' }, thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const W = [4026, 1500, 1500, 1500, 1500];
const cell = (t, i, head) => new TableCell({
  width: { size: W[i], type: WidthType.DXA }, margins: { top: 65, bottom: 65, left: 100, right: 100 },
  borders: { top: none, left: none, right: none, bottom: thin },
  shading: head ? { type: ShadingType.CLEAR, fill: SAND, color: 'auto' } : undefined,
  children: [new Paragraph({ alignment: i ? AlignmentType.RIGHT : AlignmentType.LEFT, children: runs(t, { size: 21, ...(head ? { bold: true } : {}) }) })],
});
const rows = [
  ['What we measured', 'Before', 'After', 'Target', 'Result'],
  ['Behaviour at standard, 23 trained people', '26%', '74%', '80%', 'Close'],
  ['Same behaviour, 8 people not yet trained', '21%', '25%', '–', 'Little change'],
  ['Guest problems solved at first contact', '40%', '68%', '80%', 'Improving'],
  ['“Checks back with the guest”', '5%', '32%', '80%', 'Fading'],
];
const table = new Table({ width: { size: 10026, type: WidthType.DXA }, columnWidths: W,
  rows: rows.map((r, k) => new TableRow({ tableHeader: k === 0, cantSplit: true, children: r.map((t, i) => cell(t, i, k === 0)) })) });

const list = (reference, format, text) => ({ reference, levels: [{ level: 0, format, text, alignment: AlignmentType.LEFT, style: { run: { font: F, size: 22, color: INK }, paragraph: { indent: { left: 340, hanging: 340 } } } }] });
const doc = new Document({
  creator: 'Kris Nguyen', title: 'Case study: from training needs to guest results', description: 'Fictional resort, dummy data',
  styles: { default: { document: { run: { font: F, size: 22, color: INK } },
    heading1: { run: { font: F, size: 38, bold: true, color: TEAL }, paragraph: { spacing: { before: 0, after: 50 }, keepNext: true } },
    heading2: { run: { font: F, size: 25, bold: true, color: TEAL }, paragraph: { spacing: { before: 210, after: 70 }, keepNext: true } } } },
  numbering: { config: [list('b', LevelFormat.BULLET, '•'), list('n', LevelFormat.DECIMAL, '%1.')] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 850, bottom: 850, left: 940, right: 940, footer: 420 } } },
    footers: { default: new Footer({ children: [new Paragraph({ children: runs('Worked example by Kris Nguyen. Azure Cove Resort is fictional and every figure is dummy data.', { size: 17, color: GREY }) })] }) },
    children: [
      new Paragraph({ heading: 'Heading1', children: [new TextRun({ text: 'From training needs to guest results' })] }),
      p('Report to the General Manager, Azure Cove Resort (fictional). End of month 9, five months after opening.', 110, { size: 19, color: GREY }),
      new Paragraph({ spacing: { after: 60, line: 264 }, shading: { type: ShadingType.CLEAR, fill: SAND, color: 'auto' }, border: { left: { style: BorderStyle.SINGLE, size: 24, color: TEAL, space: 8 } }, indent: { left: 180 },
        children: runs('**Our teams now solve 68% of guest problems at first contact, up from 40%.** I recommend that we continue the service recovery programme, but fix one fading habit before we train more people.', { size: 24 }) }),
      h('The problem'),
      p('Before opening, we interviewed every Head of Department and compared required skills with current skills in 12 roles. Ten training needs came out. We ranked them by business impact, skill gap and risk. Solving guest problems was a high priority: 188 of our 234 people had a gap.'),
      h('What we did'),
      p('We built a 12-month plan of 329 million VND, plus 8% contingency. The service recovery course (4 hours, 73.6 million VND) was planned before opening, but we moved it to weeks 5 and 6 after opening. It covered 151 people; 37 still need it. The first four weeks then gave us a real “before” picture. Supervisors observed six behaviours before training, on day 30 and on day 60, with a sample of 23 people.'),
      h('What changed'),
      table,
      new Paragraph({ spacing: { before: 90, after: 60, line: 276 }, children: runs('The estimated saving is 9 million VND a month, so the course would pay for itself in about 8 months. This assumes that training caused half of the improvement and that each unsolved problem costs 450,000 VND. Finance should check both figures.') }),
      h('What is not working yet'),
      li('**Checking back is fading.** It rose to 65% on day 30, then fell to 32%. Staff told us that nobody asks about it and that breakfast is too busy.', 'b'),
      li('**Housekeeping needs more than training.** It lost 24% of new hires within 90 days, against a limit of 15%, and completed 83% of its planned learning hours.', 'b'),
      li('**Spend is 4% above plan** (342 million VND). The contingency covers it.', 'b'),
      h('Decisions I need from you'),
      li('Ask every supervisor to include one check-back question in each briefing for 30 days.', 'n'),
      li('Let the host make the check-back with guests during the breakfast rush.', 'n'),
      li('Hold the course for the remaining 37 people until a new observation shows that the habit has returned.', 'n'),
      li('Ask the Executive Housekeeper and HR to review hiring, first-week support and workload.', 'n'),
      h('How sure are we?'),
      p('Fairly sure, not certain. The trained group improved far more than the comparison group, but both groups are small, supervisors gave the ratings, and teams also gained experience after opening.', 0),
    ],
  }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync(process.argv[2] || 'Case_Study_Service_Recovery.docx', b));
