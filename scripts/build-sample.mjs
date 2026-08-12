// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Builds public/samples/contract-draft.docx.
 *
 * The sample is entirely fictional and entirely self-authored: the company, the
 * people, the clauses and the photographs are all invented here, so nothing
 * copyrighted and nobody's real name ships with the tool.
 *
 * It is written to fire EVERY finding kind on the first click, because "Try a
 * sample" is the only zero-friction way to evaluate the tool and a sample that
 * demonstrates two of thirteen findings undersells it. In particular the four
 * photographs are real, decodable PNGs whose cropped-away regions are visibly
 * different from the visible part — otherwise the headline reveal renders a
 * rectangle over an area nobody can tell was hidden.
 *
 *   npm run sample
 */

import { writeFileSync, mkdirSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync, zlibSync } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '..');
const enc = new TextEncoder();

/* ── a minimal PNG encoder ────────────────────────────────────────────────── */

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

/** True-colour PNG from a (x, y) -> [r, g, b] function. */
function png(width, height, pixel) {
  // One filter byte per scanline, filter type 0 (None): the images here are
  // flat blocks, which deflate handles well without a predictor.
  const raw = new Uint8Array(height * (1 + width * 3));
  let offset = 0;
  for (let y = 0; y < height; y++) {
    raw[offset++] = 0;
    for (let x = 0; x < width; x++) {
      const [r, g, b] = pixel(x, y);
      raw[offset++] = r;
      raw[offset++] = g;
      raw[offset++] = b;
    }
  }
  const ihdr = new Uint8Array(13);
  const view = new DataView(ihdr.buffer);
  view.setUint32(0, width);
  view.setUint32(4, height);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // colour type: truecolour
  const parts = [
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', zlibSync(raw, { level: 9 })),
    chunk('IEND', new Uint8Array(0)),
  ];
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

/**
 * A photograph whose edges carry something the crop was meant to remove.
 *
 * The visible centre is a calm gradient; the outer band is a strong pattern in
 * a contrasting colour. When docxray draws the whole file and outlines the
 * visible rectangle, the difference is unmistakable at a glance — which is the
 * point of the sample.
 */
function photo(width, height, hue) {
  const band = Math.round(Math.min(width, height) * 0.28);
  return png(width, height, (x, y) => {
    const outside = x < band || y < band || x > width - band || y > height - band;
    if (outside) {
      // A bold stripe pattern: obviously "more photograph", and obviously not
      // part of what the document showed.
      const stripe = (Math.floor(x / 24) + Math.floor(y / 24)) % 2 === 0;
      return stripe ? hue.dark : hue.light;
    }
    const t = y / height;
    return [
      Math.round(232 - 40 * t),
      Math.round(230 - 36 * t),
      Math.round(224 - 30 * t),
    ];
  });
}

/* ── XML helpers ──────────────────────────────────────────────────────────── */

const esc = (text) =>
  String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  v: 'urn:schemas-microsoft-com:vml',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  ep: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  custom: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  vt: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
};

const DOC_NS = Object.entries({
  w: NS.w,
  w14: NS.w14,
  w15: NS.w15,
  r: NS.r,
  a: NS.a,
  pic: NS.pic,
  wp: NS.wp,
  mc: NS.mc,
  wps: NS.wps,
  v: NS.v,
})
  .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
  .join(' ');

const t = (text) => `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
const delT = (text) => `<w:r><w:delText xml:space="preserve">${esc(text)}</w:delText></w:r>`;
const p = (inner, attrs = '') => `<w:p${attrs}>${inner}</w:p>`;

let revisionId = 100;
const rev = (author, date) => `w:id="${revisionId++}" w:author="${esc(author)}" w:date="${date}"`;

const AUTHORS = [
  ['Priya Raghavan', '2026-07-14T09:12:00Z'],
  ['Marcus Delaney', '2026-07-16T16:48:00Z'],
  ['Ines Okonkwo', '2026-07-21T11:03:00Z'],
];

const ins = (who, inner) => `<w:ins ${rev(AUTHORS[who][0], AUTHORS[who][1])}>${inner}</w:ins>`;
const del = (who, inner) => `<w:del ${rev(AUTHORS[who][0], AUTHORS[who][1])}>${inner}</w:del>`;

/* ── the document body ────────────────────────────────────────────────────── */

const clauses = [
  ['1. Term', 'This agreement begins on the Commencement Date and continues for twelve (12) months.'],
  ['2. Fees', 'Northwind shall invoice monthly in arrears. Payment is due within thirty (30) days of invoice.'],
  ['3. Confidentiality', 'Each party shall keep the other party’s Confidential Information secret.'],
  ['4. Data protection', 'Each party shall comply with applicable data protection law in respect of Personal Data.'],
  ['5. Liability', 'Neither party excludes liability for death or personal injury caused by negligence.'],
  ['6. Termination', 'Either party may terminate on sixty (60) days’ written notice.'],
];

const bodyParts = [];

bodyParts.push(p(`<w:pPr><w:pStyle w:val="Title"/></w:pPr>${t('Services Agreement — DRAFT')}`));
bodyParts.push(p(t('between Northwind Analytics Ltd and Harrowgate Municipal Council')));

// A run of ordinary tracked changes across three reviewers.
bodyParts.push(
  p(
    `<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t(clauses[0][0])}`,
  ),
);
bodyParts.push(
  p(
    t('This agreement begins on the Commencement Date and continues for ') +
      del(0, delT('twelve (12) months')) +
      ins(0, t('thirty-six (36) months')) +
      t('.'),
  ),
);

bodyParts.push(p(`<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t(clauses[1][0])}`));
bodyParts.push(
  p(
    t('Northwind shall invoice monthly in arrears. Payment is due within ') +
      del(1, delT('thirty (30)')) +
      ins(1, t('forty-five (45)')) +
      t(' days of invoice.'),
  ),
);
bodyParts.push(
  p(
    ins(1, t('Northwind may charge interest on overdue sums at 4% above the Bank of England base rate. ')) +
      del(2, delT('Late payment shall not attract interest. ')) +
      t('Invoices are issued electronically.'),
  ),
);

// A comment anchored to real text, with a reply and a resolved sibling.
bodyParts.push(p(`<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t(clauses[2][0])}`));
bodyParts.push(
  p(
    `<w:commentRangeStart w:id="1"/>` +
      t('Each party shall keep the other party’s Confidential Information secret for five (5) years after termination.') +
      `<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`,
  ),
);

// A deletion of an entire clause — the case people most fear sending.
bodyParts.push(p(`<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t(clauses[4][0])}`));
bodyParts.push(
  p(
    `<w:commentRangeStart w:id="4"/>` +
      del(
        2,
        delT(
          'Northwind’s total liability under this agreement shall not exceed the fees paid in the preceding twelve months. The Council rejected this cap during negotiation on 21 July and it was removed at Ines Okonkwo’s direction.',
        ),
      ) +
      `<w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r>`,
  ),
);

// Paragraph-mark deletion: two paragraphs joined.
bodyParts.push(
  p(
    `<w:pPr><w:rPr><w:del ${rev(AUTHORS[1][0], AUTHORS[1][1])}/></w:rPr></w:pPr>` +
      t('Each party shall comply with applicable data protection law.'),
  ),
);

// A moved clause.
bodyParts.push(
  p(
    `<w:moveFrom ${rev(AUTHORS[0][0], AUTHORS[0][1])}>${delT('Either party may terminate on sixty (60) days’ written notice.')}</w:moveFrom>`,
  ),
);
bodyParts.push(
  p(
    `<w:moveTo ${rev(AUTHORS[0][0], AUTHORS[0][1])}>${t('Either party may terminate on sixty (60) days’ written notice.')}</w:moveTo>`,
  ),
);

// Formatting revisions — an author name with no content at all.
bodyParts.push(
  p(
    `<w:pPr><w:pPrChange ${rev(AUTHORS[2][0], AUTHORS[2][1])}><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:pPrChange></w:pPr>` +
      `<w:r><w:rPr><w:b/><w:rPrChange ${rev(AUTHORS[2][0], AUTHORS[2][1])}><w:rPr/></w:rPrChange></w:rPr><w:t>Schedule 1 — Service Levels</w:t></w:r>`,
  ),
);

// Hidden text, by style and directly.
bodyParts.push(
  p(`<w:r><w:rPr><w:rStyle w:val="DraftingNote"/></w:rPr><w:t xml:space="preserve">DRAFTING NOTE: do not send this version to the Council — the liability cap was removed without instructions in writing. Check with Ines before it goes out.</w:t></w:r>`),
);
bodyParts.push(
  p(`<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">Internal fee model: blended rate £142/hr, target margin 38%.</w:t></w:r>`),
);

// White-on-white and one-point text.
bodyParts.push(
  p(`<w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t xml:space="preserve">Council contact confirmed the budget ceiling is £180,000 — do not quote above this.</w:t></w:r>`),
);
bodyParts.push(
  p(`<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t xml:space="preserve">Superseded reference: matter 20411-B, previously acted for Ridgeway Utilities on the opposing side.</w:t></w:r>`),
);

// A hidden table row.
bodyParts.push(
  `<w:tbl><w:tr><w:tc>${p(t('Service'))}</w:tc><w:tc>${p(t('Monthly fee'))}</w:tc></w:tr>` +
    `<w:tr><w:tc>${p(t('Analytics platform'))}</w:tc><w:tc>${p(t('£6,400'))}</w:tc></w:tr>` +
    `<w:tr><w:trPr><w:hidden/></w:trPr><w:tc>${p(t('Discount applied for Ridgeway'))}</w:tc><w:tc>${p(t('-£1,900'))}</w:tc></w:tr></w:tbl>`,
);

// A text box in an mc:AlternateContent — the same content twice in the file.
const textBoxContent = p(
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">DRAFT — NOT FOR CIRCULATION</w:t></w:r>` +
    ins(2, t(' (watermark added 21 July)')),
);
bodyParts.push(
  p(
    `<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="2700000" cy="600000"/>` +
      `<a:graphic><a:graphicData uri="${NS.wps}"><wps:wsp><wps:txbx><w:txbxContent>${textBoxContent}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:inline></w:drawing></mc:Choice>` +
      `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${textBoxContent}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
      `</mc:AlternateContent>`,
  ),
);

// The four photographs. Three DrawingML crops and one legacy VML crop.
const CROPS = [
  { rel: 'rIdImg1', l: 28000, t: 28000, r: 28000, b: 28000, caption: 'Figure 1 — Harrowgate civic centre' },
  { rel: 'rIdImg2', l: 30000, t: 0, r: 0, b: 30000, caption: 'Figure 2 — Site survey, north elevation' },
  { rel: 'rIdImg3', l: 0, t: 32000, r: 32000, b: 0, caption: 'Figure 3 — Existing server room' },
];
for (const crop of CROPS) {
  bodyParts.push(
    p(
      `<w:r><w:drawing><wp:inline><wp:extent cx="2400000" cy="1800000"/>` +
        `<wp:docPr id="1" name="${esc(crop.caption)}" descr="IMG_4417_client_site_uncropped.png"/>` +
        `<a:graphic><a:graphicData uri="${NS.pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="${esc(crop.caption)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${crop.rel}"/><a:srcRect l="${crop.l}" t="${crop.t}" r="${crop.r}" b="${crop.b}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:ext cx="2400000" cy="1800000"/></a:xfrm></pic:spPr>` +
        `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`,
    ),
  );
  bodyParts.push(p(`<w:r><w:rPr><w:i/></w:rPr><w:t>${esc(crop.caption)}</w:t></w:r>`));
}
bodyParts.push(
  p(
    `<w:r><w:pict><v:shape style="width:240pt;height:180pt"><v:imagedata r:id="rIdImg4" o:title="whiteboard" cropleft="0.22" croptop="0.22" cropright="0.22" cropbottom="0.22" xmlns:o="urn:schemas-microsoft-com:office:office"/></v:shape></w:pict></w:r>`,
  ),
);
bodyParts.push(p(`<w:r><w:rPr><w:i/></w:rPr><w:t>Figure 4 — Planning workshop whiteboard</w:t></w:r>`));

// A field carrying a server path, and one carrying the author's account.
bodyParts.push(
  p(
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> INCLUDETEXT "\\\\\\\\nw-fs01\\\\Legal\\\\Precedents\\\\</w:instrText></w:r>` +
      `<w:r><w:instrText xml:space="preserve">Services_Agreement_v9_MASTER.docx" </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      t('Standard services terms') +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
  ),
);

// A live hyperlink whose visible text disagrees with its target.
bodyParts.push(
  p(`<w:hyperlink r:id="rIdLink1" w:tooltip="internal share — do not send externally">${t('the agreed schedule')}</w:hyperlink>`),
);

// Padding so the document reads like a real one rather than a test harness.
for (const [heading, text] of clauses.slice(2)) {
  bodyParts.push(p(`<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t(heading)}`));
  bodyParts.push(p(t(text)));
}

// More tracked changes, to reach a realistic count for a thrice-reviewed draft.
const EXTRA_EDITS = [
  [0, 'Confidential Information', 'Confidential Information (as defined in Schedule 2)'],
  [1, 'sixty (60) days', 'ninety (90) days'],
  [2, 'applicable data protection law', 'the UK GDPR and the Data Protection Act 2018'],
  [0, 'monthly in arrears', 'monthly in advance'],
  [1, 'the Commencement Date', 'the Effective Date'],
  [2, 'written notice', 'written notice served on the registered office'],
  [0, 'Schedule 1', 'Schedule 1 (Service Levels)'],
  [1, 'Northwind Analytics Ltd', 'Northwind Analytics Limited'],
  [2, 'Harrowgate Municipal Council', 'Harrowgate Borough Council'],
];
for (const [who, from, to] of EXTRA_EDITS) {
  bodyParts.push(p(t('Reference: ') + del(who, delT(from)) + ins(who, t(to)) + t('.')));
}

const documentXml = `${DECL}<w:document ${DOC_NS}><w:body>${bodyParts.join('')}<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr1"/><w:footerReference w:type="default" r:id="rIdFtr1"/></w:sectPr></w:body></w:document>`;

/* ── comments ─────────────────────────────────────────────────────────────── */

const COMMENTS = [
  { id: 1, author: 'Marcus Delaney', initials: 'MD', date: '2026-07-16T16:52:00Z', paraId: 'A1000001', done: false, text: 'Five years is longer than our standard three. Is that deliberate?' },
  { id: 2, author: 'Priya Raghavan', initials: 'PR', date: '2026-07-17T08:31:00Z', paraId: 'A1000002', parent: 'A1000001', done: false, text: 'Deliberate — the Council asked for it in the ITT response.' },
  { id: 3, author: 'Ines Okonkwo', initials: 'IO', date: '2026-07-21T11:05:00Z', paraId: 'A1000003', parent: 'A1000001', done: false, text: 'Fine. Flag it in the risk register before signature.' },
  { id: 4, author: 'Ines Okonkwo', initials: 'IO', date: '2026-07-21T11:09:00Z', paraId: 'A1000004', done: true, text: 'Liability cap removed. Do NOT restore it — we agreed this verbally with their head of procurement and there is nothing in writing.' },
  { id: 5, author: 'Marcus Delaney', initials: 'MD', date: '2026-07-18T09:14:00Z', paraId: 'A1000005', done: true, text: 'Checked the fee table against the pricing model. Numbers agree.' },
  { id: 6, author: 'Priya Raghavan', initials: 'PR', date: '2026-07-18T13:40:00Z', paraId: 'A1000006', done: false, text: 'Whose insurance certificate goes in Schedule 3? Ours expired in May.' },
  { id: 7, author: 'Marcus Delaney', initials: 'MD', date: '2026-07-19T10:02:00Z', paraId: 'A1000007', done: false, text: 'Chasing the broker. Will drop in before we send.' },
  { id: 8, author: 'Ines Okonkwo', initials: 'IO', date: '2026-07-21T11:12:00Z', paraId: 'A1000008', done: false, text: 'Remember this is built from the Ridgeway precedent — strip anything that still says Ridgeway.' },
  { id: 9, author: 'Priya Raghavan', initials: 'PR', date: '2026-07-20T15:22:00Z', paraId: 'A1000009', done: false, text: 'Termination notice period is inconsistent between clause 6 and Schedule 1.' },
  { id: 10, author: 'Marcus Delaney', initials: 'MD', date: '2026-07-20T16:01:00Z', paraId: 'A100000A', parent: 'A1000009', done: false, text: 'Schedule 1 is the one that is wrong. Fixing.' },
  { id: 11, author: 'Ines Okonkwo', initials: 'IO', date: '2026-07-21T11:15:00Z', paraId: 'A100000B', done: true, text: 'Approved to go out once the insurance certificate is in.' },
];

const commentsXml = `${DECL}<w:comments ${DOC_NS}>${COMMENTS.map(
  (c) =>
    `<w:comment w:id="${c.id}" w:author="${esc(c.author)}" w:initials="${esc(c.initials)}" w:date="${c.date}">` +
    `<w:p w14:paraId="${c.paraId}" w14:textId="${c.paraId}">${t(c.text)}</w:p></w:comment>`,
).join('')}</w:comments>`;

const commentsExtendedXml = `${DECL}<w15:commentsEx xmlns:w15="${NS.w15}" xmlns:w="${NS.w}">${COMMENTS.map(
  (c) =>
    `<w15:commentEx w15:paraId="${c.paraId}"${c.parent ? ` w15:paraIdParent="${c.parent}"` : ''} w15:done="${c.done ? '1' : '0'}"/>`,
).join('')}</w15:commentsEx>`;

const peopleXml = `${DECL}<w15:people xmlns:w15="${NS.w15}" xmlns:w="${NS.w}">
  <w15:person w15:author="Priya Raghavan"><w15:presenceInfo w15:providerId="AD" w15:userId="p.raghavan@northwind-analytics.example"/></w15:person>
  <w15:person w15:author="Marcus Delaney"><w15:presenceInfo w15:providerId="AD" w15:userId="m.delaney@northwind-analytics.example"/></w15:person>
  <w15:person w15:author="Ines Okonkwo"><w15:presenceInfo w15:providerId="Windows Live" w15:userId="ines.okonkwo.legal@example.com"/></w15:person>
</w15:people>`;

/* ── the other parts ──────────────────────────────────────────────────────── */

const stylesXml = `${DECL}<w:styles xmlns:w="${NS.w}">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:b/><w:sz w:val="44"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="DraftingNote"><w:name w:val="Drafting Note"/><w:rPr><w:vanish/></w:rPr></w:style>
</w:styles>`;

const RSIDS = [
  '00A41F2C', '00B7345E', '00C1902A', '00D45B71', '00E22C08', '00F51D93', '0102A47B', '0213BE60',
  '032C7F15', '04418D2E', '05539A07', '06647C4B', '07751E82', '08862F39', '099374D6', '0AA48B51',
  '0BB59C1F', '0CC6AD64', '0DD7BE28', '0EE8CF73', '0FF9D016',
];

const settingsXml = `${DECL}<w:settings ${DOC_NS}>
  <w:trackChanges/>
  <w:docVars>
    <w:docVar w:name="MatterNumber" w:val="20411-C"/>
    <w:docVar w:name="OriginatingPrecedent" w:val="Ridgeway Utilities MSA v4"/>
    <w:docVar w:name="ReviewerInitials" w:val="IO"/>
  </w:docVars>
  <w15:docId w15:val="{7B2E9A41-3C5D-4F18-9E70-2A6C81D4B033}"/>
  <w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2"/>
  <w:rsids><w:rsidRoot w:val="00A41F2C"/>${RSIDS.map((v) => `<w:rsid w:val="${v}"/>`).join('')}</w:rsids>
</w:settings>`;

const themeXml = `${DECL}<a:theme xmlns:a="${NS.a}" name="Office"><a:themeElements><a:clrScheme name="Office">
  <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
  <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
  <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
  <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
  <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
</a:clrScheme></a:themeElements></a:theme>`;

const headerXml = `${DECL}<w:hdr ${DOC_NS}>${p(
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">PRIVILEGED AND CONFIDENTIAL — SUBJECT TO CONTRACT</w:t></w:r>`,
)}${p(`<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">Internal ref: built from Ridgeway Utilities MSA v4, matter 20411-B</w:t></w:r>`)}</w:hdr>`;

const footerXml = `${DECL}<w:ftr ${DOC_NS}>${p(
  t('Northwind Analytics Limited — Services Agreement — draft 9') +
    del(1, delT(' — circulated to Council 16 July')),
)}</w:ftr>`;

const coreXml = `${DECL}<cp:coreProperties xmlns:cp="${NS.cp}" xmlns:dc="${NS.dc}" xmlns:dcterms="${NS.dcterms}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Services Agreement (Harrowgate) — draft 9</dc:title>
  <dc:subject>Matter 20411-C</dc:subject>
  <dc:creator>Priya Raghavan</dc:creator>
  <cp:lastModifiedBy>Ines Okonkwo</cp:lastModifiedBy>
  <cp:revision>27</cp:revision>
  <cp:lastPrinted>2026-07-19T17:44:00Z</cp:lastPrinted>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-05-02T10:15:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-07-21T11:16:00Z</dcterms:modified>
</cp:coreProperties>`;

const appXml = `${DECL}<Properties xmlns="${NS.ep}" xmlns:vt="${NS.vt}">
  <Template>\\\\nw-fs01\\Legal\\Templates\\NW_Agreement_v3.dotm</Template>
  <TotalTime>1184</TotalTime>
  <Pages>7</Pages>
  <Words>2140</Words>
  <Application>Microsoft Office Word</Application>
  <Company>Northwind Analytics Limited</Company>
  <Manager>Ines Okonkwo</Manager>
  <AppVersion>16.0000</AppVersion>
</Properties>`;

const customXml = `${DECL}<Properties xmlns="${NS.custom}" xmlns:vt="${NS.vt}">
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MatterNumber"><vt:lpwstr>20411-C</vt:lpwstr></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="ClientName"><vt:lpwstr>Harrowgate Borough Council</vt:lpwstr></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="MSIP_Label_9f2c1a_Name"><vt:lpwstr>Confidential — Legal Privileged</vt:lpwstr></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="5" name="BillingPartner"><vt:lpwstr>I. Okonkwo</vt:lpwstr></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="6" name="RetentionPolicy"><vt:lpwstr>Destroy 7 years after matter close</vt:lpwstr></property>
</Properties>`;

/* ── relationships ────────────────────────────────────────────────────────── */

const documentRels = `${DECL}<Relationships xmlns="${NS.rels}">
  <Relationship Id="rIdStyles" Type="${NS.r}/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="${NS.r}/settings" Target="settings.xml"/>
  <Relationship Id="rIdTheme" Type="${NS.r}/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rIdComments" Type="${NS.r}/comments" Target="comments.xml"/>
  <Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>
  <Relationship Id="rIdPeople" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>
  <Relationship Id="rIdHdr1" Type="${NS.r}/header" Target="header1.xml"/>
  <Relationship Id="rIdFtr1" Type="${NS.r}/footer" Target="footer1.xml"/>
  <Relationship Id="rIdImg1" Type="${NS.r}/image" Target="media/image1.png"/>
  <Relationship Id="rIdImg2" Type="${NS.r}/image" Target="media/image2.png"/>
  <Relationship Id="rIdImg3" Type="${NS.r}/image" Target="media/image3.png"/>
  <Relationship Id="rIdImg4" Type="${NS.r}/image" Target="media/image4.png"/>
  <Relationship Id="rIdLink1" Type="${NS.r}/hyperlink" Target="file:///Z:/Legal/Matters/20411-C%20Harrowgate/Schedules/service_levels_FINAL.xlsx" TargetMode="External"/>
  <Relationship Id="rIdLink2" Type="${NS.r}/hyperlink" Target="https://intranet.northwind-analytics.example/precedents/ridgeway-msa-v4" TargetMode="External"/>
  <Relationship Id="rIdTemplate" Type="${NS.r}/attachedTemplate" Target="file:///\\\\nw-fs01/Legal/Templates/NW_Agreement_v3.dotm" TargetMode="External"/>
</Relationships>`;

const rootRels = `${DECL}<Relationships xmlns="${NS.rels}">
  <Relationship Id="rIdDoc" Type="${NS.r}/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rIdApp" Type="${NS.r}/extended-properties" Target="docProps/app.xml"/>
  <Relationship Id="rIdCustom" Type="${NS.r}/custom-properties" Target="docProps/custom.xml"/>
</Relationships>`;

const contentTypes = `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>`;

/* ── assemble ─────────────────────────────────────────────────────────────── */

const files = {
  '[Content_Types].xml': enc.encode(contentTypes),
  '_rels/.rels': enc.encode(rootRels),
  'word/document.xml': enc.encode(documentXml),
  'word/_rels/document.xml.rels': enc.encode(documentRels),
  'word/comments.xml': enc.encode(commentsXml),
  'word/commentsExtended.xml': enc.encode(commentsExtendedXml),
  'word/people.xml': enc.encode(peopleXml),
  'word/styles.xml': enc.encode(stylesXml),
  'word/settings.xml': enc.encode(settingsXml),
  'word/theme/theme1.xml': enc.encode(themeXml),
  'word/header1.xml': enc.encode(headerXml),
  'word/footer1.xml': enc.encode(footerXml),
  'docProps/core.xml': enc.encode(coreXml),
  'docProps/app.xml': enc.encode(appXml),
  'docProps/custom.xml': enc.encode(customXml),
  'word/media/image1.png': photo(760, 560, { dark: [176, 78, 62], light: [232, 176, 152] }),
  'word/media/image2.png': photo(720, 540, { dark: [58, 92, 148], light: [168, 196, 232] }),
  'word/media/image3.png': photo(700, 520, { dark: [70, 120, 84], light: [176, 214, 186] }),
  'word/media/image4.png': photo(680, 500, { dark: [124, 88, 152], light: [204, 184, 224] }),
};

const zip = zipSync(files, { level: 9 });
mkdirSync(resolve(root, 'public/samples'), { recursive: true });
writeFileSync(resolve(root, 'public/samples/contract-draft.docx'), zip);

console.log(`wrote public/samples/contract-draft.docx (${(zip.length / 1024).toFixed(0)} KB)`);
