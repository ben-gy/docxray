// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

import { describe, expect, it } from 'vitest';
import { documentElement, parseXml } from '../src/xml';
import { runText, walkContent, NS as WNS } from '../src/wordml';
import { scanRevisions } from '../src/revisions';
import { scanComments, threads } from '../src/comments';
import { cropGeometry, isCropped, percentage, scanPictures, vmlCrop } from '../src/images';
import { scanFields, isRevealingField, collectReferences, externalTargets } from '../src/links';
import {
  alternateContentTextBox,
  commentsExtendedXml,
  commentsXml,
  del,
  delRun,
  documentXml,
  drawing,
  ins,
  para,
  run,
  sdt,
  table,
  vmlPicture,
  type CommentSpec,
} from './fixtures/docx';

const body = (inner: string) => documentElement(parseXml(documentXml(inner))) as ReturnType<typeof documentElement>;
const el = (inner: string) => body(inner)!;

/* ── tracked changes ──────────────────────────────────────────────────────── */

describe('tracked changes', () => {
  it('reads DELETED text, which lives in w:delText and not w:t', () => {
    // The single most damaging failure this walker can have: the right count of
    // deletions with none of the content, on a tool whose entire purpose is
    // showing the content.
    const scan = scanRevisions(el(para(del({ id: 1, author: 'Jo' }, delRun('the indemnity clause')))), 'p');
    expect(scan.revisions).toHaveLength(1);
    expect(scan.revisions[0].kind).toBe('delete');
    expect(scan.revisions[0].text).toBe('the indemnity clause');
    expect(scan.revisions[0].author).toBe('Jo');
  });

  it('does not attribute a nested revision’s text to the outer one', () => {
    // An insertion later deleted by a second reviewer is w:ins > w:del. Both are
    // real, separately attributed changes; if the outer also claims the inner's
    // words, the same sentence is reported twice under two different names.
    const xml = para(ins({ id: 1, author: 'Ada' }, del({ id: 2, author: 'Bo' }, delRun('net 30 days'))));
    const scan = scanRevisions(el(xml), 'p');
    expect(scan.revisions).toHaveLength(2);
    const insertion = scan.revisions.find((r) => r.kind === 'insert');
    const deletion = scan.revisions.find((r) => r.kind === 'delete');
    expect(deletion?.text).toBe('net 30 days');
    expect(deletion?.author).toBe('Bo');
    // The outer insertion has no text of its own — all of it belongs to the
    // deletion inside it.
    expect(insertion?.text).toBe('');
  });

  it('names a paragraph-mark deletion instead of reporting an empty deletion', () => {
    // `w:del` inside `w:rPr` means a paragraph mark was removed — two
    // paragraphs joined. It is a genuine tracked change with an author and no
    // text, and rendering it as an empty deletion makes the list look broken.
    const xml = `<w:p><w:pPr><w:rPr><w:del w:id="7" w:author="Kim"/></w:rPr></w:pPr>${run('text')}</w:p>`;
    const scan = scanRevisions(el(xml), 'p');
    const markRevision = scan.revisions.find((r) => r.scope === 'paragraph-mark');
    expect(markRevision).toBeDefined();
    expect(markRevision?.author).toBe('Kim');
    expect(markRevision?.text).toBe('');
  });

  it('reports a deleted table row as a row deletion', () => {
    const xml = `<w:tbl><w:tr><w:trPr><w:del w:id="9" w:author="Sam"/></w:trPr><w:tc>${para(run('cell'))}</w:tc></w:tr></w:tbl>`;
    const scan = scanRevisions(el(xml), 'p');
    expect(scan.revisions.find((r) => r.scope === 'table-row')?.author).toBe('Sam');
  });

  it('collects formatting revisions separately and never enters them', () => {
    // A `w:rPrChange` contains the PREVIOUS properties. Descending into it would
    // report historical formatting as if it were current.
    const xml = para(
      `<w:r><w:rPr><w:rPrChange w:id="3" w:author="Lee" w:date="2026-01-01T00:00:00Z"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>styled</w:t></w:r>`,
    );
    const scan = scanRevisions(el(xml), 'p');
    expect(scan.revisions).toHaveLength(0);
    expect(scan.formats).toHaveLength(1);
    expect(scan.formats[0].author).toBe('Lee');
    expect(scan.formats[0].what).toBe('character formatting');
  });

  it('finds changes inside a nested table, a text box and a content control', () => {
    const inner = para(ins({ id: 1, author: 'Deep' }, run('buried')));
    const xml = table(table(sdt(alternateContentTextBox(inner))));
    const scan = scanRevisions(el(xml), 'p');
    expect(scan.revisions).toHaveLength(1);
    expect(scan.revisions[0].text).toBe('buried');
  });
});

/* ── markup compatibility ─────────────────────────────────────────────────── */

describe('mc:AlternateContent', () => {
  it('counts a text box ONCE, not once per branch', () => {
    // Word writes the same text twice — a DrawingML shape in mc:Choice and a VML
    // shape in mc:Fallback. A walker that visits both reports two of everything
    // inside every text box in the document.
    const inner = para(ins({ id: 1, author: 'Ada' }, run('DRAFT — do not send')));
    const scan = scanRevisions(el(alternateContentTextBox(inner)), 'p');
    expect(scan.revisions).toHaveLength(1);
  });

  it('counts a picture ONCE when the two branches are different representations', () => {
    // Measured in a real document: Choice holds a w:drawing and Fallback holds a
    // w:pict of the SAME picture. Without branch selection this is a double
    // count in the headline feature.
    const bothBranches =
      `<mc:AlternateContent><mc:Choice Requires="wps">${drawing('rId1', { l: 20000 })}</mc:Choice>` +
      `<mc:Fallback>${vmlPicture('rId1', { cropleft: '0.2' })}</mc:Fallback></mc:AlternateContent>`;
    expect(scanPictures(el(para(bothBranches)))).toHaveLength(1);
  });

  it('falls back when there is no Choice at all', () => {
    const only = `<mc:AlternateContent><mc:Fallback>${para(run('fallback only'))}</mc:Fallback></mc:AlternateContent>`;
    let text = '';
    walkContent(el(only), (node) => {
      if (node.ns === WNS.w && node.local === 'r') text += runText(node);
      return undefined;
    });
    expect(text).toBe('fallback only');
  });
});

/* ── comments ─────────────────────────────────────────────────────────────── */

describe('comments', () => {
  const specs: CommentSpec[] = [
    { id: 1, author: 'Ada', initials: 'A', text: 'Is this figure right?', paraId: 'AAAA0001', done: false },
    { id: 2, author: 'Bo', text: 'Checked, it is.', paraId: 'AAAA0002', parentParaId: 'AAAA0001', done: false },
    { id: 3, author: 'Cy', text: 'Approved by legal.', paraId: 'AAAA0003', done: true },
  ];

  const scan = () =>
    scanComments(
      documentElement(parseXml(commentsXml(specs))),
      documentElement(parseXml(commentsExtendedXml(specs))),
      undefined,
    );

  it('reads author, initials and text', () => {
    const result = scan();
    expect(result.comments).toHaveLength(3);
    expect(result.comments[0].author).toBe('Ada');
    expect(result.comments[0].initials).toBe('A');
    expect(result.comments[0].text).toBe('Is this figure right?');
  });

  it('threads a reply under its parent', () => {
    const grouped = threads(scan());
    const thread = grouped.find((g) => g.root.id === '1');
    expect(thread?.replies.map((r) => r.author)).toEqual(['Bo']);
    expect(grouped).toHaveLength(2);
  });

  it('reports a resolved thread as resolved — the headline for this finding', () => {
    // "You resolved it, you did not delete it." A resolved comment is fully
    // present in the file.
    const result = scan();
    expect(result.comments.find((c) => c.id === '3')?.resolved).toBe(true);
    expect(result.comments.find((c) => c.id === '1')?.resolved).toBe(false);
  });

  it('treats done="off" as NOT resolved', () => {
    // Regression. An earlier version tested only against "0" and "false", so
    // `off` — the third legal spelling of false in ST_OnOff — reported a live
    // thread as dealt with.
    const extended = `<?xml version="1.0"?><w15:commentsEx xmlns:w15="${WNS.w15}"><w15:commentEx w15:paraId="AAAA0001" w15:done="off"/></w15:commentsEx>`;
    const result = scanComments(
      documentElement(parseXml(commentsXml([specs[0]]))),
      documentElement(parseXml(extended)),
      undefined,
    );
    expect(result.comments[0].resolved).toBe(false);
  });

  it('accepts "on" and "true" as resolved', () => {
    for (const value of ['on', 'true', '1']) {
      const extended = `<?xml version="1.0"?><w15:commentsEx xmlns:w15="${WNS.w15}"><w15:commentEx w15:paraId="AAAA0001" w15:done="${value}"/></w15:commentsEx>`;
      const result = scanComments(
        documentElement(parseXml(commentsXml([specs[0]]))),
        documentElement(parseXml(extended)),
        undefined,
      );
      expect(result.comments[0].resolved, value).toBe(true);
    }
  });

  it('joins on the LAST paragraph of a multi-paragraph comment', () => {
    // The spec points at the last paragraph. Taking the first works on every
    // single-paragraph comment and then silently breaks on the long, substantive
    // one somebody most wants to catch.
    const multi = `<?xml version="1.0"?><w:comments xmlns:w="${WNS.w}" xmlns:w14="${WNS.w14}">
      <w:comment w:id="1" w:author="Ada">${para(run('first line'), { paraId: 'BBBB0001' })}${para(run('second line'), { paraId: 'BBBB0002' })}</w:comment>
    </w:comments>`;
    const extended = `<?xml version="1.0"?><w15:commentsEx xmlns:w15="${WNS.w15}"><w15:commentEx w15:paraId="BBBB0002" w15:done="1"/></w15:commentsEx>`;
    const result = scanComments(documentElement(parseXml(multi)), documentElement(parseXml(extended)), undefined);
    expect(result.comments[0].resolved).toBe(true);
  });

  it('says resolved state is UNKNOWN when the file records none', () => {
    // Absence of commentsExtended is a fact about the producer, not about the
    // document. Showing everything as unresolved would be a confident wrong
    // answer about whether a conversation had been dealt with.
    const result = scanComments(documentElement(parseXml(commentsXml(specs))), undefined, undefined);
    expect(result.hasThreadInfo).toBe(false);
    expect(result.comments.every((c) => c.resolved === undefined)).toBe(true);
    expect(threads(result)).toHaveLength(3);
  });

  it('withdraws threading when two comments share a paraId', () => {
    const colliding: CommentSpec[] = [
      { id: 1, author: 'Ada', text: 'one', paraId: 'DEAD0001' },
      { id: 2, author: 'Bo', text: 'two', paraId: 'DEAD0001' },
    ];
    const result = scanComments(
      documentElement(parseXml(commentsXml(colliding))),
      documentElement(parseXml(commentsExtendedXml(colliding))),
      undefined,
    );
    expect(result.paraIdCollision).toBe(true);
    expect(result.hasThreadInfo).toBe(false);
  });

  it('recovers the document text a comment is anchored to', () => {
    const doc = el(para(`<w:commentRangeStart w:id="1"/>${run('the disputed clause')}<w:commentRangeEnd w:id="1"/>`));
    const result = scanComments(documentElement(parseXml(commentsXml([specs[0]]))), undefined, doc);
    expect(result.comments[0].anchor).toBe('the disputed clause');
  });

  it('does not hang on a thread that is its own ancestor', () => {
    const cyclic: CommentSpec[] = [
      { id: 1, author: 'A', text: 'a', paraId: 'C0000001', parentParaId: 'C0000002' },
      { id: 2, author: 'B', text: 'b', paraId: 'C0000002', parentParaId: 'C0000001' },
    ];
    const result = scanComments(
      documentElement(parseXml(commentsXml(cyclic))),
      documentElement(parseXml(commentsExtendedXml(cyclic))),
      undefined,
    );
    expect(() => threads(result)).not.toThrow();
  });
});

/* ── crops ────────────────────────────────────────────────────────────────── */

describe('crop arithmetic', () => {
  it('parses both legal spellings of ST_Percentage', () => {
    expect(percentage('50000')).toBeCloseTo(0.5, 10);
    expect(percentage('50%')).toBeCloseTo(0.5, 10);
    expect(percentage('12.5%')).toBeCloseTo(0.125, 10);
    expect(percentage('-5000')).toBeCloseTo(-0.05, 10);
    expect(percentage(undefined)).toBe(0);
  });

  it('parses the three VML crop spellings, which are fractions not thousandths', () => {
    expect(vmlCrop('0.25')).toBeCloseTo(0.25, 10);
    expect(vmlCrop('.25')).toBeCloseTo(0.25, 10);
    expect(vmlCrop('25%')).toBeCloseTo(0.25, 10);
    expect(vmlCrop('16384f')).toBeCloseTo(0.25, 6);
  });

  it('computes the worked example exactly', () => {
    // l=25%, t=10%, r=0, b=40% on a 4000x3000 photograph: 3000x1500 visible out
    // of 12,000,000 pixels, so 2.667x more image is stored than is shown.
    const geometry = cropGeometry({ left: 0.25, top: 0.1, right: 0, bottom: 0.4 }, 4000, 3000);
    expect(geometry.x).toBe(1000);
    expect(geometry.y).toBe(300);
    expect(geometry.width).toBe(3000);
    expect(geometry.height).toBe(1500);
    expect(geometry.ratio).toBeCloseTo(2.6666666, 6);
    expect(geometry.hiddenFraction).toBeCloseTo(0.625, 10);
    // The closed form has to agree, or one of the two is wrong.
    expect(1 / ((1 - 0.25 - 0) * (1 - 0.1 - 0.4))).toBeCloseTo(geometry.ratio, 6);
  });

  it('treats the four values as INSETS and not as coordinates', () => {
    // Read as coordinates, l=0.25/r=0.25 would give a visible width of 0. As
    // insets it is half the image, which is what Word draws.
    const geometry = cropGeometry({ left: 0.25, top: 0, right: 0.25, bottom: 0 }, 1000, 100);
    expect(geometry.width).toBe(500);
    expect(geometry.x).toBe(250);
  });

  it('clamps a negative inset, which is an outset and not more image', () => {
    const geometry = cropGeometry({ left: -0.5, top: 0, right: 0, bottom: 0 }, 100, 100);
    expect(geometry.x).toBe(0);
    expect(geometry.width).toBe(100);
    expect(geometry.ratio).toBeCloseTo(1, 10);
  });

  it('reports a degenerate crop instead of dividing by zero', () => {
    const geometry = cropGeometry({ left: 0.7, top: 0, right: 0.7, bottom: 0 }, 100, 100);
    expect(geometry.degenerate).toBe(true);
    expect(Number.isFinite(geometry.ratio)).toBe(true);
  });

  it('does not call an EMPTY srcRect a crop', () => {
    // Measured on a real corpus: nine of twelve srcRect elements were empty.
    // Reporting on the element's presence would flag a crop on nearly every
    // document that contains a picture.
    const pictures = scanPictures(el(para(drawing('rId1'))));
    expect(pictures).toHaveLength(1);
    expect(isCropped(pictures[0].crop)).toBe(false);
  });

  it('does not mistake a:stretch/a:fillRect for a crop', () => {
    // fillRect is the same type with the same four attributes and is a
    // DESTINATION rectangle. The fixture emits one on every drawing.
    const pictures = scanPictures(el(para(drawing('rId1', { l: 10000 }))));
    expect(pictures[0].crop.left).toBeCloseTo(0.1, 10);
    expect(pictures[0].crop.right).toBe(0);
  });

  it('reads a VML crop off v:imagedata with unprefixed attributes', () => {
    const pictures = scanPictures(el(para(vmlPicture('rId9', { cropleft: '0.1', cropbottom: '25%' }))));
    expect(pictures).toHaveLength(1);
    expect(pictures[0].via).toBe('vml');
    expect(pictures[0].crop.left).toBeCloseTo(0.1, 10);
    expect(pictures[0].crop.bottom).toBeCloseTo(0.25, 10);
  });
});

/* ── fields and links ─────────────────────────────────────────────────────── */

describe('field instructions', () => {
  it('reassembles an instruction split across runs', () => {
    // Word breaks a field code wherever it likes, often mid-path. Matching
    // per-run finds two unrelated fragments.
    const xml = para(
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
        `<w:r><w:instrText xml:space="preserve"> INCLUDETEXT "\\\\\\\\server\\\\Legal\\\\</w:instrText></w:r>` +
        `<w:r><w:instrText xml:space="preserve">Project Falcon\\\\terms.docx" </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
        `<w:r><w:t>Standard terms</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
    );
    const fields = scanFields(el(xml), 'p');
    expect(fields).toHaveLength(1);
    expect(fields[0].instruction).toContain('Project Falcon');
    expect(fields[0].instruction).toContain('INCLUDETEXT');
    expect(fields[0].cachedResult).toBe('Standard terms');
    expect(isRevealingField(fields[0].instruction)).toBe(true);
  });

  it('finds a DELETED field instruction, where a removed path hides', () => {
    const xml = para(
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
        `<w:r><w:delInstrText xml:space="preserve"> HYPERLINK "file:///C:/Users/jsmith/secret.docx" </w:delInstrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
    );
    const fields = scanFields(el(xml), 'p');
    expect(fields[0].deleted).toBe(true);
    expect(isRevealingField(fields[0].instruction)).toBe(true);
  });

  it('reads a simple field from its attribute', () => {
    const fields = scanFields(el(para(`<w:fldSimple w:instr=" AUTHOR ">${run('Jane Smith')}</w:fldSimple>`)), 'p');
    expect(fields[0].instruction).toBe('AUTHOR');
    expect(fields[0].cachedResult).toBe('Jane Smith');
  });

  it('does not treat an ordinary web hyperlink field as revealing', () => {
    expect(isRevealingField('HYPERLINK "https://example.com"')).toBe(false);
    expect(isRevealingField('HYPERLINK "file:///C:/x.docx"')).toBe(true);
  });
});

describe('external targets', () => {
  it('flags a hyperlink whose visible text was deleted as an orphan', () => {
    const doc = el(para(run('no link here')));
    const referenced = new Set<string>();
    const linkText = new Map<string, { text: string; tooltip?: string }>();
    collectReferences(doc, 'word/document.xml', referenced, linkText);

    const rels = new Map([
      [
        'rId5',
        {
          id: 'rId5',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
          target: 'file:///C:/Users/jsmith/Project%20Falcon/draft.docx',
          external: true,
          part: null,
          owner: 'word/document.xml',
        },
      ],
    ]);
    const targets = externalTargets([rels], referenced, linkText);
    expect(targets[0].orphan).toBe(true);
    // Percent-decoded, or the finding is unreadable to the person reading it.
    expect(targets[0].display).toBe('file:///C:/Users/jsmith/Project Falcon/draft.docx');
  });

  it('records the visible text and tooltip of a live hyperlink', () => {
    const doc = el(para(`<w:hyperlink r:id="rId6" w:tooltip="internal only">${run('click here')}</w:hyperlink>`));
    const referenced = new Set<string>();
    const linkText = new Map<string, { text: string; tooltip?: string }>();
    collectReferences(doc, 'word/document.xml', referenced, linkText);
    expect(referenced.has('word/document.xml#rId6')).toBe(true);
    expect(linkText.get('word/document.xml#rId6')).toEqual({ text: 'click here', tooltip: 'internal only' });
  });
});
