// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * .docx fixtures, built in the test process.
 *
 * We cannot run Word, so every fixture is a package assembled here from
 * hand-written XML parts and zipped with the same library the tool reads with.
 * That is a real limitation and it is stated in the build log: these fixtures
 * prove the WALKERS are correct against XML shaped the way each producer
 * documents, not that a given version of Word emits exactly this XML.
 *
 * What it does buy is the thing that matters most for this tool — every walker
 * can be driven through the producer variants (DrawingML and VML pictures,
 * present and absent commentsExtended, mc:AlternateContent, nested tables,
 * text boxes, content controls) deterministically, in milliseconds, with no
 * binary blobs in the repository.
 */

import { zipSync, type Zippable } from 'fflate';

export const NS = {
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
  o: 'urn:schemas-microsoft-com:office:office',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  ep: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  custom: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  vt: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
} as const;

/** The namespace declarations Word puts on `w:document`, as one attribute string. */
export const DOC_NS_ATTRS = [
  `xmlns:w="${NS.w}"`,
  `xmlns:w14="${NS.w14}"`,
  `xmlns:w15="${NS.w15}"`,
  `xmlns:r="${NS.r}"`,
  `xmlns:a="${NS.a}"`,
  `xmlns:pic="${NS.pic}"`,
  `xmlns:wp="${NS.wp}"`,
  `xmlns:mc="${NS.mc}"`,
  `xmlns:wps="${NS.wps}"`,
  `xmlns:v="${NS.v}"`,
  `xmlns:o="${NS.o}"`,
].join(' ');

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export function xmlEscape(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Wraps a body in a `w:document`/`w:body` with every prefix Word declares. */
export function documentXml(body: string): string {
  return `${XML_DECL}<w:document ${DOC_NS_ATTRS}><w:body>${body}</w:body></w:document>`;
}

/** One run of ordinary text. */
export function run(text: string, rPr = ''): string {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
}

/**
 * One run of DELETED text.
 *
 * The element is `w:delText`, not `w:t`. This is the single most common way a
 * tracked-changes reader goes wrong: it walks for `w:t`, finds nothing inside
 * `w:del`, and reports every deletion as an empty change.
 */
export function delRun(text: string, rPr = ''): string {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:delText xml:space="preserve">${xmlEscape(text)}</w:delText></w:r>`;
}

export function para(inner: string, opts: { paraId?: string; pPr?: string } = {}): string {
  const attrs = opts.paraId ? ` w14:paraId="${opts.paraId}" w14:textId="${opts.paraId}"` : '';
  return `<w:p${attrs}>${opts.pPr ? `<w:pPr>${opts.pPr}</w:pPr>` : ''}${inner}</w:p>`;
}

export interface RevisionAttrs {
  id: number;
  author: string;
  date?: string;
}

function revAttrs(a: RevisionAttrs): string {
  return `w:id="${a.id}" w:author="${xmlEscape(a.author)}"${a.date ? ` w:date="${a.date}"` : ''}`;
}

export function ins(a: RevisionAttrs, inner: string): string {
  return `<w:ins ${revAttrs(a)}>${inner}</w:ins>`;
}

export function del(a: RevisionAttrs, inner: string): string {
  return `<w:del ${revAttrs(a)}>${inner}</w:del>`;
}

export function moveFrom(a: RevisionAttrs, inner: string): string {
  return `<w:moveFrom ${revAttrs(a)}>${inner}</w:moveFrom>`;
}

export function moveTo(a: RevisionAttrs, inner: string): string {
  return `<w:moveTo ${revAttrs(a)}>${inner}</w:moveTo>`;
}

/** A comment anchor in the document body, plus the run it marks. */
export function commentAnchor(id: number, inner: string): string {
  return `<w:commentRangeStart w:id="${id}"/>${inner}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
}

export interface CommentSpec {
  id: number;
  author: string;
  initials?: string;
  date?: string;
  text: string;
  paraId: string;
  /** The paraId of the comment this one replies to. */
  parentParaId?: string;
  done?: boolean;
}

export function commentsXml(comments: CommentSpec[]): string {
  const body = comments
    .map(
      (c) =>
        `<w:comment w:id="${c.id}" w:author="${xmlEscape(c.author)}"${c.initials ? ` w:initials="${xmlEscape(c.initials)}"` : ''}${c.date ? ` w:date="${c.date}"` : ''}>${para(run(c.text), { paraId: c.paraId })}</w:comment>`,
    )
    .join('');
  return `${XML_DECL}<w:comments ${DOC_NS_ATTRS}>${body}</w:comments>`;
}

export function commentsExtendedXml(comments: CommentSpec[]): string {
  const body = comments
    .map(
      (c) =>
        `<w15:commentEx w15:paraId="${c.paraId}"${c.parentParaId ? ` w15:paraIdParent="${c.parentParaId}"` : ''} w15:done="${c.done ? '1' : '0'}"/>`,
    )
    .join('');
  return `${XML_DECL}<w15:commentsEx xmlns:w15="${NS.w15}" xmlns:w="${NS.w}">${body}</w15:commentsEx>`;
}

/* ── pictures ─────────────────────────────────────────────────────────────── */

export interface CropSpec {
  /** Thousandths of a percent, as ST_Percentage is written by Word. */
  l?: number;
  t?: number;
  r?: number;
  b?: number;
}

/** A DrawingML inline picture, optionally cropped with `a:srcRect`. */
export function drawing(relId: string, crop?: CropSpec, cx = 2000000, cy = 1500000): string {
  const srcRect = crop
    ? `<a:srcRect${crop.l ? ` l="${crop.l}"` : ''}${crop.t ? ` t="${crop.t}"` : ''}${crop.r ? ` r="${crop.r}"` : ''}${crop.b ? ` b="${crop.b}"` : ''}/>`
    : '';
  return (
    `<w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/>` +
    `<a:graphic><a:graphicData uri="${NS.pic}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="1" name="picture"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${relId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  );
}

/**
 * A legacy VML picture.
 *
 * The crop attributes are UNPREFIXED and their values are fractions written in
 * VML's own notation — `.25` or `16384f` (a 16.16 fixed-point value) — not
 * thousandths of a percent. A reader that assumes the DrawingML units here is
 * off by four orders of magnitude.
 */
export function vmlPicture(relId: string, crop: Record<string, string> = {}): string {
  const attrs = Object.entries(crop)
    .map(([k, v]) => ` ${k}="${v}"`)
    .join('');
  return `<w:r><w:pict><v:shape style="width:150pt;height:100pt"><v:imagedata r:id="${relId}"${attrs}/></v:shape></w:pict></w:r>`;
}

/**
 * An `mc:AlternateContent` block — a text box, written the way Word writes it.
 *
 * The SAME text appears in both branches. A recursive walker that descends into
 * the element without knowing what it is counts every run in it twice, which is
 * the one traversal bug that silently doubles a headline number.
 */
export function alternateContentTextBox(inner: string): string {
  return (
    `<mc:AlternateContent>` +
    `<mc:Choice Requires="wps"><w:drawing><wp:inline><a:graphic><a:graphicData uri="${NS.wps}">` +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
    `</mc:AlternateContent>`
  );
}

/** A content control wrapping block content. */
export function sdt(inner: string, alias = 'Client name'): string {
  return `<w:sdt><w:sdtPr><w:alias w:val="${xmlEscape(alias)}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
}

/** A one-cell table, so nesting can be built by putting one inside another. */
export function table(cellContent: string): string {
  return `<w:tbl><w:tr><w:tc>${cellContent}</w:tc></w:tr></w:tbl>`;
}

/* ── package assembly ─────────────────────────────────────────────────────── */

export interface PackageSpec {
  /** The `w:body` content of word/document.xml. */
  body: string;
  comments?: CommentSpec[];
  /** Omit to model a producer that writes no commentsExtended.xml. */
  withCommentsExtended?: boolean;
  settings?: string;
  core?: string;
  app?: string;
  custom?: string;
  headers?: Record<string, string>;
  footers?: Record<string, string>;
  footnotes?: string;
  endnotes?: string;
  /** Extra relationships in word/_rels/document.xml.rels, as raw XML. */
  extraRels?: string;
  /** Additional parts, e.g. `word/media/x.png`. */
  media?: Record<string, Uint8Array>;
}

const enc = new TextEncoder();

export function buildDocx(spec: PackageSpec): Uint8Array {
  const files: Zippable = {};
  const put = (name: string, text: string) => {
    files[name] = enc.encode(text);
  };

  put(
    '[Content_Types].xml',
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Default Extension="png" ContentType="image/png"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`,
  );

  put(
    '_rels/.rels',
    `${XML_DECL}<Relationships xmlns="${NS.rels}">` +
      `<Relationship Id="rIdDoc" Type="${NS.r}/officeDocument" Target="word/document.xml"/>` +
      `<Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
      `<Relationship Id="rIdApp" Type="${NS.r}/extended-properties" Target="docProps/app.xml"/>` +
      `</Relationships>`,
  );

  put('word/document.xml', documentXml(spec.body));

  const rels: string[] = [];
  if (spec.comments?.length) {
    rels.push(`<Relationship Id="rIdComments" Type="${NS.r}/comments" Target="comments.xml"/>`);
    put('word/comments.xml', commentsXml(spec.comments));
    if (spec.withCommentsExtended !== false) {
      put('word/commentsExtended.xml', commentsExtendedXml(spec.comments));
    }
  }
  for (const [name, xml] of Object.entries(spec.headers ?? {})) {
    rels.push(`<Relationship Id="rIdH${name}" Type="${NS.r}/header" Target="${name}"/>`);
    put(`word/${name}`, `${XML_DECL}<w:hdr ${DOC_NS_ATTRS}>${xml}</w:hdr>`);
  }
  for (const [name, xml] of Object.entries(spec.footers ?? {})) {
    rels.push(`<Relationship Id="rIdF${name}" Type="${NS.r}/footer" Target="${name}"/>`);
    put(`word/${name}`, `${XML_DECL}<w:ftr ${DOC_NS_ATTRS}>${xml}</w:ftr>`);
  }
  if (spec.footnotes) {
    rels.push(`<Relationship Id="rIdFn" Type="${NS.r}/footnotes" Target="footnotes.xml"/>`);
    put('word/footnotes.xml', `${XML_DECL}<w:footnotes ${DOC_NS_ATTRS}>${spec.footnotes}</w:footnotes>`);
  }
  if (spec.endnotes) {
    rels.push(`<Relationship Id="rIdEn" Type="${NS.r}/endnotes" Target="endnotes.xml"/>`);
    put('word/endnotes.xml', `${XML_DECL}<w:endnotes ${DOC_NS_ATTRS}>${spec.endnotes}</w:endnotes>`);
  }
  if (spec.settings) {
    put('word/settings.xml', `${XML_DECL}<w:settings ${DOC_NS_ATTRS}>${spec.settings}</w:settings>`);
  }
  for (const [name, bytes] of Object.entries(spec.media ?? {})) {
    files[name] = bytes;
  }
  if (spec.extraRels) rels.push(spec.extraRels);

  put('word/_rels/document.xml.rels', `${XML_DECL}<Relationships xmlns="${NS.rels}">${rels.join('')}</Relationships>`);

  put(
    'docProps/core.xml',
    spec.core ??
      `${XML_DECL}<cp:coreProperties xmlns:cp="${NS.cp}" xmlns:dc="${NS.dc}" xmlns:dcterms="${NS.dcterms}">` +
        `<dc:creator>Fixture Author</dc:creator><cp:lastModifiedBy>Fixture Editor</cp:lastModifiedBy>` +
        `<cp:revision>3</cp:revision></cp:coreProperties>`,
  );
  put('docProps/app.xml', spec.app ?? `${XML_DECL}<Properties xmlns="${NS.ep}"><TotalTime>42</TotalTime></Properties>`);
  if (spec.custom) put('docProps/custom.xml', spec.custom);

  return zipSync(files);
}

/**
 * A minimal PNG of a given size.
 *
 * Only the IHDR needs to be right — every consumer of this fixture reads the
 * dimensions and nothing else — but the CRCs are computed properly so the file
 * is a valid PNG that `createImageBitmap` would accept in a browser.
 */
export function pngOfSize(width: number, height: number): Uint8Array {
  const chunks: number[] = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

  const crcTable: number[] = [];
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (bytes: number[]) => {
    let c = 0xffffffff;
    for (const b of bytes) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const be32 = (n: number) => [(n >>> 24) & 0xff, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff];
  const chunk = (type: string, data: number[]) => {
    const typeBytes = [...type].map((ch) => ch.charCodeAt(0));
    chunks.push(...be32(data.length), ...typeBytes, ...data, ...be32(crc32([...typeBytes, ...data])));
  };

  chunk('IHDR', [...be32(width), ...be32(height), 8, 2, 0, 0, 0]);
  // A deliberately tiny, not-necessarily-decodable IDAT: nothing in the test
  // suite decodes pixels, and the browser path is exercised separately.
  chunk('IDAT', [0x78, 0x9c, 0x63, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01]);
  chunk('IEND', []);
  return new Uint8Array(chunks);
}
