// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * The OPC container.
 *
 * A .docx is a ZIP of XML parts wired together by relationship parts. This
 * module turns the bytes into parts and resolves a relationship id to the part
 * it points at. Nothing in here knows anything about WordprocessingML.
 *
 * FOUR THINGS IT IS DELIBERATELY STRICT ABOUT.
 *
 * 1. A FILE THAT IS NOT A ZIP MUST BE NAMED, NOT GUESSED AT. A password-
 *    protected Office file is not a damaged .docx: it is a different container
 *    entirely — an OLE2/CFB compound file with the OOXML package encrypted
 *    inside it — and so is a legacy .doc. Same extension, same icon. Telling
 *    somebody their contract is corrupt when it is merely encrypted is a bad
 *    answer, and the magic bytes distinguish the two exactly.
 *
 * 2. THE MEDIA IS NEVER EXTRACTED WHOLESALE. Measured on a 60 MiB package,
 *    `unzipSync` over everything costs about 67 MiB of extra heap, while the
 *    same call filtered to the XML and .rels parts costs a few hundred
 *    kilobytes. Note what the saving actually is: in real documents every
 *    media entry is STORED rather than deflated, so this avoids a copy and an
 *    allocation rather than a decompression — fflate slices stored entries out
 *    of the buffer instead of aliasing them. Streaming is the wrong lever and
 *    measured SLOWER (~39 ms against ~32 ms): the whole file is already an
 *    ArrayBuffer before fflate sees it, so only the FILTER saves anything.
 *    Media is extracted one entry at a time, and only for pictures that carry a
 *    crop — three of twelve pictures in a measured corpus.
 *
 * 3. PART NAMES ARE RESOLVED AND PERCENT-DECODED, NOT CONCATENATED. A Target is
 *    relative to the directory of the part that owns the relationship, real
 *    files use `../`, and a target with a space in it is written
 *    `image%201.png` while the ZIP entry is named `image 1.png`. Any of the
 *    three, got wrong, makes the finding silently disappear.
 *
 * 4. THE MAIN DOCUMENT IS FOUND THROUGH THE RELATIONSHIP GRAPH. Nothing in OPC
 *    requires the name `word/document.xml`; it is a convention. The package
 *    root relationship of type `.../officeDocument` is what actually names it.
 */

import { unzipSync } from 'fflate';
import { attr, documentElement, type XNode } from './xml';

export class ContainerError extends Error {
  /** A short machine-readable reason, so the UI can pick its own wording. */
  readonly reason: 'encrypted' | 'not-a-zip' | 'unreadable' | 'not-a-word-document' | 'too-large';

  constructor(reason: ContainerError['reason'], message: string) {
    super(message);
    this.reason = reason;
  }
}

export interface Relationship {
  id: string;
  type: string;
  /** The raw Target attribute, exactly as written in the file. */
  target: string;
  /** True when TargetMode="External" — the target is a URI, not a part. */
  external: boolean;
  /**
   * The resolved part name, or null when the relationship is external or the
   * target does not resolve to a part that exists in this package.
   */
  part: string | null;
  /** The part that declared this relationship. */
  owner: string;
}

export interface Package {
  /** Text parts only: XML and .rels, inflated. */
  parts: Map<string, string>;
  /** EVERY entry in the ZIP, including the media that was not inflated. */
  entries: { name: string; size: number }[];
  /** The main document part, found through the relationship graph. */
  mainPart: string;
  /** The original bytes, kept so a single media entry can be inflated later. */
  zip: Uint8Array;
}

const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];
/** OLE2 / Compound File Binary — a password-protected Office file, or a legacy .doc. */
const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/**
 * Above this, the tab is likelier to be killed than to finish.
 *
 * Resident cost is roughly one to two times the package size once the input
 * buffer, the extracted XML and its string copy are all live — the multiplier
 * depends on the document, because V8 stores a pure-ASCII part at one byte per
 * character and a part containing a single curly quote at two. A mobile Safari
 * tab dies somewhere in that region without an error anyone can act on, and
 * refusing with a number is a better outcome than a blank tab.
 */
const MAX_PACKAGE_BYTES = 100 * 1024 * 1024;

const OFFICE_DOCUMENT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

function startsWith(bytes: Uint8Array, magic: number[]): boolean {
  if (bytes.length < magic.length) return false;
  for (let i = 0; i < magic.length; i++) if (bytes[i] !== magic[i]) return false;
  return true;
}

/** True for a part whose bytes are worth inflating up front. */
function isTextPart(name: string): boolean {
  return /\.(xml|rels)$/i.test(name);
}

export function openPackage(bytes: Uint8Array): Package {
  // The CFB test must come FIRST. An encrypted file would fail the ZIP test
  // too, but "corrupt" and "password-protected" are completely different things
  // to be told about a document you are about to send.
  if (startsWith(bytes, CFB_MAGIC)) {
    throw new ContainerError(
      'encrypted',
      'This is a password-protected Word document, or a legacy .doc from Word 2003 or earlier. Either way its contents sit inside an outer container that docxray cannot read — and in the password-protected case nothing can read it without the password. Open it in Word, save it as an unprotected .docx, and try again.',
    );
  }
  if (!startsWith(bytes, ZIP_MAGIC)) {
    throw new ContainerError(
      'not-a-zip',
      'This is not a .docx. A Word document is a ZIP package and this file does not begin like one — a PDF, an RTF or an HTML file saved with the wrong extension all look like this.',
    );
  }
  if (bytes.length > MAX_PACKAGE_BYTES) {
    throw new ContainerError(
      'too-large',
      `This package is ${(bytes.length / 1024 / 1024).toFixed(0)} MB. docxray reads the whole document in memory and refuses above ${MAX_PACKAGE_BYTES / 1024 / 1024} MB, because past that a browser tab is more likely to be killed than to finish — which would look like a crash rather than a limit.`,
    );
  }

  // The filter callback is called for EVERY entry, so it doubles as the way to
  // enumerate the media without inflating any of it.
  const entries: { name: string; size: number }[] = [];
  let raw: Record<string, Uint8Array>;
  try {
    raw = unzipSync(bytes, {
      filter: (file) => {
        entries.push({ name: file.name, size: file.originalSize ?? 0 });
        return !file.name.endsWith('/') && isTextPart(file.name);
      },
    });
  } catch (error) {
    // fflate's own message is not shown to the user. It says `invalid zip data`
    // for a truncated file but `unknown compression type 16` for one with bytes
    // prepended — which is the same problem to the person holding the file, and
    // the second message would send them looking for a compression setting that
    // does not exist.
    throw new ContainerError(
      'unreadable',
      'This file begins like a Word document but its ZIP structure could not be read. It is most likely truncated — a download or an email attachment that did not finish — so try getting a fresh copy.',
    );
  }

  const decoder = new TextDecoder('utf-8');
  const parts = new Map<string, string>();
  for (const [name, data] of Object.entries(raw)) {
    parts.set(normalisePartName(name), decodeXml(data, decoder));
  }

  const mainPart = findMainPart(parts);
  if (!mainPart) {
    const names = entries.map((e) => e.name);
    throw new ContainerError(
      'not-a-word-document',
      names.some((n) => n.startsWith('xl/'))
        ? 'This is an Excel workbook, not a Word document. docxray reads .docx only.'
        : names.some((n) => n.startsWith('ppt/'))
          ? 'This is a PowerPoint presentation, not a Word document. docxray reads .docx only.'
          : 'This ZIP does not contain a Word document part, so it is not a .docx.',
    );
  }

  return { parts, entries, mainPart, zip: bytes };
}

/**
 * Inflates exactly one entry, on demand.
 *
 * Used for media, which is the bulk of a package's bytes and almost none of its
 * information: only a picture with a real crop is ever decoded.
 */
export function inflateEntry(zip: Uint8Array, name: string): Uint8Array | undefined {
  const wanted = normalisePartName(name);
  try {
    const out = unzipSync(zip, { filter: (file) => normalisePartName(file.name) === wanted });
    for (const value of Object.values(out)) return value;
  } catch {
    return undefined;
  }
  return undefined;
}

/**
 * Follows the package root relationship to the main document part.
 *
 * Falls back to the conventional name only when `_rels/.rels` is missing or
 * malformed, so a package with an unusual layout still works while a package
 * with a normal one is never guessed at.
 */
function findMainPart(parts: Map<string, string>): string | null {
  const rootRels = parts.get('_rels/.rels');
  if (rootRels) {
    // Deliberately a cheap scan rather than a parse: this runs before the XML
    // reader is involved, and the only thing needed is one Target.
    const pattern = /<Relationship\b[^>]*>/g;
    for (const match of rootRels.matchAll(pattern)) {
      const tag = match[0];
      if (!tag.includes(OFFICE_DOCUMENT_REL)) continue;
      const target = /\bTarget\s*=\s*"([^"]*)"/.exec(tag)?.[1];
      if (!target) continue;
      // `_rels/.rels` describes the PACKAGE, so its targets resolve against the
      // package root rather than against the `_rels/` directory it lives in.
      const resolved = resolveTarget('', target);
      if (parts.has(resolved)) return resolved;
    }
  }
  return parts.has('word/document.xml') ? 'word/document.xml' : null;
}

/** Strips a leading slash, percent-decodes, and collapses `.`/`..`. */
export function normalisePartName(name: string): string {
  let decoded = name;
  try {
    // A Target with a space is written `image%201.png` while the ZIP entry is
    // named `image 1.png`. Decoding is what makes the two compare equal.
    decoded = decodeURIComponent(name);
  } catch {
    // A stray `%` that is not an escape is legal in a ZIP entry name and throws
    // here; the raw name is then already correct.
  }
  const segments: string[] = [];
  for (const segment of decoded.replace(/^\/+/, '').split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') {
      segments.pop();
      continue;
    }
    segments.push(segment);
  }
  return segments.join('/');
}

/** The `_rels/<file>.rels` part that holds a given part's relationships. */
export function relsPartFor(partName: string): string {
  const cut = partName.lastIndexOf('/');
  const dir = cut === -1 ? '' : partName.slice(0, cut + 1);
  const file = cut === -1 ? partName : partName.slice(cut + 1);
  return `${dir}_rels/${file}.rels`;
}

/**
 * Resolves a relationship Target against the part that declares it.
 *
 * An absolute Target (`/word/media/x.png`) is package-rooted. Anything else is
 * relative to the OWNING PART'S DIRECTORY, which is why this takes the owner
 * rather than a base directory — passing the wrong one is the bug that makes
 * every header image silently unresolvable.
 */
export function resolveTarget(ownerPart: string, target: string): string {
  if (target.startsWith('/')) return normalisePartName(target);
  const cut = ownerPart.lastIndexOf('/');
  const dir = cut === -1 ? '' : ownerPart.slice(0, cut + 1);
  return normalisePartName(dir + target);
}

/**
 * Decodes a part as text.
 *
 * A UTF-16 part is legal XML and Word does not write one, but a converter
 * might; the BOM is the only reliable signal and TextDecoder cannot switch on
 * it by itself.
 */
export function decodeXml(bytes: Uint8Array, decoder = new TextDecoder('utf-8')): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  const text = decoder.decode(bytes);
  // A UTF-8 BOM survives decoding as U+FEFF and would sit before the `<?xml`
  // declaration, where the parser would treat it as stray character data.
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/**
 * Reads one `.rels` part.
 *
 * TWO NAMESPACE FACTS THAT LOOK LIKE ONE. The `.rels` ROOT element lives in
 * `.../package/2006/relationships`, while the `r:embed` and `r:id` attributes
 * that reference these ids live in `.../officeDocument/2006/relationships`.
 * They differ by one path segment and are constantly conflated.
 *
 * And the `Relationship` element's own attributes — `Id`, `Type`, `Target`,
 * `TargetMode` — are UNPREFIXED, which in XML means they are in NO namespace
 * and do not inherit the element's default. Looking them up in the relationship
 * namespace finds nothing at all, silently.
 */
export function parseRels(root: XNode | undefined, ownerPart: string, exists: (part: string) => boolean): Map<string, Relationship> {
  const out = new Map<string, Relationship>();
  const element = documentElement(root ?? { ns: '', local: '', attrs: [], children: [], text: '' });
  if (!element || element.ns !== RELS_NS || element.local !== 'Relationships') return out;

  for (const node of element.children) {
    if (node.ns !== RELS_NS || node.local !== 'Relationship') continue;
    const get = (local: string) => attr(node, '', local);
    const id = get('Id');
    const target = get('Target');
    if (!id || target === undefined) continue;
    const external = (get('TargetMode') ?? '') === 'External';
    let part: string | null = null;
    if (!external) {
      // A fragment identifier is not part of the name of a part.
      const resolved = resolveTarget(ownerPart, target.split('#')[0]);
      part = exists(resolved) ? resolved : null;
    }
    out.set(id, { id, type: get('Type') ?? '', target, external, part, owner: ownerPart });
  }
  return out;
}

/** Relationship type URIs docxray follows. */
export const REL = {
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  oleObject: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
  package: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
  attachedTemplate: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
  numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  glossaryDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument',
  aFChunk: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk',
  // The year in a Microsoft relationship URI does NOT match the year in the
  // corresponding namespace URI, so neither can be derived from the other.
  commentsExtended: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
  commentsIds: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
  commentsExtensible: 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
  people: 'http://schemas.microsoft.com/office/2011/relationships/people',
  vbaProject: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
} as const;
