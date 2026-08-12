// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import { ContainerError, inflateEntry, normalisePartName, openPackage, parseRels, relsPartFor, resolveTarget } from '../src/opc';
import { parseXml } from '../src/xml';
import { buildDocx, NS } from './fixtures/docx';

const enc = new TextEncoder();

describe('container detection', () => {
  it('names a password-protected file rather than calling it corrupt', () => {
    // A .docx with a password is an OLE2 compound file, not a damaged ZIP.
    // Telling somebody their contract is broken when it is merely encrypted is
    // the wrong answer, and these eight bytes are the whole difference.
    const cfb = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    expect(() => openPackage(cfb)).toThrow(ContainerError);
    try {
      openPackage(cfb);
    } catch (error) {
      expect((error as ContainerError).reason).toBe('encrypted');
      expect((error as ContainerError).message).toContain('password');
      expect((error as ContainerError).message).not.toContain('corrupt');
    }
  });

  it('rejects a PDF, an RTF and an HTML file by name', () => {
    for (const [label, bytes] of [
      ['PDF', enc.encode('%PDF-1.7\n')],
      ['RTF', enc.encode('{\\rtf1\\ansi')],
      ['HTML', enc.encode('<!DOCTYPE html>')],
    ] as [string, Uint8Array][]) {
      try {
        openPackage(bytes);
        throw new Error(`${label} was accepted`);
      } catch (error) {
        expect((error as ContainerError).reason, label).toBe('not-a-zip');
      }
    }
  });

  it('tells an .xlsx and a .pptx apart from a damaged document', () => {
    const xlsx = zipSync({ 'xl/workbook.xml': enc.encode('<x/>') });
    try {
      openPackage(xlsx);
      throw new Error('accepted');
    } catch (error) {
      expect((error as ContainerError).reason).toBe('not-a-word-document');
      expect((error as ContainerError).message).toContain('Excel');
    }
  });

  it('refuses a package too large to finish, with the number in the message', () => {
    // Better than a tab that dies silently, which reads as a crash rather than
    // a limit. The header still has to look like a ZIP to get this far.
    const huge = new Uint8Array(101 * 1024 * 1024);
    huge.set([0x50, 0x4b, 0x03, 0x04]);
    try {
      openPackage(huge);
      throw new Error('accepted');
    } catch (error) {
      expect((error as ContainerError).reason).toBe('too-large');
      expect((error as ContainerError).message).toMatch(/100 MB/);
    }
  });

  it('reports a truncated ZIP as unreadable rather than throwing raw', () => {
    const good = buildDocx({ body: '' });
    const truncated = good.slice(0, Math.floor(good.length / 2));
    try {
      openPackage(truncated);
      throw new Error('accepted');
    } catch (error) {
      expect(error).toBeInstanceOf(ContainerError);
      expect((error as ContainerError).reason).toBe('unreadable');
    }
  });
});

describe('package reading', () => {
  it('finds the main part through the relationship graph', () => {
    const pkg = openPackage(buildDocx({ body: '' }));
    expect(pkg.mainPart).toBe('word/document.xml');
  });

  it('enumerates every entry including the media it did not inflate', () => {
    // The filter callback is what makes this possible: it sees every entry
    // while only the XML is decompressed.
    const pkg = openPackage(
      buildDocx({ body: '', media: { 'word/media/image1.png': new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]) } }),
    );
    expect(pkg.entries.map((e) => e.name)).toContain('word/media/image1.png');
    // ...and it is NOT among the inflated text parts.
    expect(pkg.parts.has('word/media/image1.png')).toBe(false);
  });

  it('inflates one media entry on demand', () => {
    const payload = new Uint8Array([9, 8, 7, 6, 5]);
    const zip = buildDocx({ body: '', media: { 'word/media/image1.png': payload } });
    expect(inflateEntry(zip, 'word/media/image1.png')).toEqual(payload);
    expect(inflateEntry(zip, 'word/media/nothere.png')).toBeUndefined();
  });
});

describe('part name resolution', () => {
  it('percent-decodes, so a Target with a space matches its ZIP entry', () => {
    // Written `image%201.png` in the relationship, stored as `image 1.png` in
    // the archive. Without decoding the picture silently has no bytes.
    expect(normalisePartName('word/media/image%201.png')).toBe('word/media/image 1.png');
  });

  it('survives a stray per-cent that is not an escape', () => {
    expect(normalisePartName('word/media/100%.png')).toBe('word/media/100%.png');
  });

  it('resolves relative to the OWNING PART, not to the package root', () => {
    // The bug this guards: resolving a header's image against the document's
    // directory. Both look plausible and only one finds the file.
    expect(resolveTarget('word/document.xml', 'media/image1.png')).toBe('word/media/image1.png');
    expect(resolveTarget('word/header2.xml', '../word/media/x.png')).toBe('word/media/x.png');
    expect(resolveTarget('word/document.xml', '/word/media/abs.png')).toBe('word/media/abs.png');
  });

  it('points at the right .rels part for any part', () => {
    expect(relsPartFor('word/document.xml')).toBe('word/_rels/document.xml.rels');
    expect(relsPartFor('word/header1.xml')).toBe('word/_rels/header1.xml.rels');
  });
});

describe('relationship parsing', () => {
  const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${NS.r}/image" Target="media/image1.png"/>
    <Relationship Id="rId2" Type="${NS.r}/hyperlink" Target="file:///C:/Users/jsmith/draft%20v3.docx" TargetMode="External"/>
    <Relationship Id="rId3" Type="${NS.r}/image" Target="media/missing.png"/>
  </Relationships>`;

  it('reads unprefixed attributes, which are in NO namespace', () => {
    // The whole part fails silently if these are looked up in the relationships
    // namespace: `Id`, `Type` and `Target` carry no prefix, and an unprefixed
    // attribute does not inherit the element's default namespace.
    const map = parseRels(parseXml(rels), 'word/document.xml', (name) => name === 'word/media/image1.png');
    expect(map.size).toBe(3);
    expect(map.get('rId1')?.part).toBe('word/media/image1.png');
  });

  it('marks an external target and leaves its part null', () => {
    const map = parseRels(parseXml(rels), 'word/document.xml', () => false);
    expect(map.get('rId2')?.external).toBe(true);
    expect(map.get('rId2')?.part).toBeNull();
  });

  it('leaves part null when the target does not exist in the package', () => {
    const map = parseRels(parseXml(rels), 'word/document.xml', (name) => name === 'word/media/image1.png');
    expect(map.get('rId3')?.part).toBeNull();
  });

  it('returns nothing for a part that is not a relationships document', () => {
    expect(parseRels(parseXml('<notrels/>'), 'x', () => true).size).toBe(0);
    expect(parseRels(undefined, 'x', () => true).size).toBe(0);
  });
});
