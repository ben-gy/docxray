// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * The end-to-end pass: the real scanner over the real shipped sample.
 *
 * This is the only test that exercises the whole chain — ZIP, relationship
 * graph, every walker, and the finding builder — and it is also the test that
 * protects the demo. "Try a sample" is the only zero-friction way anybody
 * evaluates this tool, so a sample that quietly stops firing a finding is a
 * product failure, not just a fixture drift.
 *
 * Every number here is asserted EXACTLY rather than as "greater than zero". A
 * `toBeGreaterThan(0)` passes just as happily on a double-count, which is the
 * specific bug class this tool is most exposed to.
 */

import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { scanDocument } from '../src/scan';
import type { Finding, FindingKind } from '../src/types';

const SAMPLE = fileURLToPath(new URL('../public/samples/contract-draft.docx', import.meta.url));

describe.skipIf(!existsSync(SAMPLE))('the shipped sample', () => {
  const bytes = new Uint8Array(readFileSync(SAMPLE));
  const result = scanDocument('contract-draft.docx', bytes, () => {});
  const find = (kind: FindingKind): Finding => {
    const found = result.findings.find((f) => f.kind === kind);
    if (!found) throw new Error(`no finding of kind ${kind}`);
    return found;
  };

  it('reads the package without a warning', () => {
    expect(result.warnings).toEqual([]);
  });

  it('scans the body, both the header and footer, and the comments', () => {
    // A tracked change in a footer is exactly as disclosing as one in a
    // paragraph, and exactly as easy to miss.
    expect(result.scannedParts).toContain('word/document.xml');
    expect(result.scannedParts).toContain('word/header1.xml');
    expect(result.scannedParts).toContain('word/footer1.xml');
    expect(result.scannedParts).toContain('word/comments.xml');
  });

  it('finds the tracked changes, attributed to exactly three people', () => {
    const changes = find('tracked-changes');
    expect(changes.state).toBe('found');
    expect(changes.authors).toEqual(['Priya Raghavan', 'Marcus Delaney', 'Ines Okonkwo']);
    // 30, and the number is load-bearing. Counted independently out of the
    // built file, the parts contain 31 revision ELEMENTS — but one of those is
    // the `mc:Fallback` copy of the text box's insertion, which Word writes
    // twice and which must be reported once. 31 raw, 30 real: this assertion is
    // the double-count guard measured against the actual shipped bytes.
    expect(changes.items).toHaveLength(30);
  });

  it('recovers the text of the deleted liability cap', () => {
    // The single most important thing this tool does. If deleted text ever comes
    // back empty, the product is broken and every count still looks right.
    const deleted = find('tracked-changes').items.filter((i) => i.variant === 'delete');
    const cap = deleted.find((i) => (i.text ?? '').includes('total liability'));
    expect(cap).toBeDefined();
    expect(cap?.text).toContain('shall not exceed the fees paid in the preceding twelve months');
    expect(cap?.author).toBe('Ines Okonkwo');
  });

  it('counts the text box exactly once', () => {
    const inserted = find('tracked-changes').items.filter((i) => (i.text ?? '').includes('watermark added 21 July'));
    expect(inserted).toHaveLength(1);
  });

  it('finds the paragraph-mark and move revisions and names them', () => {
    const items = find('tracked-changes').items;
    expect(items.some((i) => i.detail?.includes('paragraph mark was deleted'))).toBe(true);
    expect(items.some((i) => i.variant === 'move-from')).toBe(true);
    expect(items.some((i) => i.variant === 'move-to')).toBe(true);
  });

  it('finds the formatting revisions, which carry a name and no text', () => {
    const formats = find('format-revisions');
    expect(formats.items).toHaveLength(2);
    expect(formats.items.every((i) => i.author === 'Ines Okonkwo')).toBe(true);
  });

  it('threads eleven comments into eight conversations and marks three resolved', () => {
    const comments = find('comments');
    expect(comments.state).toBe('found');
    expect(comments.items).toHaveLength(8);
    const replies = comments.items.reduce((n, i) => n + (i.replies?.length ?? 0), 0);
    expect(replies).toBe(3);
    expect(comments.items.filter((i) => i.variant === 'resolved')).toHaveLength(3);
  });

  it('surfaces the resolved comment that says not to restore the cap', () => {
    // "You resolved it, you did not delete it" — the point of the finding.
    const resolved = find('comments').items.filter((i) => i.variant === 'resolved');
    expect(resolved.some((i) => (i.text ?? '').includes('Do NOT restore it'))).toBe(true);
  });

  it('anchors a comment to the document text it was written about', () => {
    const anchored = find('comments').items.filter((i) => i.detail?.startsWith('on: '));
    expect(anchored.length).toBeGreaterThan(0);
  });

  it('finds hidden text in the body AND in the header', () => {
    const hidden = find('hidden-text');
    expect(hidden.state).toBe('found');
    const text = hidden.items.map((i) => i.text ?? '').join(' | ');
    expect(text).toContain('DRAFTING NOTE');
    expect(text).toContain('blended rate');
    // The header's hidden line names the precedent the document was built from.
    expect(text).toContain('Ridgeway');
    expect(hidden.parts).toContain('word/header1.xml');
  });

  it('attributes the drafting note to the style that hides it', () => {
    const note = find('hidden-text').items.find((i) => (i.text ?? '').includes('DRAFTING NOTE'));
    expect(note?.detail).toBe('hidden by the style "DraftingNote"');
  });

  it('finds the hidden table row', () => {
    const row = find('hidden-text').items.find((i) => (i.text ?? '').includes('Discount applied'));
    expect(row?.variant).toBe('hidden-row');
  });

  it('finds the white-on-white line and the one-point line', () => {
    const invisible = find('invisible-text');
    expect(invisible.state).toBe('found');
    const budget = invisible.items.find((i) => (i.text ?? '').includes('budget ceiling'));
    expect(budget?.variant).toBe('low-contrast');
    expect(budget?.detail).toContain('effectively invisible');
    const superseded = invisible.items.find((i) => (i.text ?? '').includes('Superseded reference'));
    expect(superseded?.variant).toBe('tiny');
  });

  it('finds all four cropped photographs, three DrawingML and one VML', () => {
    const crops = find('cropped-images');
    expect(crops.state).toBe('found');
    expect(crops.items).toHaveLength(4);
    expect(crops.items.filter((i) => i.variant === 'drawingml')).toHaveLength(3);
    expect(crops.items.filter((i) => i.variant === 'vml')).toHaveLength(1);
  });

  it('carries real, decodable image bytes for every crop', () => {
    // Without the bytes there is no reveal, only a claim that one is possible.
    for (const item of find('cropped-images').items) {
      expect(item.image, item.part).toBeDefined();
      expect(item.image?.bytes.byteLength ?? 0).toBeGreaterThan(1000);
      // PNG magic — the canvas has to be able to decode this.
      expect(Array.from(item.image?.bytes.subarray(0, 4) ?? [])).toEqual([0x89, 0x50, 0x4e, 0x47]);
    }
  });

  it('reads the DrawingML crop in thousandths and the VML crop as a fraction', () => {
    // The two mechanisms use DIFFERENT units. Both sample crops are 22-28% per
    // edge; reading one with the other's scale is off by four orders of
    // magnitude and would show as no crop at all.
    const drawing = find('cropped-images').items.find((i) => i.variant === 'drawingml');
    expect(drawing?.image?.left).toBeCloseTo(0.28, 5);
    const vml = find('cropped-images').items.find((i) => i.variant === 'vml');
    expect(vml?.image?.left).toBeCloseTo(0.22, 5);
  });

  it('finds the document-management properties that name the client and the matter', () => {
    const custom = find('custom-properties');
    expect(custom.state).toBe('found');
    const names = custom.items.map((i) => i.detail);
    expect(names).toContain('MatterNumber');
    expect(names).toContain('ClientName');
    expect(custom.items.find((i) => i.detail === 'ClientName')?.text).toBe('Harrowgate Borough Council');
  });

  it('finds the document variables naming the precedent it was built from', () => {
    const vars = find('document-variables');
    expect(vars.items.find((i) => i.detail === 'OriginatingPrecedent')?.text).toBe('Ridgeway Utilities MSA v4');
  });

  it('reports the author, the template path and the editing time', () => {
    const props = find('document-properties');
    const byName = (name: string) => props.items.find((i) => i.detail === name)?.text;
    expect(byName('Author')).toBe('Priya Raghavan');
    expect(byName('Last modified by')).toBe('Ines Okonkwo');
    expect(byName('Company')).toBe('Northwind Analytics Limited');
    expect(byName('Template')).toContain('nw-fs01');
    expect(byName('TotalTime')).toBe('1184');
  });

  it('reports the commenter directory with account identifiers', () => {
    const people = find('commenter-identities');
    expect(people.items).toHaveLength(3);
    expect(people.items.find((i) => i.author === 'Ines Okonkwo')?.text).toBe('ines.okonkwo.legal@example.com');
  });

  it('counts editing sessions and never claims an order for them', () => {
    const sessions = find('editing-sessions');
    expect(sessions.state).toBe('found');
    const count = sessions.items.find((i) => i.detail === 'Editing sessions recorded');
    // 21, not 22: `w:rsidRoot` is itself a member of the rsid table, as it was
    // in twelve of twelve real Word documents, so the distinct count is the
    // size of the set rather than the list length plus one.
    expect(Number(count?.text)).toBe(21);
    expect(sessions.items.find((i) => i.detail === 'Originating session ID')?.text).toBe('00A41F2C');
  });

  it('finds the file:// link and the attached template path', () => {
    const links = find('external-links');
    expect(links.state).toBe('found');
    const targets = links.items.map((i) => i.text ?? '');
    // Percent-decoded, or the finding is unreadable to the person reading it.
    expect(targets.some((t) => t.includes('20411-C Harrowgate'))).toBe(true);
    expect(targets.some((t) => t.includes('NW_Agreement_v3.dotm'))).toBe(true);
  });

  it('flags the hyperlink nobody references any more as an orphan', () => {
    const orphan = find('external-links').items.find((i) => (i.text ?? '').includes('ridgeway-msa-v4'));
    expect(orphan?.detail).toContain('no longer referenced');
  });

  it('reassembles the INCLUDETEXT field split across two runs', () => {
    const fields = find('field-paths');
    expect(fields.state).toBe('found');
    const include = fields.items.find((i) => (i.text ?? '').includes('INCLUDETEXT'));
    expect(include?.text).toContain('Services_Agreement_v9_MASTER.docx');
  });

  it('fires every finding kind the sample was built to demonstrate', () => {
    // The sample's whole job. If a finding stops firing, the demo silently
    // undersells the tool and nobody notices until a user does.
    const expected: FindingKind[] = [
      'tracked-changes',
      'format-revisions',
      'comments',
      'hidden-text',
      'invisible-text',
      'cropped-images',
      'document-properties',
      'commenter-identities',
      'custom-properties',
      'document-variables',
      'editing-sessions',
      'external-links',
      'field-paths',
    ];
    const fired = result.findings.filter((f) => f.items.length > 0).map((f) => f.kind);
    for (const kind of expected) expect(fired, `${kind} did not fire`).toContain(kind);
  });
});
