// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Shared WordprocessingML vocabulary and traversal.
 *
 * Three things in here are load-bearing, and each of them is a bug that would
 * be invisible in testing against a single file made by a single version of
 * Word.
 *
 * 1. NAMESPACE URIS, NEVER PREFIXES. `w:ins` is what Word writes, but the
 *    prefix is declared by an `xmlns:` attribute and any producer may choose a
 *    different one. Everything here resolves by URI.
 *
 * 2. mc:AlternateContent CONTAINS THE SAME CONTENT TWICE. Word wraps a text box
 *    in an `mc:Choice` (the modern DrawingML shape) and an `mc:Fallback` (the
 *    legacy VML one), and both branches carry a full copy of the text. A
 *    recursive walker that does not know what the element is counts every run
 *    inside it twice, which silently doubles a headline number in exactly the
 *    documents most likely to be sensitive. `walkContent` takes the first
 *    `mc:Choice` and skips the rest.
 *
 * 3. A TOGGLE PROPERTY CAN BE TURNED OFF. `<w:vanish/>` means hidden, but
 *    `<w:vanish w:val="0"/>` means explicitly NOT hidden, and Word writes the
 *    second form constantly to override a style. Treating the element's
 *    presence as the answer reports a document full of hidden text that has
 *    none.
 */

import { attr, walk, type XNode } from './xml';

export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  v: 'urn:schemas-microsoft-com:vml',
  o: 'urn:schemas-microsoft-com:office:office',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  ep: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  customProps: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  vt: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
} as const;

/** `w:val` on a child element, the way almost every WordprocessingML property is written. */
export function wVal(node: XNode): string | undefined {
  return attr(node, NS.w, 'val');
}

/**
 * Reads an ST_OnOff toggle.
 *
 * Absent attribute means ON — `<w:b/>` is bold. `0`, `false` and `off` are the
 * three spellings of OFF that the schema permits, and Word writes `0` when a
 * direct format switches a style's property back off.
 */
export function isOn(node: XNode): boolean {
  const value = wVal(node);
  if (value === undefined) return true;
  return value !== '0' && value !== 'false' && value !== 'off';
}

/**
 * Depth-first walk that understands markup compatibility.
 *
 * `visit` returns `false` to stop descending into a node — used by every caller
 * that has consumed a subtree itself and must not have it counted again.
 */
export function walkContent(node: XNode, visit: (n: XNode) => boolean | void): void {
  for (const child of node.children) {
    if (child.ns === NS.mc && child.local === 'AlternateContent') {
      /*
       * Exactly one branch. Taking both is the double-count; taking Fallback
       * first would report the VML copy of a shape whose modern copy is the one
       * Word actually renders.
       *
       * THE FIRST `mc:Choice` IS TAKEN UNCONDITIONALLY, and that is a stated
       * simplification rather than the full algorithm. Markup Compatibility says
       * to take the first Choice whose `@Requires` PREFIXES all resolve to
       * namespaces the reader understands — but `Requires` holds prefixes, not
       * URIs, and this parser resolves prefixes at parse time and discards the
       * bindings, so they cannot be resolved here. The simplification is safe in
       * this specific tool for two reasons: docxray understands every namespace
       * Word and LibreOffice actually require (wps, wpg, wp14, w14, w15, v), and
       * both branches carry the same `w:txbxContent` in the `w` namespace — so
       * the correctness requirement is "exactly one", not "which one". Measured
       * on a real file, the two branches were byte-identical.
       */
      const choice =
        child.children.find((c) => c.ns === NS.mc && c.local === 'Choice') ??
        child.children.find((c) => c.ns === NS.mc && c.local === 'Fallback');
      if (choice) walkContent(choice, visit);
      continue;
    }
    if (visit(child) === false) continue;
    walkContent(child, visit);
  }
}

/** The text of one run: `w:t` for ordinary text, `w:delText` for deleted text. */
export function runText(run: XNode): string {
  let out = '';
  walkContent(run, (node) => {
    if (node.ns !== NS.w) return;
    // `w:delText` is the trap. A walker that collects only `w:t` finds nothing
    // inside a `w:del` and reports every deletion as an empty change — which
    // reads as "3 deletions, no content" on a document where the deleted text
    // is the entire point.
    //
    // BOTH are collected from every run, deliberately, rather than choosing one
    // by the enclosing revision element. Which of the two a `w:moveFrom` uses is
    // not settled by the schema — `EG_RunInnerContent` permits either inside any
    // run — and the sources disagree. Reading both makes the question moot;
    // choosing by context would make a move look one-sided if the guess is
    // backwards.
    if (node.local === 't' || node.local === 'delText') out += node.text;
    // A tab or a line break inside a run is content the reader needs to see the
    // shape of; a page break is not.
    else if (node.local === 'tab') out += '\t';
    else if (node.local === 'br') out += '\n';
  });
  return out;
}

/**
 * The text directly inside `node`, stopping at any nested revision element.
 *
 * Word nests revisions — an insertion that was later deleted is
 * `w:ins > w:del > w:r > w:delText` — and both elements are real, separately
 * attributed changes. Attributing the inner text to the outer element as well
 * would report the same words twice under two different authors.
 */
export function ownText(node: XNode, isBoundary: (n: XNode) => boolean): string {
  let out = '';
  const recurse = (current: XNode) => {
    walkContent(current, (child) => {
      if (isBoundary(child)) return false;
      if (child.ns === NS.w && child.local === 'r') {
        out += runText(child);
        return false;
      }
      return undefined;
    });
  };
  recurse(node);
  return out;
}

/** Collapses the runs of whitespace a document picks up, for display only. */
export function tidy(text: string): string {
  return text.replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
}

/** Truncates for display without cutting a surrogate pair in half. */
export function clip(text: string, max = 400): string {
  const chars = [...text];
  if (chars.length <= max) return text;
  return chars.slice(0, max).join('') + '…';
}

/**
 * The `w:rPr` of a run or the `w:rPr` inside a `w:pPr` (the paragraph mark's
 * own formatting, which is where a hidden empty paragraph carries its flag).
 */
export function runProps(node: XNode): XNode | undefined {
  return node.children.find((c) => c.ns === NS.w && c.local === 'rPr');
}

/** All `w:p` elements, markup-compatibility aware. */
export function paragraphs(root: XNode): XNode[] {
  const out: XNode[] = [];
  walkContent(root, (node) => {
    if (node.ns === NS.w && node.local === 'p') out.push(node);
    return undefined;
  });
  return out;
}

/** The `w14:paraId` that links a comment's paragraph to its commentsExtended record. */
export function paraId(paragraph: XNode): string | undefined {
  const value = attr(paragraph, NS.w14, 'paraId');
  // Case-insensitive comparison later: Word writes these as uppercase hex but
  // the schema does not require it, and a lowercase id from another producer
  // would silently fail to join.
  return value ? value.toUpperCase() : undefined;
}

/** Every distinct, non-empty author name in document order. */
export function distinctAuthors(values: (string | undefined)[]): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const value of values) {
    const name = (value ?? '').trim();
    if (!name || seen.has(name)) continue;
    seen.add(name);
    out.push(name);
  }
  return out;
}

/** A plain `walk` re-export, for the parts where markup compatibility cannot appear. */
export { walk };
