// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Enough of the WordprocessingML style system to answer one question honestly:
 * is this run hidden, or the same colour as the page?
 *
 * WHY THIS EXISTS AT ALL. The obvious implementation reads `w:vanish` off the
 * run's own `w:rPr` and stops. That misses the commonest way hidden text
 * actually occurs, which is not somebody ticking the Hidden box on a run — it
 * is text carrying a character style, or sitting in a paragraph style, that has
 * `w:vanish` in it. A tool that only reads direct formatting reports "no hidden
 * text" on a document whose entire appendix is hidden by a style.
 *
 * WHY IT IS NOT A FULL IMPLEMENTATION, AND SAYS SO. The real cascade also
 * involves numbering-level properties, table conditional formatting, themes and
 * document defaults interacting in ways that only Word's own layout engine
 * resolves exactly. docxray implements the four layers that decide this
 * particular question — document defaults, the paragraph's style chain, the
 * run's style chain, then direct run formatting — and the finding says which
 * layers it examined rather than claiming to have resolved the document the way
 * Word would.
 *
 * THE ONE INVERSION TO GET RIGHT: a later layer can turn a property OFF.
 * `<w:vanish w:val="0"/>` on a run overrides `<w:vanish/>` on its style, and it
 * is exactly what Word writes when somebody un-hides one word inside hidden
 * text. Every property below is therefore tri-state — set true, set false, or
 * not mentioned — and "not mentioned" must never collapse to false at an
 * intermediate layer.
 */

import { NS, isOn, wVal } from './wordml';
import { attr, type XNode } from './xml';

export interface RunFormat {
  /** Tri-state: undefined means this layer said nothing about it. */
  vanish?: boolean;
  webHidden?: boolean;
  /** `w:color w:val`, an RRGGBB string or `auto`. */
  color?: string;
  /** `w:color w:themeColor`, which resolves against the theme rather than to a hex. */
  themeColor?: string;
  /** Half-points, as `w:sz` is written. */
  sizeHalfPoints?: number;
}

interface Style {
  id: string;
  basedOn?: string;
  format: RunFormat;
}

export interface StyleTable {
  byId: Map<string, Style>;
  /** `w:docDefaults/w:rPrDefault/w:rPr`. */
  defaults: RunFormat;
  /** True when a styles part existed at all. */
  present: boolean;
}

/** Reads the run-level properties this tool cares about out of one `w:rPr`. */
export function readRunFormat(rPr: XNode | undefined): RunFormat {
  const out: RunFormat = {};
  if (!rPr) return out;
  for (const node of rPr.children) {
    if (node.ns !== NS.w) continue;
    switch (node.local) {
      case 'vanish':
        out.vanish = isOn(node);
        break;
      case 'webHidden':
        out.webHidden = isOn(node);
        break;
      case 'color': {
        const value = wVal(node);
        if (value !== undefined) out.color = value;
        const theme = attr(node, NS.w, 'themeColor');
        if (theme !== undefined) out.themeColor = theme;
        break;
      }
      case 'sz': {
        const value = Number(wVal(node));
        if (Number.isFinite(value)) out.sizeHalfPoints = value;
        break;
      }
      default:
        break;
    }
  }
  return out;
}

/** Later layers win, but only where they actually said something. */
export function mergeFormat(base: RunFormat, over: RunFormat): RunFormat {
  return {
    vanish: over.vanish ?? base.vanish,
    webHidden: over.webHidden ?? base.webHidden,
    color: over.color ?? base.color,
    themeColor: over.themeColor ?? base.themeColor,
    sizeHalfPoints: over.sizeHalfPoints ?? base.sizeHalfPoints,
  };
}

export function readStyles(stylesRoot: XNode | undefined): StyleTable {
  const byId = new Map<string, Style>();
  let defaults: RunFormat = {};
  if (!stylesRoot) return { byId, defaults, present: false };

  const documentElement = stylesRoot.children.find((c) => c.ns === NS.w && c.local === 'styles') ?? stylesRoot;

  for (const node of documentElement.children) {
    if (node.ns !== NS.w) continue;
    if (node.local === 'docDefaults') {
      const rPrDefault = node.children.find((c) => c.ns === NS.w && c.local === 'rPrDefault');
      defaults = readRunFormat(rPrDefault?.children.find((c) => c.ns === NS.w && c.local === 'rPr'));
      continue;
    }
    if (node.local !== 'style') continue;
    const id = attr(node, NS.w, 'styleId');
    if (!id) continue;
    const basedOn = node.children.find((c) => c.ns === NS.w && c.local === 'basedOn');
    byId.set(id, {
      id,
      basedOn: basedOn ? wVal(basedOn) : undefined,
      format: readRunFormat(node.children.find((c) => c.ns === NS.w && c.local === 'rPr')),
    });
  }

  return { byId, defaults, present: true };
}

/**
 * Resolves a style id through its `basedOn` chain, ancestors applied first.
 *
 * The visited set is not defensive programming: a `basedOn` cycle is legal to
 * write, appears in real files produced by converters, and would otherwise
 * spin forever inside a Worker with no way for the user to cancel it.
 */
export function resolveStyle(table: StyleTable, id: string | undefined): RunFormat {
  if (!id) return {};
  const chain: Style[] = [];
  const seen = new Set<string>();
  let current = table.byId.get(id);
  while (current && !seen.has(current.id)) {
    seen.add(current.id);
    chain.unshift(current);
    current = current.basedOn ? table.byId.get(current.basedOn) : undefined;
  }
  return chain.reduce<RunFormat>((acc, style) => mergeFormat(acc, style.format), {});
}

/**
 * The formatting actually in effect on one run.
 *
 * The layers, in the order Word applies them: document defaults, the
 * paragraph's style chain, the run's character-style chain, then the run's own
 * direct formatting.
 *
 * `w:pPr/w:rPr` is deliberately NOT one of them. That element is the formatting
 * of the PARAGRAPH MARK, not of the runs in the paragraph — using it here would
 * report every run in a paragraph whose mark is hidden as hidden text, which is
 * the ordinary state of a paragraph inside a hidden block and would flood the
 * finding with duplicates.
 */
export function effectiveRunFormat(
  table: StyleTable,
  paragraphStyleId: string | undefined,
  runStyleId: string | undefined,
  directRunProps: XNode | undefined,
): RunFormat {
  let format = table.defaults;
  format = mergeFormat(format, resolveStyle(table, paragraphStyleId));
  format = mergeFormat(format, resolveStyle(table, runStyleId));
  return mergeFormat(format, readRunFormat(directRunProps));
}

/** The `w:pStyle` of a paragraph, if it has one. */
export function paragraphStyleId(paragraph: XNode): string | undefined {
  const pPr = paragraph.children.find((c) => c.ns === NS.w && c.local === 'pPr');
  const pStyle = pPr?.children.find((c) => c.ns === NS.w && c.local === 'pStyle');
  return pStyle ? wVal(pStyle) : undefined;
}

/** The `w:rStyle` of a run, if it has one. */
export function runStyleId(rPr: XNode | undefined): string | undefined {
  const rStyle = rPr?.children.find((c) => c.ns === NS.w && c.local === 'rStyle');
  return rStyle ? wVal(rStyle) : undefined;
}
