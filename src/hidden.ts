// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Text that is present in the document and not on the page.
 *
 * There are two entirely different mechanisms, and a tool that implements only
 * the first misses most of the real cases.
 *
 * 1. FORMATTED AS HIDDEN — `w:vanish`. The trap is that this is a toggle, and a
 *    toggle can be turned OFF: `<w:vanish w:val="false"/>` means NOT hidden.
 *    This is not a hypothetical — LibreOffice's exporter emits exactly that
 *    form, so any file that has been through LibreOffice will report a document
 *    full of hidden text to a reader that tests for the element's presence.
 *    The second trap is that `w:vanish` is usually set on a STYLE rather than
 *    on the run, so reading direct formatting alone finds nothing on a document
 *    whose entire appendix is hidden.
 *
 * 2. FORMATTED TO BE UNREADABLE — white on white, black on a black highlight,
 *    or sized to half a point. This is reported as a CONTRAST RATIO rather than
 *    as "white on white", because the ratio is checkable, it catches pale grey
 *    on white which a colour comparison misses, and — the case that matters
 *    most — it does not fire on white text that sits on a black shaded cell,
 *    which is perfectly visible and whose false report would destroy trust in
 *    every other finding.
 *
 * WHAT IT DELIBERATELY DOES NOT DESCEND INTO. `w:pPrChange`, `w:rPrChange` and
 * their siblings each contain a full copy of the PREVIOUS properties. A generic
 * "find every w:vanish" scan walks into them and reports historical formatting
 * as current — text that used to be hidden, reported as hidden now.
 */

import { NS, isOn, runText, walkContent, wVal } from './wordml';
import {
  effectiveRunFormat,
  paragraphStyleId,
  runStyleId,
  type RunFormat,
  type StyleTable,
} from './styles';
import { applyTintShade, contrastRatio, highlightColor, parseHex, resolveThemeColor, type Theme } from './theme';
import { attr, type XNode } from './xml';

export type HiddenReason = 'vanish' | 'spec-vanish' | 'web-hidden' | 'low-contrast' | 'tiny' | 'hidden-row';

export interface HiddenRun {
  reason: HiddenReason;
  text: string;
  part: string;
  /** For `vanish` set by a style rather than directly — the style's id. */
  viaStyle?: string;
  /** For `low-contrast` — the computed ratio and the two colours. */
  ratio?: number;
  color?: string;
  background?: string;
  /** For `tiny` — the size in points. */
  points?: number;
}

/** Every element that carries a previous-properties copy and must not be entered. */
const CHANGE_ELEMENTS = new Set([
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'tblPrExChange',
  'trPrChange',
  'tcPrChange',
  'tblGridChange',
  'numberingChange',
]);

function isChangeElement(node: XNode): boolean {
  return node.ns === NS.w && CHANGE_ELEMENTS.has(node.local);
}

/**
 * Parses `ST_HpsMeasure`, which is a union and not a number.
 *
 * `w:sz w:val="2"` is 2 half-points = 1pt. `w:sz w:val="1pt"` is also legal and
 * means 1pt. `parseInt("1pt") / 2` gives 0.5pt — wrong by a factor of two, in
 * the direction that invents a finding.
 */
export function halfPointsToPoints(value: string | undefined): number | undefined {
  if (value === undefined) return undefined;
  const text = value.trim();
  const measure = /^([0-9]+(?:\.[0-9]+)?)(mm|cm|in|pt|pc|pi)$/.exec(text);
  if (measure) {
    const n = Number.parseFloat(measure[1]);
    if (!Number.isFinite(n)) return undefined;
    switch (measure[2]) {
      case 'pt':
        return n;
      case 'in':
        return n * 72;
      case 'cm':
        return (n / 2.54) * 72;
      case 'mm':
        return (n / 25.4) * 72;
      case 'pc':
      case 'pi':
        return n * 12;
      default:
        return undefined;
    }
  }
  const n = Number.parseInt(text, 10);
  return Number.isFinite(n) ? n / 2 : undefined;
}

/** Text smaller than this is not being read by anybody. */
const TINY_POINTS = 2;
/** Below this ratio the text is effectively invisible. 1 is identical colours. */
const INVISIBLE_RATIO = 1.5;
/** Between the two, it is legible only if you already know it is there. */
const LOW_RATIO = 3;

export interface HiddenContext {
  styles: StyleTable;
  theme: Theme;
  /** `w:background/@w:color` from the document, resolved; defaults to white. */
  pageBackground: string;
}

export function scanHidden(root: XNode, part: string, context: HiddenContext): HiddenRun[] {
  const out: HiddenRun[] = [];

  const visitBlock = (node: XNode, inheritedShading: string | undefined, rowHidden: boolean): void => {
    walkContent(node, (child) => {
      if (isChangeElement(child)) return false;

      if (child.ns === NS.w && child.local === 'tr') {
        const trPr = child.children.find((c) => c.ns === NS.w && c.local === 'trPr');
        const hidden = trPr?.children.find((c) => c.ns === NS.w && c.local === 'hidden');
        visitBlock(child, inheritedShading, rowHidden || (hidden !== undefined && isOn(hidden)));
        return false;
      }

      if (child.ns === NS.w && child.local === 'tc') {
        const tcPr = child.children.find((c) => c.ns === NS.w && c.local === 'tcPr');
        visitBlock(child, shadingFill(tcPr, context) ?? inheritedShading, rowHidden);
        return false;
      }

      if (child.ns === NS.w && child.local === 'p') {
        const pPr = child.children.find((c) => c.ns === NS.w && c.local === 'pPr');
        const paraShading = shadingFill(pPr, context) ?? inheritedShading;
        const styleId = paragraphStyleId(child);
        visitParagraph(child, styleId, paraShading, rowHidden);
        return false;
      }

      return undefined;
    });
  };

  const visitParagraph = (
    paragraph: XNode,
    paragraphStyle: string | undefined,
    shading: string | undefined,
    rowHidden: boolean,
  ): void => {
    walkContent(paragraph, (child) => {
      if (isChangeElement(child)) return false;
      // A nested paragraph (inside a text box, a table in a comment) is a block
      // of its own and re-enters the block walker so it picks up its own style
      // and shading rather than inheriting this paragraph's.
      if (child.ns === NS.w && child.local === 'p') {
        visitBlock(child, shading, rowHidden);
        return false;
      }
      if (child.ns !== NS.w || child.local !== 'r') return undefined;

      const text = runText(child);
      if (text.trim() === '') return false;

      const rPr = child.children.find((c) => c.ns === NS.w && c.local === 'rPr');
      const rStyle = runStyleId(rPr);
      const format = effectiveRunFormat(context.styles, paragraphStyle, rStyle, rPr);

      if (rowHidden) {
        out.push({ reason: 'hidden-row', text, part });
        return false;
      }
      if (format.vanish === true) {
        // Naming the style is far more useful than "hidden": it tells the user
        // where to go, and it distinguishes a deliberate hidden-notes style
        // from one run somebody ticked a box on.
        const direct = readsVanishDirectly(rPr);
        out.push({ reason: 'vanish', text, part, viaStyle: direct ? undefined : (rStyle ?? paragraphStyle) });
        return false;
      }
      if (format.webHidden === true) {
        out.push({ reason: 'web-hidden', text, part });
        return false;
      }

      const points = format.sizeHalfPoints !== undefined ? format.sizeHalfPoints / 2 : undefined;
      const sizeNode = rPr?.children.find((c) => c.ns === NS.w && c.local === 'sz');
      const measured = sizeNode ? halfPointsToPoints(wVal(sizeNode)) : points;
      if (measured !== undefined && measured > 0 && measured < TINY_POINTS) {
        out.push({ reason: 'tiny', text, part, points: measured });
        return false;
      }

      const contrast = runContrast(format, rPr, shading ?? context.pageBackground, context);
      if (contrast && contrast.ratio < LOW_RATIO) {
        out.push({
          reason: 'low-contrast',
          text,
          part,
          ratio: contrast.ratio,
          color: contrast.color,
          background: contrast.background,
        });
      }
      return false;
    });
  };

  visitBlock(root, undefined, false);
  return out;
}

/** True when the run's OWN rPr sets vanish, as opposed to inheriting it. */
function readsVanishDirectly(rPr: XNode | undefined): boolean {
  const node = rPr?.children.find((c) => c.ns === NS.w && c.local === 'vanish');
  return node !== undefined && isOn(node);
}

/**
 * The background behind the text, from a `w:shd`.
 *
 * `@w:fill` and NOT `@w:color`: fill is the background, colour is the
 * foreground of the shading PATTERN. Reading colour makes white text on a black
 * cell look like white on white — a false positive on text that is perfectly
 * legible, which is the worst kind this tool can produce.
 */
function shadingFill(props: XNode | undefined, context: HiddenContext): string | undefined {
  const shd = props?.children.find((c) => c.ns === NS.w && c.local === 'shd');
  if (!shd) return undefined;
  const fill = attr(shd, NS.w, 'fill');
  if (fill && fill !== 'auto' && parseHex(fill)) return fill.toUpperCase();
  const themeFill = attr(shd, NS.w, 'themeFill');
  const resolved = resolveThemeColor(context.theme, themeFill);
  if (!resolved) return undefined;
  return applyTintShade(resolved, attr(shd, NS.w, 'themeFillTint'), attr(shd, NS.w, 'themeFillShade'));
}

function runContrast(
  format: RunFormat,
  rPr: XNode | undefined,
  background: string,
  context: HiddenContext,
): { ratio: number; color: string; background: string } | undefined {
  // `w:highlight` is drawn OVER any shading, so when it is present and not
  // `none` it is the effective background.
  const highlight = highlightColor(rPr?.children.find((c) => c.ns === NS.w && c.local === 'highlight'));
  const effectiveBackground = highlight ?? background;

  let colour: string | undefined;
  if (format.color && format.color !== 'auto') {
    colour = format.color.toUpperCase();
  } else if (format.themeColor) {
    const resolved = resolveThemeColor(context.theme, format.themeColor);
    const colorNode = rPr?.children.find((c) => c.ns === NS.w && c.local === 'color');
    colour = resolved
      ? applyTintShade(resolved, attr(colorNode ?? emptyNode(), NS.w, 'themeTint'), attr(colorNode ?? emptyNode(), NS.w, 'themeShade'))
      : undefined;
  }

  // `auto` and an unresolvable theme both mean "the renderer decides", which is
  // black on any ordinary page. Guessing a colour here would invent findings,
  // so the run is simply not assessed.
  if (!colour) return undefined;

  const foreground = parseHex(colour);
  const backgroundRgb = parseHex(effectiveBackground);
  if (!foreground || !backgroundRgb) return undefined;

  return { ratio: contrastRatio(foreground, backgroundRgb), color: colour, background: effectiveBackground };
}

function emptyNode(): XNode {
  return { ns: '', local: '', attrs: [], children: [], text: '' };
}

/** The page colour, which is white unless the document says otherwise. */
export function pageBackground(documentRoot: XNode | undefined, theme: Theme): string {
  const background = documentRoot?.children.find((c) => c.ns === NS.w && c.local === 'background');
  if (!background) return 'FFFFFF';
  const color = attr(background, NS.w, 'color');
  if (color && color !== 'auto' && parseHex(color)) return color.toUpperCase();
  const themeColor = attr(background, NS.w, 'themeColor');
  const resolved = resolveThemeColor(theme, themeColor);
  if (resolved) return applyTintShade(resolved, attr(background, NS.w, 'themeTint'), attr(background, NS.w, 'themeShade'));
  return 'FFFFFF';
}

export function contrastLabel(ratio: number): string {
  return ratio < INVISIBLE_RATIO ? 'effectively invisible' : 'very low contrast';
}
