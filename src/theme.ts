// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Theme colours, and the two-hop indirection everybody gets wrong on the first
 * hop.
 *
 * `w:color w:themeColor="text1"` does NOT mean "the theme's text1". There is no
 * `text1` in a DrawingML theme. WordprocessingML's token is mapped through
 * `w:clrSchemeMapping` in `word/settings.xml` onto a DrawingML slot, and only
 * then looked up in `word/theme/theme1.xml`:
 *
 *     themeColor="text1"  ->  clrSchemeMapping/@w:t1   ->  "dark1"  ->  a:dk1
 *     themeColor="background1" -> clrSchemeMapping/@w:bg1 -> "light1" -> a:lt1
 *
 * The element names in the theme differ from the token names again — `dark1` is
 * `a:dk1`, `hyperlink` is `a:hlink`, `followedHyperlink` is `a:folHlink` — and
 * `dark1`/`light1`/`dark2`/`light2` bypass the mapping entirely.
 *
 * AND A THEME SLOT IS NOT ALWAYS A HEX VALUE. It is either `<a:srgbClr
 * val="4F81BD"/>` or `<a:sysClr val="windowText" lastClr="000000"/>`. For the
 * system-colour form the colour is `@lastClr`; `@val` is the NAME of a system
 * colour. Reading `@val` there yields "windowText", which parses as nothing.
 *
 * When any of this is missing — no theme part, no mapping, an unknown token —
 * the answer is `undefined`, never a guessed colour. A contrast finding built
 * on a guessed colour is a confident accusation about a document somebody is
 * about to send.
 */

import { NS, wVal } from './wordml';
import { attr, documentElement, type XNode } from './xml';

export interface Theme {
  /** DrawingML slot name (`dk1`, `lt1`, `accent1`, ...) -> RRGGBB. */
  slots: Map<string, string>;
  /** WordprocessingML token -> DrawingML slot name. */
  mapping: Map<string, string>;
  present: boolean;
}

/** The identity mapping ECMA specifies when `w:clrSchemeMapping` is absent. */
const DEFAULT_MAPPING: [string, string][] = [
  ['text1', 'dark1'],
  ['background1', 'light1'],
  ['text2', 'dark2'],
  ['background2', 'light2'],
  ['dark1', 'dark1'],
  ['light1', 'light1'],
  ['dark2', 'dark2'],
  ['light2', 'light2'],
  ['accent1', 'accent1'],
  ['accent2', 'accent2'],
  ['accent3', 'accent3'],
  ['accent4', 'accent4'],
  ['accent5', 'accent5'],
  ['accent6', 'accent6'],
  ['hyperlink', 'hyperlink'],
  ['followedHyperlink', 'followedHyperlink'],
];

/** `w:clrSchemeMapping` attribute name -> the WordprocessingML token it maps. */
const MAPPING_ATTRS: [string, string][] = [
  ['t1', 'text1'],
  ['bg1', 'background1'],
  ['t2', 'text2'],
  ['bg2', 'background2'],
  ['accent1', 'accent1'],
  ['accent2', 'accent2'],
  ['accent3', 'accent3'],
  ['accent4', 'accent4'],
  ['accent5', 'accent5'],
  ['accent6', 'accent6'],
  ['hyperlink', 'hyperlink'],
  ['followedHyperlink', 'followedHyperlink'],
];

/** DrawingML slot name -> the element that holds it in `a:clrScheme`. */
const SLOT_ELEMENTS: [string, string][] = [
  ['dark1', 'dk1'],
  ['light1', 'lt1'],
  ['dark2', 'dk2'],
  ['light2', 'lt2'],
  ['accent1', 'accent1'],
  ['accent2', 'accent2'],
  ['accent3', 'accent3'],
  ['accent4', 'accent4'],
  ['accent5', 'accent5'],
  ['accent6', 'accent6'],
  ['hyperlink', 'hlink'],
  ['followedHyperlink', 'folHlink'],
];

export function readTheme(themeRoot: XNode | undefined, settingsRoot: XNode | undefined): Theme {
  const slots = new Map<string, string>();
  const mapping = new Map<string, string>(DEFAULT_MAPPING);

  const settings = documentElement(settingsRoot ?? empty());
  const clrSchemeMapping = settings?.children.find((c) => c.ns === NS.w && c.local === 'clrSchemeMapping');
  if (clrSchemeMapping) {
    for (const [attrName, token] of MAPPING_ATTRS) {
      const slot = attr(clrSchemeMapping, NS.w, attrName);
      if (slot) mapping.set(token, slot);
    }
  }

  const theme = documentElement(themeRoot ?? empty());
  const elements = theme?.children.find((c) => c.ns === NS.a && c.local === 'themeElements');
  const scheme = elements?.children.find((c) => c.ns === NS.a && c.local === 'clrScheme');
  if (scheme) {
    for (const [slot, element] of SLOT_ELEMENTS) {
      const node = scheme.children.find((c) => c.ns === NS.a && c.local === element);
      if (!node) continue;
      const srgb = node.children.find((c) => c.ns === NS.a && c.local === 'srgbClr');
      if (srgb) {
        const value = attr(srgb, '', 'val');
        if (value) slots.set(slot, value.toUpperCase());
        continue;
      }
      const sys = node.children.find((c) => c.ns === NS.a && c.local === 'sysClr');
      if (sys) {
        // `@val` here is a system-colour NAME, not a colour. `@lastClr` is the
        // resolved value the producer saw, and is the only usable one.
        const last = attr(sys, '', 'lastClr');
        if (last) slots.set(slot, last.toUpperCase());
      }
    }
  }

  return { slots, mapping, present: scheme !== undefined };
}

function empty(): XNode {
  return { ns: '', local: '#document', attrs: [], children: [], text: '' };
}

/** Resolves a WordprocessingML theme token to RRGGBB, or undefined if it cannot. */
export function resolveThemeColor(theme: Theme, token: string | undefined): string | undefined {
  if (!token || token === 'none') return undefined;
  const slot = theme.mapping.get(token);
  if (!slot) return undefined;
  return theme.slots.get(slot);
}

/**
 * Applies `w:themeTint` / `w:themeShade`.
 *
 * The value is one hex byte read as a fraction. Tint lightens toward white and
 * shade darkens toward black; this is the HSL-luminance form that docx4j, POI
 * and LibreOffice all implement. The exact curve is not confirmed against the
 * normative text, and it does not need to be: docxray uses the result only to
 * ask "is this close to the background", where direction and magnitude decide
 * the answer and a few points of lightness do not.
 */
export function applyTintShade(hex: string, tint: string | undefined, shade: string | undefined): string {
  const rgb = parseHex(hex);
  if (!rgb) return hex;
  const factorOf = (value: string | undefined) => {
    if (!value) return undefined;
    const n = Number.parseInt(value, 16);
    return Number.isFinite(n) ? n / 255 : undefined;
  };
  const tintFactor = factorOf(tint);
  const shadeFactor = factorOf(shade);
  if (tintFactor === undefined && shadeFactor === undefined) return hex;

  const map = (channel: number) => {
    let value = channel / 255;
    if (tintFactor !== undefined) value = value * tintFactor + (1 - tintFactor);
    if (shadeFactor !== undefined) value = value * shadeFactor;
    return Math.round(Math.min(1, Math.max(0, value)) * 255);
  };
  return toHex(map(rgb[0]), map(rgb[1]), map(rgb[2]));
}

export function parseHex(value: string | undefined): [number, number, number] | undefined {
  if (!value) return undefined;
  const text = value.trim().replace(/^#/, '');
  // `auto` is a real, legal value meaning "let the renderer decide". It is not
  // a colour and must never be parsed as one — parseInt would return NaN, and
  // a careless comparison then makes it equal to nothing or, worse, to white.
  if (!/^[0-9a-fA-F]{6}$/.test(text)) return undefined;
  return [
    Number.parseInt(text.slice(0, 2), 16),
    Number.parseInt(text.slice(2, 4), 16),
    Number.parseInt(text.slice(4, 6), 16),
  ];
}

function toHex(r: number, g: number, b: number): string {
  const pad = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `${pad(r)}${pad(g)}${pad(b)}`;
}

/** WCAG relative luminance. */
export function relativeLuminance(rgb: [number, number, number]): number {
  const channel = (value: number) => {
    const v = value / 255;
    return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * channel(rgb[0]) + 0.7152 * channel(rgb[1]) + 0.0722 * channel(rgb[2]);
}

/**
 * WCAG contrast ratio, 1 (identical) to 21 (black on white).
 *
 * A ratio is reported instead of the words "white on white" because a ratio is
 * checkable and covers the cases that matter — pale grey on white, black on a
 * black highlight — that a literal colour comparison misses entirely.
 */
export function contrastRatio(a: [number, number, number], b: [number, number, number]): number {
  const la = relativeLuminance(a);
  const lb = relativeLuminance(b);
  const lighter = Math.max(la, lb);
  const darker = Math.min(la, lb);
  return (lighter + 0.05) / (darker + 0.05);
}

/**
 * The seventeen `w:highlight` names, which are an enumeration and not colours.
 *
 * `w:highlight w:val="black"` under black text is invisible, and reading the
 * value as a hex string finds nothing at all.
 */
export const HIGHLIGHT_COLORS: Record<string, string> = {
  black: '000000',
  blue: '0000FF',
  cyan: '00FFFF',
  green: '008000',
  magenta: 'FF00FF',
  red: 'FF0000',
  yellow: 'FFFF00',
  white: 'FFFFFF',
  darkBlue: '000080',
  darkCyan: '008080',
  darkGreen: '006400',
  darkMagenta: '800080',
  darkRed: '800000',
  darkYellow: '808000',
  darkGray: '808080',
  lightGray: 'C0C0C0',
};

/** `w:highlight w:val` -> RRGGBB, or undefined for `none` and unknown names. */
export function highlightColor(node: XNode | undefined): string | undefined {
  if (!node) return undefined;
  const value = wVal(node);
  if (!value || value === 'none') return undefined;
  return HIGHLIGHT_COLORS[value];
}
