// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

import { describe, expect, it } from 'vitest';
import { documentElement, parseXml } from '../src/xml';
import { readStyles } from '../src/styles';
import { readTheme } from '../src/theme';
import { halfPointsToPoints, scanHidden, type HiddenContext } from '../src/hidden';
import { contrastRatio, parseHex, resolveThemeColor } from '../src/theme';
import { documentXml, NS, para, run } from './fixtures/docx';

const el = (inner: string) => documentElement(parseXml(documentXml(inner)))!;

const stylesXml = (inner: string) =>
  `<?xml version="1.0"?><w:styles xmlns:w="${NS.w}">${inner}</w:styles>`;

function context(styles = '', theme?: string, settings?: string): HiddenContext {
  return {
    styles: readStyles(styles ? parseXml(stylesXml(styles)) : undefined),
    theme: readTheme(theme ? parseXml(theme) : undefined, settings ? parseXml(settings) : undefined),
    pageBackground: 'FFFFFF',
  };
}

describe('hidden text', () => {
  it('finds text with w:vanish set directly', () => {
    const found = scanHidden(el(para(`<w:r><w:rPr><w:vanish/></w:rPr><w:t>internal note</w:t></w:r>`)), 'p', context());
    expect(found).toHaveLength(1);
    expect(found[0].reason).toBe('vanish');
    expect(found[0].text).toBe('internal note');
  });

  it('does NOT report w:vanish w:val="false" — the LibreOffice form', () => {
    // LibreOffice's exporter emits `<w:vanish w:val="false"/>` explicitly. A
    // reader that tests for the element's presence reports a document full of
    // hidden text that has none, on every file that has been through it.
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:vanish w:val="false"/></w:rPr><w:t>perfectly visible</w:t></w:r>`)),
      'p',
      context(),
    );
    expect(found).toHaveLength(0);
  });

  it('treats "0" and "off" as not hidden, and a bare element as hidden', () => {
    for (const [value, hidden] of [
      ['', true],
      ['1', true],
      ['true', true],
      ['on', true],
      ['0', false],
      ['false', false],
      ['off', false],
    ] as [string, boolean][]) {
      const vanish = value === '' ? '<w:vanish/>' : `<w:vanish w:val="${value}"/>`;
      const found = scanHidden(el(para(`<w:r><w:rPr>${vanish}</w:rPr><w:t>x</w:t></w:r>`)), 'p', context());
      expect(found.length > 0, `w:val="${value}"`).toBe(hidden);
    }
  });

  it('finds text hidden by a STYLE, which is the common real case', () => {
    // Nobody ticks the Hidden box on a run. They apply a style, or paste text
    // that already carries one. Reading direct formatting alone finds nothing on
    // a document whose entire appendix is hidden.
    const styles = `<w:style w:styleId="HiddenNote"><w:rPr><w:vanish/></w:rPr></w:style>`;
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:rStyle w:val="HiddenNote"/></w:rPr><w:t>drafting note</w:t></w:r>`)),
      'p',
      context(styles),
    );
    expect(found).toHaveLength(1);
    expect(found[0].viaStyle).toBe('HiddenNote');
  });

  it('follows a basedOn chain to the style that sets vanish', () => {
    const styles =
      `<w:style w:styleId="Base"><w:rPr><w:vanish/></w:rPr></w:style>` +
      `<w:style w:styleId="Derived"><w:basedOn w:val="Base"/></w:style>`;
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:rStyle w:val="Derived"/></w:rPr><w:t>inherited</w:t></w:r>`)),
      'p',
      context(styles),
    );
    expect(found).toHaveLength(1);
  });

  it('lets a run turn its style’s vanish back OFF', () => {
    // The inversion that matters: `<w:vanish w:val="0"/>` on the run overrides
    // `<w:vanish/>` on the style, and it is exactly what Word writes when
    // somebody un-hides one word inside hidden text.
    const styles = `<w:style w:styleId="HiddenNote"><w:rPr><w:vanish/></w:rPr></w:style>`;
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:rStyle w:val="HiddenNote"/><w:vanish w:val="0"/></w:rPr><w:t>shown again</w:t></w:r>`)),
      'p',
      context(styles),
    );
    expect(found).toHaveLength(0);
  });

  it('does not survive a basedOn cycle', () => {
    const styles =
      `<w:style w:styleId="A"><w:basedOn w:val="B"/></w:style>` +
      `<w:style w:styleId="B"><w:basedOn w:val="A"/><w:rPr><w:vanish/></w:rPr></w:style>`;
    expect(() =>
      scanHidden(el(para(`<w:r><w:rPr><w:rStyle w:val="A"/></w:rPr><w:t>x</w:t></w:r>`)), 'p', context(styles)),
    ).not.toThrow();
  });

  it('reports a hidden table row', () => {
    const xml = `<w:tbl><w:tr><w:trPr><w:hidden/></w:trPr><w:tc>${para(run('row content'))}</w:tc></w:tr></w:tbl>`;
    const found = scanHidden(el(xml), 'p', context());
    expect(found[0].reason).toBe('hidden-row');
  });

  it('never reads formatting out of a w:rPrChange', () => {
    // A property-change element holds the PREVIOUS properties. Descending into
    // it reports text that USED to be hidden as hidden now.
    const xml = para(
      `<w:r><w:rPr><w:rPrChange w:id="1" w:author="A"><w:rPr><w:vanish/></w:rPr></w:rPrChange></w:rPr><w:t>visible now</w:t></w:r>`,
    );
    expect(scanHidden(el(xml), 'p', context())).toHaveLength(0);
  });
});

describe('unreadable text', () => {
  it('flags white on white by contrast ratio', () => {
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>invisible</w:t></w:r>`)),
      'p',
      context(),
    );
    expect(found).toHaveLength(1);
    expect(found[0].reason).toBe('low-contrast');
    expect(found[0].ratio).toBeCloseTo(1, 5);
  });

  it('does NOT flag white text on a black shaded cell', () => {
    // The false positive that would destroy trust in every other finding: this
    // text is perfectly legible. The background is `w:shd/@w:fill`, not
    // `@w:color` — reading colour instead gets this exactly backwards.
    const xml =
      `<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="000000"/></w:tcPr>` +
      `<w:p><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>white on black</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    expect(scanHidden(el(xml), 'p', context())).toHaveLength(0);
  });

  it('flags black text on a black highlight', () => {
    // `w:highlight` is a NAME, not a colour, and it is drawn over any shading.
    const xml = para(`<w:r><w:rPr><w:color w:val="000000"/><w:highlight w:val="black"/></w:rPr><w:t>gone</w:t></w:r>`);
    const found = scanHidden(el(xml), 'p', context());
    expect(found[0]?.reason).toBe('low-contrast');
  });

  it('does not guess a colour for w:val="auto"', () => {
    // "auto" means the renderer decides. Parsing it as a hex triple and
    // comparing would invent findings.
    expect(scanHidden(el(para(`<w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>x</w:t></w:r>`)), 'p', context())).toHaveLength(0);
    expect(parseHex('auto')).toBeUndefined();
  });

  it('leaves ordinary black-on-white text alone', () => {
    expect(scanHidden(el(para(run('normal text'))), 'p', context())).toHaveLength(0);
    expect(contrastRatio([0, 0, 0], [255, 255, 255])).toBeCloseTo(21, 5);
  });

  it('flags one-point text', () => {
    const found = scanHidden(el(para(`<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>tiny</w:t></w:r>`)), 'p', context());
    expect(found[0].reason).toBe('tiny');
    expect(found[0].points).toBeCloseTo(1, 5);
  });

  it('parses ST_HpsMeasure in BOTH of its legal forms', () => {
    // `w:val="2"` is 2 half-points = 1pt. `w:val="1pt"` is also 1pt.
    // `parseInt("1pt") / 2` gives 0.5pt — wrong by 2x, in the direction that
    // invents a finding.
    expect(halfPointsToPoints('2')).toBeCloseTo(1, 10);
    expect(halfPointsToPoints('1pt')).toBeCloseTo(1, 10);
    expect(halfPointsToPoints('24')).toBeCloseTo(12, 10);
    expect(halfPointsToPoints('0.5cm')).toBeCloseTo(14.17, 1);
    expect(halfPointsToPoints(undefined)).toBeUndefined();
  });
});

describe('theme colours', () => {
  const theme = `<?xml version="1.0"?><a:theme xmlns:a="${NS.a}"><a:themeElements><a:clrScheme>
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
    </a:clrScheme></a:themeElements></a:theme>`;
  const settings = `<?xml version="1.0"?><w:settings xmlns:w="${NS.w}"><w:clrSchemeMapping w:bg1="light1" w:t1="dark1"/></w:settings>`;

  it('resolves a sysClr through @lastClr and not @val', () => {
    // `@val` is a system-colour NAME. Reading it yields "windowText", which is
    // not a colour at all.
    const resolved = readTheme(parseXml(theme), parseXml(settings));
    expect(resolveThemeColor(resolved, 'text1')).toBe('000000');
    expect(resolveThemeColor(resolved, 'background1')).toBe('FFFFFF');
  });

  it('resolves an srgbClr slot', () => {
    const resolved = readTheme(parseXml(theme), parseXml(settings));
    expect(resolveThemeColor(resolved, 'accent1')).toBe('4F81BD');
  });

  it('returns undefined rather than guessing when there is no theme part', () => {
    const resolved = readTheme(undefined, undefined);
    expect(resolveThemeColor(resolved, 'text1')).toBeUndefined();
  });

  it('flags text whose theme colour resolves to the page colour', () => {
    const found = scanHidden(
      el(para(`<w:r><w:rPr><w:color w:themeColor="background1"/></w:rPr><w:t>themed invisible</w:t></w:r>`)),
      'p',
      { ...context(), theme: readTheme(parseXml(theme), parseXml(settings)) },
    );
    expect(found[0]?.reason).toBe('low-contrast');
  });
});
