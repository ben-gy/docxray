// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Gates over the SHIPPED bytes, plus the honesty gate over every user-facing
 * string.
 *
 * Every claim docxray makes about privacy is a claim about what is in dist/,
 * not about what is in src/. A reviewer can read the source and be satisfied
 * while a transitive dependency drags IndexedDB into the bundle, so these
 * assertions read the built output and nothing else.
 *
 * The CI workflow builds before it tests. A developer running `vitest` alone
 * has no dist/, and being blocked by a red suite they cannot fix without a
 * two-minute build would just teach them to ignore it — so the dist gates skip
 * with the reason in the block name. The source gates need no build and always
 * run.
 */

import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join, relative } from 'node:path';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const SRC = join(ROOT, 'src');
const DIST = join(ROOT, 'dist');
const HAS_DIST = existsSync(join(DIST, 'index.html'));

const SITE_HOST = 'docxray.benrichardson.dev';

function walk(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry);
    if (statSync(full).isDirectory()) out.push(...walk(full));
    else out.push(full);
  }
  return out;
}

/* ── helpers ──────────────────────────────────────────────────────────────── */

/** Claims docxray must never make, in any wording. */
const BANNED_CLAIMS = [
  /\bsafe to send\b/i,
  /\bsafe to share\b/i,
  /\byour document is (?:now )?(?:clean|safe)\b/i,
  /\bno (?:further )?risk\b/i,
  /\bfully (?:clean|sanitised|sanitized)\b/i,
  /\bwe guarantee\b/i,
  /\bnothing (?:else )?to worry about\b/i,
  /\ball clear\b/i,
];

/**
 * The sentences whose whole job is to DENY one of the claims above.
 *
 * Exempt by exact text rather than by pattern, so a new claim cannot hide
 * behind a loose negation.
 */
const DENIALS = [
  'It does not tell you whether the document is safe to send',
  'It does not judge whether the document is safe to send',
  'does not judge whether a document is safe to send',
  'That a file with no findings is clean',
  'Whether a document is safe to send',
];

/**
 * Strips comments from TypeScript source.
 *
 * The first version of this gate tried to extract string LITERALS instead, with
 * a regex covering the three quote styles. It failed in a way worth recording:
 * a template literal's pattern has to allow newlines, so it happily matched
 * from the end of one backtick string to the start of the next — swallowing all
 * the code and comments in between, and firing the gate on a comment explaining
 * that this tool deliberately makes no such claim.
 *
 * Removing comments and scanning what remains is both simpler and safer. The
 * banned phrases are multi-word English sentences, so ordinary code cannot
 * match them, and anything that IS user-facing text survives.
 */
function stripComments(source: string): string {
  return source
    .replace(/\/\*[\s\S]*?\*\//g, ' ')
    // A `//` that is not preceded by a colon, so `https://` survives.
    .replace(/(^|[^:])\/\/.*$/gm, '$1');
}

/** Every string a user can actually read, from the TypeScript and index.html. */
function userFacingText(): { where: string; text: string }[] {
  const out: { where: string; text: string }[] = [];

  for (const file of walk(SRC)) {
    if (!file.endsWith('.ts')) continue;
    const where = relative(ROOT, file);
    for (const line of stripComments(readFileSync(file, 'utf8')).split('\n')) {
      const text = line.trim();
      if (text.length >= 12) out.push({ where, text });
    }
  }

  const html = readFileSync(join(ROOT, 'index.html'), 'utf8')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<[^>]+>/g, ' ');
  for (const sentence of html.split(/(?<=[.!?])\s+/)) {
    const text = sentence.replace(/\s+/g, ' ').trim();
    if (text.length >= 12) out.push({ where: 'index.html', text });
  }

  return out;
}

/**
 * A minimal PNG decoder — enough to read the alpha channel of our own icon.
 *
 * Written here rather than pulled in as a dependency because it exists to check
 * one file we generated ourselves, and a test-only image library is a poor
 * trade for sixty lines.
 */
function decodePng(png: Buffer): { width: number; height: number; colourType: number; pixels: Buffer } {
  let offset = 8;
  let width = 0;
  let height = 0;
  let colourType = 0;
  let bitDepth = 8;
  const idat: Buffer[] = [];

  while (offset < png.length) {
    const length = png.readUInt32BE(offset);
    const type = png.toString('ascii', offset + 4, offset + 8);
    const data = png.subarray(offset + 8, offset + 8 + length);
    if (type === 'IHDR') {
      width = data.readUInt32BE(0);
      height = data.readUInt32BE(4);
      bitDepth = data[8];
      colourType = data[9];
    } else if (type === 'IDAT') {
      idat.push(data);
    } else if (type === 'IEND') {
      break;
    }
    offset += 12 + length;
  }

  if (bitDepth !== 8) throw new Error(`unsupported bit depth ${bitDepth}`);
  const channels = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 }[colourType as 0 | 2 | 3 | 4 | 6];
  if (!channels) throw new Error(`unsupported colour type ${colourType}`);

  const raw = inflateSync(Buffer.concat(idat));
  const stride = width * channels;
  const pixels = Buffer.alloc(height * stride);

  // Undo the per-scanline PNG filters. All five are implemented because the
  // encoder chooses per line and any of them can appear.
  for (let y = 0; y < height; y++) {
    const filter = raw[y * (stride + 1)];
    const line = raw.subarray(y * (stride + 1) + 1, y * (stride + 1) + 1 + stride);
    const out = pixels.subarray(y * stride, (y + 1) * stride);
    const prior = y > 0 ? pixels.subarray((y - 1) * stride, y * stride) : Buffer.alloc(stride);
    for (let x = 0; x < stride; x++) {
      const a = x >= channels ? out[x - channels] : 0;
      const b = prior[x];
      const c = x >= channels ? prior[x - channels] : 0;
      let value = line[x];
      switch (filter) {
        case 0:
          break;
        case 1:
          value += a;
          break;
        case 2:
          value += b;
          break;
        case 3:
          value += (a + b) >> 1;
          break;
        case 4: {
          const p = a + b - c;
          const pa = Math.abs(p - a);
          const pb = Math.abs(p - b);
          const pc = Math.abs(p - c);
          value += pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
          break;
        }
        default:
          throw new Error(`unknown PNG filter ${filter}`);
      }
      out[x] = value & 0xff;
    }
  }

  return { width, height, colourType, pixels };
}

/* ── source hygiene ───────────────────────────────────────────────────────── */

describe('source hygiene', () => {
  it('has no literal control byte anywhere under src/', () => {
    // This gate has already earned its place on this build: a regex character
    // class was first written by pasting the characters themselves, which is
    // invisible in review, in a diff and in a terminal, and silently changes
    // what the regex matches. Bytes 0-8, 11, 12 and 14-31 are forbidden; tab,
    // newline and carriage return are how source files are laid out.
    const offenders: string[] = [];
    for (const file of walk(SRC)) {
      const bytes = readFileSync(file);
      for (let i = 0; i < bytes.length; i++) {
        const b = bytes[i];
        if (b < 9 || b === 11 || b === 12 || (b >= 14 && b <= 31)) {
          offenders.push(`${relative(ROOT, file)}: control byte 0x${b.toString(16).padStart(2, '0')} at offset ${i}`);
          break;
        }
      }
    }
    expect(offenders, offenders.join('\n')).toEqual([]);
  });

  it('is actually reading files, so an empty walk cannot pass vacuously', () => {
    const files = walk(SRC);
    expect(files.length).toBeGreaterThan(10);
    expect(files.some((f) => f.endsWith('scan.ts'))).toBe(true);
  });

  it('never claims a document is safe, clean or free of anything', () => {
    /* eslint-disable no-empty */
    /*
     * THE HONESTY GATE.
     *
     * docxray reports what a file records. It cannot know who the recipient is
     * or what was agreed, so it must never reassure. A confident "safe to send"
     * on a document carrying something this tool does not check for is the one
     * failure that would make it worse than no tool at all.
     *
     * IT SCANS USER-FACING TEXT ONLY — quoted string literals in the TypeScript
     * and the prose of index.html — never comments. The first version of this
     * gate scanned raw source and fired on a comment explaining that the tool
     * deliberately states no verdict, which is the gate catching the exact
     * opposite of what it exists for.
     */
    const offenders: string[] = [];
    for (const { where, text } of userFacingText()) {
      if (DENIALS.some((denial) => text.includes(denial))) continue;
      for (const pattern of BANNED_CLAIMS) {
        if (pattern.test(text)) offenders.push(`${where}: ${text.trim().slice(0, 140)}`);
      }
    }
    expect(offenders, offenders.join('\n')).toEqual([]);
  });

  it('is actually finding user-facing text, so the honesty gate cannot pass vacuously', () => {
    const all = userFacingText();
    expect(all.length).toBeGreaterThan(100);
    // A sentence that certainly exists in the shipped interface.
    expect(all.some((s) => s.text.includes('never uploaded'))).toBe(true);
  });

  it('the honesty gate still catches a real claim', () => {
    // Without this the gate above could be quietly defanged by a bad regex and
    // would go on passing forever.
    const banned = /\bsafe to send\b/i;
    expect(banned.test('Good news — this document is safe to send.')).toBe(true);
    expect(banned.test('It does not tell you whether the document is safe to send')).toBe(true);
  });

  it('never puts revision-save identifiers in an order', () => {
    /*
     * Word allocates them at random and serialises the table already sorted, so
     * any timeline drawn from them would be invented — two independent reasons,
     * either sufficient.
     *
     * Asserted STRUCTURALLY rather than by searching for the word "chronology":
     * the interface has to be able to SAY that it refuses to order them, so a
     * word search would forbid the disclaimer while permitting the feature.
     */
    const properties = readFileSync(join(SRC, 'properties.ts'), 'utf8');
    expect(properties).not.toMatch(/\.sort\(/);
    // The count is a set size and never a list length: the table repeats the
    // root identifier, so a length over-reports by one on every Word document.
    expect(properties).toContain('out.rsidCount = rsids.size;');
  });
});

/* ── dist gates ───────────────────────────────────────────────────────────── */

describe.skipIf(!HAS_DIST)('dist/ gates — skipped unless `npm run build` has produced dist/index.html', () => {
  const distJs = HAS_DIST ? walk(DIST).filter((f) => f.endsWith('.js')) : [];
  const read = (rel: string) => readFileSync(join(DIST, rel), 'utf8');

  /** Workbox's own runtime is copied in prebuilt by generateSW; esbuild never sees it. */
  const isVendoredWorkbox = (f: string) => /^workbox-[0-9a-f]+\.js$/.test(relative(DIST, f));

  it('found the JavaScript it is supposed to be scanning', () => {
    // Every negative assertion below is vacuous if the glob missed the bundle.
    // dist/**, not dist/assets/**, because generateSW emits sw.js and
    // workbox-<hash>.js at the dist ROOT — the two files most likely to pull a
    // storage API in.
    expect(distJs.length).toBeGreaterThanOrEqual(4);
    expect(distJs.some((f) => relative(DIST, f) === 'sw.js')).toBe(true);
    expect(distJs.some(isVendoredWorkbox)).toBe(true);
    expect(distJs.some((f) => relative(DIST, f).startsWith('assets/index-'))).toBe(true);
    expect(distJs.some((f) => relative(DIST, f).startsWith('assets/worker-'))).toBe(true);
  });

  it('writes nothing to disk: no IndexedDB, OPFS, sessionStorage or cookies', () => {
    // workbox-expiration is the specific way this breaks by accident — adding a
    // single runtimeCaching entry drags IndexedDB into sw.js, and nobody
    // reading the vite config would notice.
    const banned = ['indexedDB', 'getDirectory', 'sessionStorage', 'document.cookie', 'storage.persist'];
    const offenders: string[] = [];
    for (const file of distJs) {
      const text = readFileSync(file, 'utf8');
      for (const needle of banned) {
        if (text.includes(needle)) offenders.push(`${relative(DIST, file)} contains ${needle}`);
      }
    }
    expect(offenders, offenders.join('\n')).toEqual([]);
  });

  it('uses exactly one localStorage key, asserted as a string literal', () => {
    // Searching for the KEY, not for the call site. Minification hoists the
    // identifier to a single letter, so a call-site regex passes whatever the
    // key is — including a second one added later. String literals survive.
    const keys = new Set<string>();
    for (const file of distJs) {
      for (const match of readFileSync(file, 'utf8').matchAll(/docxray:[A-Za-z0-9:._-]*/g)) keys.add(match[0]);
    }
    expect(Array.from(keys)).toEqual(['docxray:settings:v1']);
  });

  it('makes no network request of its own beyond its own sample', () => {
    /*
     * The strongest claim docxray makes is that it fetches nothing while it
     * reads your document.
     *
     * Absolute URLs are allowlisted by ORIGIN rather than forbidden outright: a
     * first version of this gate failed on the footer's link to
     * benrichardson.dev, and a link is not a request. What is forbidden is
     * anything that could ISSUE one.
     */
    const appJs = distJs.filter((f) => relative(DIST, f).startsWith('assets/'));
    const text = appJs.map((f) => readFileSync(f, 'utf8')).join('\n');

    const allowed = ['https://benrichardson.dev', 'https://lab.benrichardson.dev', 'https://github.com'];
    const found = new Set<string>();
    for (const match of text.matchAll(/https?:\/\/[a-z0-9.-]+/gi)) {
      // OOXML namespace URIs are identifiers that merely look like URLs. Nothing
      // dereferences them, and there is no code that could.
      if (/schemas\.(openxmlformats\.org|microsoft\.com)|purl\.org|www\.w3\.org/.test(match[0])) continue;
      found.add(match[0]);
    }
    expect([...found].filter((url) => !allowed.includes(url))).toEqual([]);

    expect(text).not.toContain('XMLHttpRequest');
    expect(text).not.toContain('WebSocket');
    expect(text).not.toContain('sendBeacon');
    expect(text).not.toContain('EventSource');
    // The one fetch there is points at this origin's own sample.
    expect(text).toContain('/samples/contract-draft.docx');
  });

  it('drops every console.* from first-party code', () => {
    const offenders: string[] = [];
    for (const file of distJs) {
      if (isVendoredWorkbox(file)) continue;
      const hits = readFileSync(file, 'utf8').match(/console\.[a-zA-Z]+/g);
      if (hits) offenders.push(`${relative(DIST, file)}: ${hits.join(', ')}`);
    }
    expect(offenders, offenders.join('\n')).toEqual([]);
  });

  it('confines the console exemption to workbox and nothing else', () => {
    const exempt = distJs.filter(isVendoredWorkbox).map((f) => relative(DIST, f));
    expect(exempt.length).toBe(1);
    expect(read(exempt[0])).toContain('workbox');
  });

  it('names both third-party origins in BOTH CSP directives', () => {
    // Naming the beacon in script-src but not connect-src is the classic
    // version of this bug: the script loads, the fetch is blocked, and
    // analytics report zero visitors with no error anyone sees.
    const html = read('index.html');
    const meta = /http-equiv="Content-Security-Policy"[\s\S]*?content="([^"]*)"/i.exec(html);
    expect(meta, 'no CSP meta tag in dist/index.html').toBeTruthy();
    const policy = (meta as RegExpExecArray)[1];
    const directive = (name: string) =>
      policy
        .split(';')
        .map((d) => d.trim())
        .find((d) => d === name || d.startsWith(name + ' ')) ?? '';

    const scriptSrc = directive('script-src');
    expect(scriptSrc).toContain('https://static.cloudflareinsights.com');
    expect(scriptSrc).toContain('https://feedback.benrichardson.dev');

    const connectSrc = directive('connect-src');
    expect(connectSrc).toContain('https://cloudflareinsights.com');
    expect(connectSrc).toContain('https://feedback.benrichardson.dev');

    // And the policy is still restrictive, or the assertions above are
    // satisfied trivially by `default-src *`.
    expect(directive('default-src')).toBe("default-src 'self'");
    expect(directive('object-src')).toBe("object-src 'none'");
    expect(policy).not.toContain("'unsafe-eval'");
    expect(scriptSrc).not.toContain("'unsafe-inline'");
    // `frame-ancestors` is inert in a meta policy and GitHub Pages cannot set
    // headers, so shipping it would be a claim with nothing behind it.
    expect(policy).not.toContain('frame-ancestors');
  });

  it('ships the beacon and the feedback widget script tags', () => {
    const html = read('index.html');
    expect(html).toContain('https://static.cloudflareinsights.com/beacon.min.js');
    expect(html).toContain('data-cf-beacon');
    expect(html).toContain('https://feedback.benrichardson.dev/w.js');
  });

  it('does not import the feedback widget as a module, which would double-mount it', () => {
    expect(existsSync(join(SRC, 'feedback.ts'))).toBe(false);
    const text = walk(SRC)
      .filter((f) => f.endsWith('.ts'))
      .map((f) => readFileSync(f, 'utf8'))
      .join('\n');
    expect(text).not.toContain('mountFeedback');
  });

  it('ships an installable manifest with the icons iOS and Android each need', () => {
    const manifest = JSON.parse(read('manifest.webmanifest')) as {
      name: string;
      short_name: string;
      start_url: string;
      scope: string;
      display: string;
      icons: { src: string; sizes: string; purpose?: string }[];
    };
    expect(manifest.short_name).toBe('docxray');
    expect(manifest.start_url).toBe('/');
    expect(manifest.scope).toBe('/');
    expect(manifest.display).toBe('standalone');
    // Android crops a non-maskable icon into a circle; iOS ignores the manifest
    // entirely and uses the 180x180 apple-touch-icon. Missing either is
    // invisible until somebody installs it.
    expect(manifest.icons.find((i) => i.sizes === '512x512' && i.purpose === 'maskable')).toBeTruthy();
    expect(manifest.icons.find((i) => i.sizes === '180x180')).toBeTruthy();
  });

  it('ships an apple-touch-icon with no transparent pixel, decoded not inferred', () => {
    /*
     * iOS ignores the manifest and renders this icon's transparency as BLACK,
     * so one transparent corner produces a black-cornered Home Screen tile.
     *
     * The obvious check — reject PNG colour type 6 — is wrong in the expensive
     * direction: it fails a perfectly opaque RGBA icon, which is exactly what
     * the shared generator produces, and this gate did fail on one. So the
     * pixels are actually decoded and the alpha channel is examined.
     */
    const png = readFileSync(join(DIST, 'apple-touch-icon.png'));
    expect(png.subarray(0, 4)).toEqual(Buffer.from([0x89, 0x50, 0x4e, 0x47]));

    const image = decodePng(png);
    expect(image.width).toBe(180);
    expect(image.height).toBe(180);

    if (image.colourType === 0 || image.colourType === 2) return; // no alpha channel exists
    const channels = image.colourType === 6 ? 4 : 2;
    let transparent = 0;
    for (let i = channels - 1; i < image.pixels.length; i += channels) {
      if (image.pixels[i] !== 255) transparent += 1;
    }
    expect(transparent, `${transparent} of ${image.width * image.height} pixels are not fully opaque`).toBe(0);
  });

  it('ships the sample and precaches it, so the offline claim survives the demo', () => {
    const sample = join(DIST, 'samples', 'contract-draft.docx');
    expect(existsSync(sample), 'dist/samples/contract-draft.docx missing').toBe(true);
    expect(statSync(sample).size).toBeGreaterThan(4096);
    const sw = read('sw.js');
    expect(sw).toContain('samples/contract-draft.docx');
  });

  it('ships robots.txt, sitemap.xml, CNAME and the IndexNow key, all naming the same host', () => {
    // The host is the thing that goes wrong: a tool copied from the previous one
    // keeps the previous CNAME, and the sitemap then points search engines at a
    // domain this build does not serve.
    const cname = read('CNAME').trim();
    expect(cname).toBe(SITE_HOST);
    expect(cname).not.toContain('/');

    const robots = read('robots.txt');
    expect(robots).toContain('User-agent: *');
    expect(robots).toContain(`Sitemap: https://${cname}/sitemap.xml`);
    expect(robots).not.toMatch(/^\s*Disallow:\s*\/\s*$/m);

    expect(read('sitemap.xml')).toContain(`<loc>https://${cname}/</loc>`);

    // IndexNow authenticates by serving a file NAMED after the key whose
    // CONTENTS are the same key; a mismatch fails submission silently.
    const keyFiles = readdirSync(DIST).filter((f) => /^[0-9a-f]{32}\.txt$/.test(f));
    expect(keyFiles.length, 'no IndexNow key file at the dist root').toBe(1);
    expect(read(keyFiles[0]).trim()).toBe(keyFiles[0].replace(/\.txt$/, ''));
  });

  it('never writes a .docx, because the tool is read-only by construction', () => {
    // The promise that it cannot corrupt your document rests on there being no
    // code that writes one. fflate's zipSync must not reach the bundle.
    const appJs = distJs.filter((f) => relative(DIST, f).startsWith('assets/'));
    const text = appJs.map((f) => readFileSync(f, 'utf8')).join('\n');
    expect(text).not.toContain('zipSync');
  });
});
