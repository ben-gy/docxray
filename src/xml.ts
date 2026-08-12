// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * A first-party, namespace-aware XML reader.
 *
 * WHY NOT DOMParser. Two reasons, and the first one is decisive.
 *
 * 1. DOMParser is a Window API. It is not exposed in a dedicated worker's
 *    global scope, so a tool built on it has to parse the whole document tree
 *    on the main thread. `word/document.xml` for a real board pack is tens of
 *    megabytes; parsing that on the main thread is a frozen tab, and the
 *    freeze lands exactly when the progress bar should be moving.
 * 2. Prefixes are not names. Word writes `w:ins`, but the prefix is arbitrary —
 *    it is declared by an `xmlns:` attribute and a producer may use any string
 *    it likes. Matching on the literal string "w:ins" works on every file Word
 *    made and can silently return nothing on a file from another producer.
 *    Everything here is resolved by NAMESPACE URI, and the prefix is discarded
 *    the moment it has been resolved.
 *
 * A DOCTYPE is refused outright rather than ignored. OOXML parts must not carry
 * one, this reader implements no entity declarations at all, and refusing is
 * how a document that arrives with an external entity or a nested-entity bomb
 * gets a clear error instead of a surprise.
 */

/** An attribute, with its namespace resolved. Unprefixed attributes have `ns: ''`. */
export interface XAttr {
  ns: string;
  local: string;
  value: string;
}

export interface XNode {
  ns: string;
  local: string;
  attrs: XAttr[];
  children: XNode[];
  /** Character data directly inside this element, concatenated in document order. */
  text: string;
}

export class XmlError extends Error {}

const PREDEFINED: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};

/**
 * Expands the five predefined entities and numeric character references.
 *
 * Anything else is left EXACTLY as written. A bare `&foo;` in a part with no
 * DTD is malformed XML, and a forensic reader that guesses at it would be
 * inventing content; leaving the literal text means the user sees what is
 * actually in the file.
 */
export function decodeEntities(input: string): string {
  if (input.indexOf('&') === -1) return input;
  let out = '';
  let i = 0;
  for (;;) {
    const amp = input.indexOf('&', i);
    if (amp === -1) {
      out += input.slice(i);
      return out;
    }
    out += input.slice(i, amp);
    const semi = input.indexOf(';', amp + 1);
    // A reference longer than this is not a reference; treat the `&` as text.
    if (semi === -1 || semi - amp > 32) {
      out += '&';
      i = amp + 1;
      continue;
    }
    const body = input.slice(amp + 1, semi);
    let replacement: string | null = null;
    if (body.charCodeAt(0) === 35 /* # */) {
      const hex = body.charCodeAt(1) === 120 /* x */ || body.charCodeAt(1) === 88; /* X */
      const digits = hex ? body.slice(2) : body.slice(1);
      if (digits.length > 0 && (hex ? /^[0-9a-fA-F]+$/ : /^[0-9]+$/).test(digits)) {
        const code = parseInt(digits, hex ? 16 : 10);
        // Surrogate halves and out-of-range values are not characters. They
        // reach String.fromCodePoint as a throw, so they are screened here.
        if (code >= 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff)) {
          replacement = String.fromCodePoint(code);
        }
      }
    } else if (Object.prototype.hasOwnProperty.call(PREDEFINED, body)) {
      replacement = PREDEFINED[body];
    }
    if (replacement === null) {
      out += input.slice(amp, semi + 1);
    } else {
      out += replacement;
    }
    i = semi + 1;
  }
}

interface Frame {
  node: XNode;
  /** Prefix -> namespace URI declared ON THIS ELEMENT only. */
  declared: Map<string, string> | null;
}

const NAME_END = /[\s/>]/;

/**
 * Parses one XML part into a lightweight tree.
 *
 * The tree is deliberately not a DOM: no parent pointers, no live collections,
 * no `Element` wrapper objects. Every walker in this tool is a recursive
 * function over plain objects, which is what makes them unit-testable in Node
 * with no DOM implementation anywhere in the dependency list.
 */
export function parseXml(source: string): XNode {
  const root: XNode = { ns: '', local: '#document', attrs: [], children: [], text: '' };
  const stack: Frame[] = [{ node: root, declared: null }];
  // Prefix -> stack of URIs. `xml` is bound by the spec and never declared.
  const scopes = new Map<string, string[]>([['xml', ['http://www.w3.org/XML/1998/namespace']]]);
  let defaultNs: string[] = [''];

  const declare = (prefix: string, uri: string, frame: Frame) => {
    if (prefix === '') {
      defaultNs.push(uri);
    } else {
      let s = scopes.get(prefix);
      if (!s) {
        s = [];
        scopes.set(prefix, s);
      }
      s.push(uri);
    }
    if (!frame.declared) frame.declared = new Map();
    frame.declared.set(prefix, uri);
  };

  const lookup = (prefix: string): string => {
    if (prefix === '') return defaultNs[defaultNs.length - 1];
    const s = scopes.get(prefix);
    // An undeclared prefix is malformed. Rather than throw — plenty of real
    // files carry one in a stray attribute — the prefix is kept as a pseudo-URI
    // so it can never collide with a real namespace and can never match.
    return s && s.length ? s[s.length - 1] : `urn:undeclared-prefix:${prefix}`;
  };

  let i = 0;
  const n = source.length;

  while (i < n) {
    const lt = source.indexOf('<', i);
    if (lt === -1) {
      appendText(stack, source.slice(i));
      break;
    }
    if (lt > i) appendText(stack, source.slice(i, lt));

    const c1 = source.charCodeAt(lt + 1);

    if (c1 === 33 /* ! */) {
      if (source.startsWith('<!--', lt)) {
        const end = source.indexOf('-->', lt + 4);
        if (end === -1) throw new XmlError('unterminated comment');
        i = end + 3;
        continue;
      }
      if (source.startsWith('<![CDATA[', lt)) {
        const end = source.indexOf(']]>', lt + 9);
        if (end === -1) throw new XmlError('unterminated CDATA section');
        // CDATA is literal by definition — no entity expansion.
        stack[stack.length - 1].node.text += source.slice(lt + 9, end);
        i = end + 3;
        continue;
      }
      if (/^<!DOCTYPE/i.test(source.slice(lt, lt + 9))) {
        throw new XmlError(
          'this part declares a DOCTYPE. Office documents do not use one, and docxray does not implement entity declarations, so it is refused rather than partially parsed.',
        );
      }
      const end = source.indexOf('>', lt);
      if (end === -1) throw new XmlError('unterminated declaration');
      i = end + 1;
      continue;
    }

    if (c1 === 63 /* ? */) {
      const end = source.indexOf('?>', lt + 2);
      if (end === -1) throw new XmlError('unterminated processing instruction');
      i = end + 2;
      continue;
    }

    if (c1 === 47 /* / */) {
      const end = source.indexOf('>', lt + 2);
      if (end === -1) throw new XmlError('unterminated end tag');
      if (stack.length <= 1) throw new XmlError('end tag with no matching start tag');
      pop(stack, scopes, defaultNs);
      i = end + 1;
      continue;
    }

    // Start tag. Find the tag name, then walk the attributes.
    let j = lt + 1;
    while (j < n && !NAME_END.test(source[j])) j += 1;
    const rawName = source.slice(lt + 1, j);
    if (rawName === '') throw new XmlError('empty element name');

    const node: XNode = { ns: '', local: '', attrs: [], children: [], text: '' };
    const frame: Frame = { node, declared: null };
    // The element is pushed BEFORE its namespace declarations are read, because
    // `xmlns:` on the element itself is in scope for the element's own name.
    stack.push(frame);

    const pending: Array<{ raw: string; value: string }> = [];
    let selfClosing = false;

    for (;;) {
      while (j < n && /\s/.test(source[j])) j += 1;
      if (j >= n) throw new XmlError('unterminated start tag');
      const ch = source[j];
      if (ch === '>') {
        j += 1;
        break;
      }
      if (ch === '/') {
        selfClosing = true;
        j += 1;
        continue;
      }
      const nameStart = j;
      while (j < n && source[j] !== '=' && !/[\s/>]/.test(source[j])) j += 1;
      const attrName = source.slice(nameStart, j);
      while (j < n && /\s/.test(source[j])) j += 1;
      if (source[j] !== '=') {
        // A valueless attribute is HTML, not XML. Record it as empty and move
        // on rather than abandoning the whole part over it.
        pending.push({ raw: attrName, value: '' });
        continue;
      }
      j += 1;
      while (j < n && /\s/.test(source[j])) j += 1;
      const quote = source[j];
      if (quote !== '"' && quote !== "'") throw new XmlError(`unquoted attribute value on ${rawName}`);
      const valueEnd = source.indexOf(quote, j + 1);
      if (valueEnd === -1) throw new XmlError('unterminated attribute value');
      pending.push({ raw: attrName, value: decodeEntities(source.slice(j + 1, valueEnd)) });
      j = valueEnd + 1;
    }

    // Namespace declarations first, so the element name and the remaining
    // attributes resolve against a complete scope.
    for (const attr of pending) {
      if (attr.raw === 'xmlns') declare('', attr.value, frame);
      else if (attr.raw.startsWith('xmlns:')) declare(attr.raw.slice(6), attr.value, frame);
    }

    const colon = rawName.indexOf(':');
    node.local = colon === -1 ? rawName : rawName.slice(colon + 1);
    node.ns = lookup(colon === -1 ? '' : rawName.slice(0, colon));

    for (const attr of pending) {
      if (attr.raw === 'xmlns' || attr.raw.startsWith('xmlns:')) continue;
      const c = attr.raw.indexOf(':');
      // An UNPREFIXED attribute is in NO namespace — it does NOT inherit the
      // default. Getting this wrong makes every `w:val` lookup on an
      // unprefixed attribute miss.
      node.attrs.push(
        c === -1
          ? { ns: '', local: attr.raw, value: attr.value }
          : { ns: lookup(attr.raw.slice(0, c)), local: attr.raw.slice(c + 1), value: attr.value },
      );
    }

    stack[stack.length - 2].node.children.push(node);
    if (selfClosing) pop(stack, scopes, defaultNs);
    i = j;
  }

  if (stack.length !== 1) throw new XmlError('unterminated element');
  return root;
}

function appendText(stack: Frame[], raw: string): void {
  if (raw === '') return;
  stack[stack.length - 1].node.text += decodeEntities(raw);
}

function pop(stack: Frame[], scopes: Map<string, string[]>, defaultNs: string[]): void {
  const frame = stack.pop();
  if (!frame) throw new XmlError('unbalanced document');
  if (frame.declared) {
    for (const prefix of frame.declared.keys()) {
      if (prefix === '') defaultNs.pop();
      else scopes.get(prefix)?.pop();
    }
  }
}

/* ── Small helpers every walker uses ─────────────────────────────────────── */

export function attr(node: XNode, ns: string, local: string): string | undefined {
  for (const a of node.attrs) if (a.local === local && a.ns === ns) return a.value;
  return undefined;
}

/**
 * An attribute looked up by local name only, in any namespace or none.
 *
 * Needed for the genuinely inconsistent corners of OOXML: VML writes
 * `cropleft` with no namespace, relationship parts write `Id` and `Target` with
 * no namespace, and `mc:Ignorable` is prefixed. Using this where the namespace
 * IS known would be sloppy, so it is only called where the spec itself is.
 */
export function attrAnyNs(node: XNode, local: string): string | undefined {
  for (const a of node.attrs) if (a.local === local) return a.value;
  return undefined;
}

export function children(node: XNode, ns: string, local: string): XNode[] {
  return node.children.filter((c) => c.ns === ns && c.local === local);
}

export function child(node: XNode, ns: string, local: string): XNode | undefined {
  for (const c of node.children) if (c.ns === ns && c.local === local) return c;
  return undefined;
}

/** The single element child of the `#document` root. */
export function documentElement(root: XNode): XNode | undefined {
  return root.children[0];
}

/** Depth-first walk, parents before children. Return `false` to skip a subtree. */
export function walk(node: XNode, visit: (n: XNode) => boolean | void): void {
  for (const c of node.children) {
    if (visit(c) === false) continue;
    walk(c, visit);
  }
}
