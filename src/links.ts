// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Everything in the file that points somewhere else.
 *
 * Three classes, and the first is the one people are most surprised by.
 *
 * 1. EXTERNAL RELATIONSHIP TARGETS. A hyperlink to
 *    `file:///C:/Users/jsmith/Desktop/Project Falcon/draft v3.docx` leaks a
 *    username, a drive letter and a project code name, and the visible link
 *    text usually says something else entirely. An `image` relationship with
 *    `TargetMode="External"` is a picture loaded from the network when the
 *    document is opened — which reports back that it was opened, and from where.
 *
 * 2. EMBEDDED OBJECTS. A `package` relationship target is a WHOLE spreadsheet
 *    riding inside the document, with its own metadata and its own hidden rows.
 *    docxray reports it and its size; it does not open it, because opening it
 *    would mean becoming an .xlsx tool.
 *
 * 3. FIELD INSTRUCTIONS. `INCLUDETEXT`, `INCLUDEPICTURE`, `LINK`, `DDE`,
 *    `MERGEFIELD` and friends carry paths and data-source names in plain text.
 *    The trap is that the instruction is SPLIT ACROSS RUNS — Word breaks it
 *    wherever it likes — so it has to be reassembled between `fldCharType`
 *    "begin" and "separate" before anything can be matched against it.
 *
 * DOCXRAY NEVER FETCHES ANY OF THESE. Listing them is the product; requesting
 * one would tell a third party that this document exists and was inspected,
 * from this address, which is precisely what the tool is for avoiding.
 */

import { NS, walkContent } from './wordml';
import { attr, type XNode } from './xml';
import type { Relationship } from './opc';

export interface ExternalTarget {
  /** `hyperlink`, `image`, `oleObject`, `attachedTemplate`, ... */
  kind: string;
  target: string;
  /** Decoded for display; `file:///C:/Users/...%20...` is unreadable as written. */
  display: string;
  owner: string;
  /** True when nothing in the document references this relationship id. */
  orphan: boolean;
  /** The visible link text, where one was found. */
  linkText?: string;
  /** `w:hyperlink/@w:tooltip` — a string the reader only sees on hover. */
  tooltip?: string;
}

export interface EmbeddedObject {
  part: string;
  size: number;
  /** `Excel.Sheet.12`, `Package`, `AcroExch.Document`, ... */
  progId?: string;
  /** True for `w:objectLink`, i.e. a link to an external file rather than a copy. */
  linked: boolean;
}

export interface FieldInstruction {
  instruction: string;
  part: string;
  /** The cached result Word last rendered, which can disagree with the instruction. */
  cachedResult?: string;
  deleted: boolean;
}

const LOCAL_PATH = /(^file:)|(^\\\\)|(^[A-Za-z]:[\\/])/;

export function decodeTarget(target: string): string {
  try {
    return decodeURIComponent(target);
  } catch {
    return target;
  }
}

export function isLocalPath(target: string): boolean {
  return LOCAL_PATH.test(target.trim());
}

/** The last path segment of a relationship type URI, e.g. `hyperlink`. */
export function relKind(type: string): string {
  const cut = type.lastIndexOf('/');
  return cut === -1 ? type : type.slice(cut + 1);
}

/**
 * Every external target across every relationship part, with the ids that are
 * actually referenced by content subtracted out to find the orphans.
 *
 * An orphan hyperlink is a strong finding: the visible link was deleted from the
 * text and the URL was left behind in the relationship part, where nothing in
 * Word will ever show it again.
 */
export function externalTargets(
  rels: Map<string, Relationship>[],
  referencedIds: Set<string>,
  linkText: Map<string, { text: string; tooltip?: string }>,
): ExternalTarget[] {
  const out: ExternalTarget[] = [];
  for (const map of rels) {
    for (const rel of map.values()) {
      if (!rel.external) continue;
      const info = linkText.get(`${rel.owner}#${rel.id}`);
      out.push({
        kind: relKind(rel.type),
        target: rel.target,
        display: decodeTarget(rel.target),
        owner: rel.owner,
        orphan: !referencedIds.has(`${rel.owner}#${rel.id}`),
        linkText: info?.text,
        tooltip: info?.tooltip,
      });
    }
  }
  return out;
}

/**
 * Relationship ids referenced from a part's content, and hyperlink display text.
 *
 * Every `r:`-namespace attribute counts, not just `r:id` — a picture uses
 * `r:embed`, a linked picture `r:link`, a VML image `r:id`, an OLE object
 * `r:id`. Collecting only `r:id` would report most images as orphaned.
 */
export function collectReferences(
  root: XNode,
  part: string,
  referenced: Set<string>,
  linkText: Map<string, { text: string; tooltip?: string }>,
): void {
  walkContent(root, (node) => {
    for (const a of node.attrs) {
      if (a.ns === NS.r && a.value) referenced.add(`${part}#${a.value}`);
    }
    if (node.ns === NS.w && node.local === 'hyperlink') {
      const id = attr(node, NS.r, 'id');
      if (id) {
        let text = '';
        walkContent(node, (child) => {
          if (child.ns === NS.w && (child.local === 't' || child.local === 'delText')) text += child.text;
          return undefined;
        });
        linkText.set(`${part}#${id}`, { text: text.trim(), tooltip: attr(node, NS.w, 'tooltip') });
      }
    }
    return undefined;
  });
}

/** Embedded OLE objects and whole embedded packages. */
export function scanEmbedded(root: XNode, rels: Map<string, Relationship>, sizeOf: (part: string) => number): EmbeddedObject[] {
  const out: EmbeddedObject[] = [];
  walkContent(root, (node) => {
    if (node.ns !== NS.w || node.local !== 'object') return undefined;
    for (const child of node.children) {
      if (child.ns !== NS.w) continue;
      if (child.local !== 'objectEmbed' && child.local !== 'objectLink') continue;
      const id = attr(child, NS.r, 'id');
      const rel = id ? rels.get(id) : undefined;
      const part = rel?.part ?? rel?.target ?? '(unresolved)';
      out.push({
        part,
        size: rel?.part ? sizeOf(rel.part) : 0,
        progId: attr(child, NS.w, 'progId'),
        linked: child.local === 'objectLink',
      });
    }
    return false;
  });
  return out;
}

/**
 * Field instructions, reassembled.
 *
 * A simple field carries its whole instruction in one attribute. A complex
 * field is a run of `w:fldChar` markers with the instruction spread across any
 * number of `w:instrText` runs in between, and Word splits them at arbitrary
 * points — often mid-word, and often mid-path. Matching per-run finds
 * `INCLUDET` and `EXT "\\server\...` as two unrelated fragments.
 *
 * `w:delInstrText` is the deleted form, and is where a deleted
 * `HYPERLINK "file://..."` hides — a path that is no longer anywhere in the
 * visible document.
 */
export function scanFields(root: XNode, part: string): FieldInstruction[] {
  const out: FieldInstruction[] = [];

  let depth = 0;
  let buffer = '';
  let deleted = false;
  let inResult = false;
  let result = '';

  const flush = () => {
    const instruction = buffer.trim();
    if (instruction) out.push({ instruction, part, cachedResult: result.trim() || undefined, deleted });
    buffer = '';
    result = '';
    deleted = false;
    inResult = false;
  };

  walkContent(root, (node) => {
    if (node.ns !== NS.w) return undefined;

    if (node.local === 'fldSimple') {
      const instruction = attr(node, NS.w, 'instr');
      if (instruction && instruction.trim()) {
        let cached = '';
        walkContent(node, (child) => {
          if (child.ns === NS.w && (child.local === 't' || child.local === 'delText')) cached += child.text;
          return undefined;
        });
        out.push({ instruction: instruction.trim(), part, cachedResult: cached.trim() || undefined, deleted: false });
      }
      return false;
    }

    if (node.local === 'fldChar') {
      const type = attr(node, NS.w, 'fldCharType');
      if (type === 'begin') {
        // A nested field inside another field's instruction is legal. Only the
        // outermost is flushed, so an inner IF or MERGEFIELD stays part of the
        // instruction it belongs to rather than becoming a phantom field.
        if (depth === 0) {
          buffer = '';
          result = '';
          deleted = false;
        }
        depth += 1;
        inResult = false;
      } else if (type === 'separate') {
        if (depth === 1) inResult = true;
      } else if (type === 'end') {
        depth = Math.max(0, depth - 1);
        if (depth === 0) flush();
      }
      return false;
    }

    if (depth > 0) {
      if (node.local === 'instrText') buffer += node.text;
      else if (node.local === 'delInstrText') {
        buffer += node.text;
        deleted = true;
      } else if (inResult && (node.local === 't' || node.local === 'delText')) {
        result += node.text;
      }
    }

    return undefined;
  });

  // A field left open by a truncated or hand-edited document still holds an
  // instruction worth reporting.
  if (depth > 0) flush();

  return out;
}

/** Field instructions that carry a path, a data source or an identity. */
const REVEALING_FIELDS =
  /^(INCLUDETEXT|INCLUDEPICTURE|LINK|DDE|DDEAUTO|DATABASE|MERGEFIELD|FILENAME|AUTHOR|USERNAME|USERADDRESS|USERINITIALS|DOCPROPERTY|SUBJECT|PRINT|EMBED)\b/i;

export function isRevealingField(instruction: string): boolean {
  if (REVEALING_FIELDS.test(instruction.trim())) return true;
  // A HYPERLINK field is only interesting when it points at a local path; a
  // plain web link in a field is the same thing as a plain web link.
  const hyperlink = /^HYPERLINK\s+"?([^"]+)"?/i.exec(instruction.trim());
  return hyperlink ? isLocalPath(hyperlink[1]) : false;
}
