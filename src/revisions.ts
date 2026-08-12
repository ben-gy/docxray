// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Tracked changes.
 *
 * Four things make this harder than "find every w:ins".
 *
 * 1. DELETED TEXT IS `w:delText`, NOT `w:t`. Handled in wordml.runText, but it
 *    is worth naming here because the failure is silent and total: a reader
 *    that only knows `w:t` reports the right NUMBER of deletions with none of
 *    the content, and the content is the entire reason anyone opens this tool.
 *
 * 2. REVISIONS NEST. An insertion later deleted by a second reviewer is
 *    `w:ins > w:del > w:r > w:delText`, and both elements are genuine, separately
 *    attributed changes. The outer one must not also claim the inner one's
 *    text, or the same sentence is reported twice under two names.
 *
 * 3. THE SAME ELEMENTS MEAN DIFFERENT THINGS IN DIFFERENT PLACES. A `w:del`
 *    inside `w:rPr` is not deleted text — it records that a PARAGRAPH MARK was
 *    deleted, i.e. two paragraphs were joined. Inside `w:trPr` it means a table
 *    row was deleted. Both are real tracked changes with an author, and both
 *    have no text at all; reporting them as empty deletions makes the list look
 *    broken. The context is carried down the recursion so each can be named.
 *
 * 4. FORMATTING REVISIONS ARE A SEPARATE CATEGORY, not a lesser one. A
 *    `w:rPrChange` discloses a reviewer's name just as completely as an
 *    insertion does, but it has no content, so mixing it into the same list as
 *    text changes produces a list of blanks. They are counted and attributed
 *    separately.
 */

import { NS, distinctAuthors, ownText, walkContent } from './wordml';
import { attr, type XNode } from './xml';

export type RevisionKind = 'insert' | 'delete' | 'move-from' | 'move-to';

/** What the revision element was attached to, when it was not attached to text. */
export type RevisionScope = 'text' | 'paragraph-mark' | 'table-row' | 'table-cell';

export interface Revision {
  kind: RevisionKind;
  scope: RevisionScope;
  author?: string;
  date?: string;
  text: string;
  part: string;
}

export interface FormatRevision {
  /** A human name for the element, e.g. "character formatting". */
  what: string;
  author?: string;
  date?: string;
  part: string;
}

const CONTENT_REVISIONS: Record<string, RevisionKind> = {
  ins: 'insert',
  del: 'delete',
  moveFrom: 'move-from',
  moveTo: 'move-to',
};

/**
 * The property-change elements, with the wording shown to the user.
 *
 * `numberingChange` is deprecated and Word no longer writes it, but files made
 * by older versions are exactly the files that have been around long enough to
 * accumulate changes, so it is read.
 */
const FORMAT_REVISIONS: Record<string, string> = {
  rPrChange: 'character formatting',
  pPrChange: 'paragraph formatting',
  sectPrChange: 'section layout',
  tblPrChange: 'table properties',
  tblGridChange: 'table column widths',
  trPrChange: 'table row properties',
  tcPrChange: 'table cell properties',
  tblPrExChange: 'table property exceptions',
  numberingChange: 'list numbering',
  cellIns: 'an inserted table cell',
  cellDel: 'a deleted table cell',
  cellMerge: 'a merged table cell',
};

function isRevisionElement(node: XNode): boolean {
  return node.ns === NS.w && CONTENT_REVISIONS[node.local] !== undefined;
}

/**
 * Where a revision element sits decides what it means.
 *
 * `w:rPr` is used both for a run's formatting and, inside `w:pPr`, for the
 * paragraph mark's — and it is the second one that carries a paragraph-mark
 * revision. Either way the enclosing element is `rPr`, so one test covers both.
 */
function scopeFor(parentLocal: string | null): RevisionScope {
  if (parentLocal === 'rPr') return 'paragraph-mark';
  if (parentLocal === 'trPr') return 'table-row';
  if (parentLocal === 'tcPr') return 'table-cell';
  return 'text';
}

export interface RevisionScan {
  revisions: Revision[];
  formats: FormatRevision[];
}

export function scanRevisions(root: XNode, part: string): RevisionScan {
  const revisions: Revision[] = [];
  const formats: FormatRevision[] = [];

  const visit = (node: XNode, parentLocal: string | null): void => {
    walkContent(node, (child) => {
      if (child.ns !== NS.w) {
        visit(child, child.local);
        return false;
      }

      const kind = CONTENT_REVISIONS[child.local];
      if (kind) {
        const scope = scopeFor(parentLocal);
        revisions.push({
          kind,
          scope,
          author: attr(child, NS.w, 'author'),
          date: attr(child, NS.w, 'date'),
          // Stops at any nested revision, so an insertion that was later
          // deleted contributes its text to the deletion and not to both.
          text: scope === 'text' ? ownText(child, isRevisionElement) : '',
          part,
        });
        // Still descend, because the nested revisions inside are real changes
        // in their own right.
        visit(child, child.local);
        return false;
      }

      const what = FORMAT_REVISIONS[child.local];
      if (what) {
        formats.push({
          what,
          author: attr(child, NS.w, 'author'),
          date: attr(child, NS.w, 'date'),
          part,
        });
        // A property-change element contains the PREVIOUS properties, which are
        // formatting rather than content. Descending into it would read a
        // style's own `w:ins` and report a change that never happened.
        return false;
      }

      visit(child, child.local);
      return false;
    });
  };

  visit(root, null);
  return { revisions, formats };
}

export function revisionAuthors(scan: RevisionScan): string[] {
  return distinctAuthors([...scan.revisions.map((r) => r.author), ...scan.formats.map((f) => f.author)]);
}

/** The wording for a revision with no text of its own. */
export function scopeLabel(kind: RevisionKind, scope: RevisionScope): string {
  if (scope === 'paragraph-mark') {
    return kind === 'delete'
      ? 'a paragraph mark was deleted, joining two paragraphs'
      : 'a paragraph mark was inserted, splitting a paragraph';
  }
  if (scope === 'table-row') return kind === 'delete' ? 'a table row was deleted' : 'a table row was inserted';
  if (scope === 'table-cell') return kind === 'delete' ? 'a table cell was deleted' : 'a table cell was inserted';
  return '';
}

export const REVISION_LABEL: Record<RevisionKind, string> = {
  insert: 'inserted',
  delete: 'deleted',
  'move-from': 'moved from here',
  'move-to': 'moved to here',
};
