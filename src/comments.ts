// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Comments, threads and resolved state.
 *
 * The comments themselves are easy: `word/comments.xml` holds one `w:comment`
 * per comment with the author, initials and date on it. Everything interesting
 * is in the joins.
 *
 * THREADING AND "RESOLVED" LIVE IN A DIFFERENT PART, AND IT IS OPTIONAL.
 * `word/commentsExtended.xml` carries one `w15:commentEx` per comment with
 * `w15:paraIdParent` (the comment this one replies to) and `w15:done` (the
 * thread was marked resolved). The join key is a PARAGRAPH ID, not a comment
 * id: `w15:paraId` matches the `w14:paraId` of a paragraph inside the comment.
 *
 * TWO TRAPS IN THAT JOIN.
 *
 * 1. The id the spec points at is the LAST paragraph of the comment, so a
 *    reader that takes the first paragraph joins nothing on any multi-paragraph
 *    comment — and a multi-paragraph comment is exactly the long, substantive
 *    one somebody most wants to catch. Every paragraph id in the comment is
 *    indexed, and the last is preferred, so both spellings resolve.
 * 2. `w14:paraId` is hex and Word writes it uppercase, but nothing requires
 *    that. Ids are compared case-insensitively or a file from another producer
 *    silently threads nothing.
 *
 * AND THE ABSENCE OF THE PART IS NOT THE ABSENCE OF RESOLVED COMMENTS. Several
 * producers write `comments.xml` and no `commentsExtended.xml` at all. In that
 * case docxray does not know which comments are replies or which were resolved,
 * and says exactly that rather than showing everything as an unresolved
 * top-level comment — which would be a confident wrong answer about whether a
 * conversation had been dealt with.
 */

import { NS, distinctAuthors, paraId, runText, tidy, walkContent } from './wordml';
import { attr, type XNode } from './xml';

export interface Comment {
  id: string;
  author?: string;
  initials?: string;
  date?: string;
  text: string;
  /** The document text the comment is attached to, where it could be recovered. */
  anchor?: string;
  /** Comment id this replies to, when threading information exists. */
  parentId?: string;
  /** Undefined when no commentsExtended part exists — unknown, not false. */
  resolved?: boolean;
}

export interface CommentScan {
  comments: Comment[];
  /** False when the package carries no commentsExtended part. */
  hasThreadInfo: boolean;
  /**
   * True when two comments' paragraphs share a paraId, so the join is unsound.
   *
   * `w14:paraId` is four bytes and Word regenerates it on paste, and it has been
   * measured colliding within a single real document (2108 ids, 2099 distinct).
   * The join key is only scoped to paragraphs inside comments.xml here, which
   * makes a collision unlikely rather than impossible — and a mis-threaded
   * conversation would silently attach a reply to the wrong comment, so when it
   * does happen the threading is withdrawn rather than shown wrong.
   */
  paraIdCollision: boolean;
}

export function scanComments(
  commentsRoot: XNode | undefined,
  extendedRoot: XNode | undefined,
  documentRoot: XNode | undefined,
): CommentScan {
  const comments: Comment[] = [];
  if (!commentsRoot) return { comments, hasThreadInfo: false, paraIdCollision: false };

  /** paraId -> comment id, for the commentsExtended join. */
  const byParaId = new Map<string, string>();
  let paraIdCollision = false;

  walkContent(commentsRoot, (node) => {
    if (node.ns !== NS.w || node.local !== 'comment') return undefined;
    const id = attr(node, NS.w, 'id') ?? '';
    let text = '';
    const ids: string[] = [];
    walkContent(node, (child) => {
      if (child.ns !== NS.w) return undefined;
      if (child.local === 'p') {
        const pid = paraId(child);
        if (pid) ids.push(pid);
        if (text) text += '\n';
        return undefined;
      }
      if (child.local === 'r') {
        text += runText(child);
        return false;
      }
      return undefined;
    });
    for (const pid of ids) {
      const existing = byParaId.get(pid);
      if (existing !== undefined && existing !== id) paraIdCollision = true;
      byParaId.set(pid, id);
    }
    comments.push({
      id,
      author: attr(node, NS.w, 'author'),
      initials: attr(node, NS.w, 'initials'),
      date: attr(node, NS.w, 'date'),
      text: tidy(text),
    });
    return false;
  });

  const hasThreadInfo = extendedRoot !== undefined && !paraIdCollision;
  if (extendedRoot) {
    const byId = new Map(comments.map((c) => [c.id, c]));
    walkContent(extendedRoot, (node) => {
      if (node.ns !== NS.w15 || node.local !== 'commentEx') return undefined;
      const own = (attr(node, NS.w15, 'paraId') ?? '').toUpperCase();
      const commentId = byParaId.get(own);
      const comment = commentId !== undefined ? byId.get(commentId) : undefined;
      if (!comment) return false;
      // ST_OnOff has THREE false spellings, not two. An earlier version of this
      // line tested `!== '0' && !== 'false'` and therefore read `done="off"` as
      // resolved — telling somebody a live comment thread had been dealt with,
      // which is the wrong direction for this tool to be wrong in.
      const done = attr(node, NS.w15, 'done');
      comment.resolved = done !== undefined && done !== '0' && done !== 'false' && done !== 'off';
      const parentPara = (attr(node, NS.w15, 'paraIdParent') ?? '').toUpperCase();
      if (parentPara) {
        const parentId = byParaId.get(parentPara);
        // A parent id that points at the comment itself would make the thread
        // its own ancestor and hang the renderer.
        if (parentId !== undefined && parentId !== comment.id) comment.parentId = parentId;
      }
      return false;
    });
  }

  if (documentRoot) {
    const anchors = anchoredText(documentRoot);
    for (const comment of comments) {
      const anchor = anchors.get(comment.id);
      if (anchor) comment.anchor = tidy(anchor);
    }
  }

  return { comments, hasThreadInfo, paraIdCollision };
}

/**
 * The document text each comment is attached to.
 *
 * A comment's range is delimited by `w:commentRangeStart` and
 * `w:commentRangeEnd` markers that are SIBLINGS of the runs they bracket
 * rather than a wrapper around them, so this cannot be done by descending into
 * an element. Instead the body is walked in document order and every run's text
 * is appended to whichever ranges are currently open — ranges overlap freely,
 * which is why it is a set rather than a stack.
 */
export function anchoredText(root: XNode): Map<string, string> {
  const open = new Set<string>();
  const out = new Map<string, string>();

  walkContent(root, (node) => {
    if (node.ns !== NS.w) return undefined;
    if (node.local === 'commentRangeStart') {
      const id = attr(node, NS.w, 'id');
      if (id) open.add(id);
      return false;
    }
    if (node.local === 'commentRangeEnd') {
      const id = attr(node, NS.w, 'id');
      if (id) open.delete(id);
      return false;
    }
    if (node.local === 'r') {
      if (open.size > 0) {
        const text = runText(node);
        if (text) for (const id of open) out.set(id, (out.get(id) ?? '') + text);
      }
      return false;
    }
    return undefined;
  });

  return out;
}

/**
 * Groups comments into threads.
 *
 * Without commentsExtended every comment is its own thread, which is the
 * honest rendering of "we do not know how these relate".
 */
export function threads(scan: CommentScan): { root: Comment; replies: Comment[] }[] {
  if (!scan.hasThreadInfo) return scan.comments.map((root) => ({ root, replies: [] }));

  const byId = new Map(scan.comments.map((c) => [c.id, c]));
  const rootOf = (comment: Comment): Comment => {
    const seen = new Set<string>([comment.id]);
    let current = comment;
    for (;;) {
      const parent = current.parentId !== undefined ? byId.get(current.parentId) : undefined;
      // A cycle in a hand-edited or corrupt file must not spin forever.
      if (!parent || seen.has(parent.id)) return current;
      seen.add(parent.id);
      current = parent;
    }
  };

  const groups = new Map<string, { root: Comment; replies: Comment[] }>();
  for (const comment of scan.comments) {
    const root = rootOf(comment);
    let group = groups.get(root.id);
    if (!group) {
      group = { root, replies: [] };
      groups.set(root.id, group);
    }
    if (comment.id !== root.id) group.replies.push(comment);
  }
  return [...groups.values()];
}

export function commentAuthors(scan: CommentScan): string[] {
  return distinctAuthors(scan.comments.map((c) => c.author));
}
