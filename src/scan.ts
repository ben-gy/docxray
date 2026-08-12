// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * The orchestrator: opens the package, decides which parts to walk, runs every
 * walker, and turns the results into findings.
 *
 * THE PART LIST COMES FROM THE RELATIONSHIP GRAPH, NOT FROM FILENAMES. Nothing
 * in OPC requires the name `word/header1.xml`, and — more importantly — the
 * parts most worth reading are the ones nobody thinks to name. The glossary
 * document is a complete second WordprocessingML document holding building
 * blocks and AutoText, and whole draft paragraphs live in it; almost no tool
 * scans it. Comments contain their own tracked changes and their own images.
 * Headers carried four of the thirteen crop rectangles in a measured corpus.
 *
 * EVERY FINDING DEGRADES INDEPENDENTLY. `settings.xml` may be absent entirely
 * (LibreOffice's exporter skips it under conditions its own source documents);
 * `commentsExtended.xml` may be absent while comments exist; `w14:paraId` may
 * not be written at all. Each of those is reported as "this producer does not
 * record that", never as "there are none" — because the second is a claim about
 * the document and the first is a claim about the file format, and only one of
 * them is true.
 */

import { inflateEntry, openPackage, parseRels, relsPartFor, REL, type Package, type Relationship } from './opc';
import { parseXml, documentElement, XmlError, type XNode } from './xml';
import { NS, clip, distinctAuthors, tidy, walkContent } from './wordml';
import { readStyles } from './styles';
import { readTheme } from './theme';
import { pageBackground, scanHidden, contrastLabel, type HiddenRun } from './hidden';
import { revisionAuthors, scanRevisions, scopeLabel, REVISION_LABEL, type FormatRevision, type Revision } from './revisions';
import { commentAuthors, scanComments, threads, type CommentScan } from './comments';
import { isCropped, isUndecodable, scanPictures, type PictureRef } from './images';
import {
  collectContentRsids,
  readAppProperties,
  readCoreProperties,
  readCustomProperties,
  readPeople,
  readSettings,
  APP_HIGHLIGHTS,
} from './properties';
import {
  collectReferences,
  externalTargets,
  isRevealingField,
  scanEmbedded,
  scanFields,
  decodeTarget,
  type ExternalTarget,
} from './links';
import type { Finding, FindingKind, Item, ScanResult, Severity } from './types';

export interface Progress {
  (label: string, done: number, total: number): void;
}

/** A part that gets the full content walkers, with a human name for the UI. */
interface ContentPart {
  name: string;
  label: string;
}

export function scanDocument(fileName: string, bytes: Uint8Array, progress: Progress): ScanResult {
  const pkg = openPackage(bytes);
  const warnings: string[] = [];

  // `null` as well as `undefined`, because an unresolved relationship target is
  // null and every caller here is a `rel.part`.
  const parse = (part: string | null | undefined): XNode | undefined => {
    if (!part) return undefined;
    const text = pkg.parts.get(part);
    if (text === undefined) return undefined;
    try {
      return parseXml(text);
    } catch (error) {
      warnings.push(
        `${part} could not be parsed (${error instanceof XmlError ? error.message : 'unexpected content'}), so findings from it are missing.`,
      );
      return undefined;
    }
  };

  const relsFor = (part: string): Map<string, Relationship> =>
    parseRels(parse(relsPartFor(part)), part, (name) => pkg.parts.has(name) || pkg.entries.some((e) => e.name === name));

  // Each part's relationships, cached: a header's images live in the header's
  // own .rels, not in the document's, and resolving a header image against the
  // document's map is how every header picture becomes silently unresolvable.
  const partRels = new Map<string, Map<string, Relationship>>();
  const relsOf = (part: string): Map<string, Relationship> => {
    let existing = partRels.get(part);
    if (!existing) {
      existing = relsFor(part);
      partRels.set(part, existing);
    }
    return existing;
  };

  const mainRels = relsOf(pkg.mainPart);
  const rootRels = parseRels(parse('_rels/.rels'), '', (name) => pkg.parts.has(name));

  const byType = (rels: Map<string, Relationship>, type: string) =>
    [...rels.values()].filter((r) => r.type === type && r.part);

  /* ── which parts get the full walkers ─────────────────────────────────── */

  const contentParts: ContentPart[] = [{ name: pkg.mainPart, label: 'the document body' }];
  for (const rel of byType(mainRels, REL.header)) contentParts.push({ name: rel.part as string, label: 'a page header' });
  for (const rel of byType(mainRels, REL.footer)) contentParts.push({ name: rel.part as string, label: 'a page footer' });
  for (const rel of byType(mainRels, REL.footnotes)) contentParts.push({ name: rel.part as string, label: 'the footnotes' });
  for (const rel of byType(mainRels, REL.endnotes)) contentParts.push({ name: rel.part as string, label: 'the endnotes' });

  const commentsPart = byType(mainRels, REL.comments)[0]?.part ?? undefined;
  if (commentsPart) contentParts.push({ name: commentsPart, label: 'the comments' });

  // The glossary document is a complete second WordprocessingML document. Draft
  // paragraphs, building blocks and AutoText live in it and it survives every
  // edit to the visible document.
  const glossaryPart = byType(mainRels, REL.glossaryDocument)[0]?.part ?? undefined;
  if (glossaryPart) {
    contentParts.push({ name: glossaryPart, label: 'the glossary (building blocks and AutoText)' });
    for (const rel of byType(relsOf(glossaryPart), REL.header)) {
      contentParts.push({ name: rel.part as string, label: 'a glossary header' });
    }
  }

  const total = contentParts.length + 4;
  let done = 0;
  const step = (label: string) => progress(label, ++done, total);

  /* ── supporting parts ─────────────────────────────────────────────────── */

  step('reading styles and theme');
  const stylesPart = byType(mainRels, REL.styles)[0]?.part;
  const settingsPart = byType(mainRels, REL.settings)[0]?.part;
  const themePart = byType(mainRels, REL.theme)[0]?.part;
  const styles = readStyles(parse(stylesPart));
  const settingsRoot = parse(settingsPart);
  const theme = readTheme(parse(themePart), settingsRoot);
  const settings = readSettings(settingsRoot);

  const mainRoot = parse(pkg.mainPart);
  const mainElement = mainRoot ? documentElement(mainRoot) : undefined;
  const background = pageBackground(mainElement, theme);

  /* ── the content walk ─────────────────────────────────────────────────── */

  const revisions: Revision[] = [];
  const formats: FormatRevision[] = [];
  const hidden: HiddenRun[] = [];
  const pictures: { part: string; ref: PictureRef }[] = [];
  const fields: { instruction: string; part: string; cachedResult?: string; deleted: boolean }[] = [];
  const referencedRelIds = new Set<string>();
  const linkText = new Map<string, { text: string; tooltip?: string }>();
  const allRels: Map<string, Relationship>[] = [rootRels, mainRels];
  const contentRsids = new Set<string>();
  const scannedParts: string[] = [];

  for (const part of contentParts) {
    step(`reading ${part.label}`);
    const root = parse(part.name);
    if (!root) continue;
    const element = documentElement(root);
    if (!element) continue;
    scannedParts.push(part.name);

    const rev = scanRevisions(element, part.name);
    revisions.push(...rev.revisions);
    formats.push(...rev.formats);

    hidden.push(...scanHidden(element, part.name, { styles, theme, pageBackground: background }));

    for (const ref of scanPictures(element)) pictures.push({ part: part.name, ref });

    fields.push(...scanFields(element, part.name));
    collectReferences(element, part.name, referencedRelIds, linkText);
    collectContentRsids(element, contentRsids);

    if (part.name !== pkg.mainPart) allRels.push(relsOf(part.name));
  }

  step('reading comments and identities');
  const commentsRoot = commentsPart ? parse(commentsPart) : undefined;
  const extendedPart = byType(mainRels, REL.commentsExtended)[0]?.part;
  const peoplePart = byType(mainRels, REL.people)[0]?.part;
  const comments = scanComments(
    commentsRoot ? documentElement(commentsRoot) : undefined,
    extendedPart ? documentElement(parse(extendedPart) ?? emptyRoot()) : undefined,
    mainElement,
  );
  const people = readPeople(parse(peoplePart));

  step('reading document properties');
  const coreRel = [...rootRels.values()].find((r) => r.type.endsWith('/core-properties'));
  const appRel = [...rootRels.values()].find((r) => r.type.endsWith('/extended-properties'));
  const customRel = [...rootRels.values()].find((r) => r.type.endsWith('/custom-properties'));
  const core = readCoreProperties(parse(coreRel?.part ?? 'docProps/core.xml'));
  const app = readAppProperties(parse(appRel?.part ?? 'docProps/app.xml'));
  const custom = readCustomProperties(parse(customRel?.part ?? 'docProps/custom.xml'));

  const embedded = mainElement
    ? scanEmbedded(mainElement, mainRels, (part) => pkg.entries.find((e) => e.name === part)?.size ?? 0)
    : [];
  const external = externalTargets(allRels, referencedRelIds, linkText);

  const findings = buildFindings({
    pkg,
    revisions,
    formats,
    hidden,
    pictures,
    comments,
    people,
    core,
    app,
    custom,
    settings,
    contentRsids,
    fields,
    external,
    embedded,
    stylesPresent: styles.present,
    mainElement,
    mediaFor: (part, relId) => relsOf(part).get(relId)?.part ?? undefined,
    // Lazy and one at a time. Inflating the whole package up front costs about
    // 67 MiB of heap on a 60 MiB document for media that is mostly never looked
    // at; in a measured corpus only three of thirteen pictures carried a crop.
    inflate: (part) => inflateEntry(pkg.zip, part),
  });

  const application = app.find((p) => p.name === 'Application')?.value;
  const appVersion = app.find((p) => p.name === 'AppVersion')?.value;

  return {
    fileName,
    fileSize: bytes.length,
    partNames: pkg.entries.map((e) => e.name).sort(),
    findings,
    warnings,
    producer: { application, appVersion },
    scannedParts,
  };
}

function emptyRoot(): XNode {
  return { ns: '', local: '#document', attrs: [], children: [], text: '' };
}

/* ── finding construction ─────────────────────────────────────────────────── */

interface BuildInput {
  pkg: Package;
  revisions: Revision[];
  formats: FormatRevision[];
  hidden: HiddenRun[];
  pictures: { part: string; ref: PictureRef }[];
  comments: CommentScan;
  people: ReturnType<typeof readPeople>;
  core: ReturnType<typeof readCoreProperties>;
  app: ReturnType<typeof readAppProperties>;
  custom: ReturnType<typeof readCustomProperties>;
  settings: ReturnType<typeof readSettings>;
  contentRsids: Set<string>;
  fields: { instruction: string; part: string; cachedResult?: string; deleted: boolean }[];
  external: ExternalTarget[];
  embedded: ReturnType<typeof scanEmbedded>;
  stylesPresent: boolean;
  mainElement: XNode | undefined;
  /** Resolves a picture's relationship id, in a given part, to its media part. */
  mediaFor: (part: string, relId: string) => string | undefined;
  /** Inflates one media entry. Called only for pictures that carry a crop. */
  inflate: (part: string) => Uint8Array | undefined;
}

function finding(
  kind: FindingKind,
  severity: Severity,
  title: string,
  what: string,
  fix: string,
  absent: string,
  items: Item[],
  extra: Partial<Finding> = {},
): Finding {
  return {
    kind,
    severity,
    title,
    what,
    fix,
    absent,
    state: items.length > 0 ? 'found' : 'none',
    items,
    parts: [...new Set(items.map((i) => i.part))],
    ...extra,
  };
}

function buildFindings(input: BuildInput): Finding[] {
  const out: Finding[] = [];

  /* tracked changes */
  const revisionItems: Item[] = input.revisions.map((r) => ({
    part: r.part,
    author: r.author,
    date: r.date,
    variant: r.kind,
    text: r.text ? clip(tidy(r.text)) : undefined,
    detail: r.scope === 'text' ? REVISION_LABEL[r.kind] : scopeLabel(r.kind, r.scope),
  }));
  out.push(
    finding(
      'tracked-changes',
      'disclosing',
      'Tracked changes',
      'Every insertion and deletion still recorded in the document, with the name the file has against it. Deleted text is stored in full — it is hidden from view, not removed.',
      'In Word: Review > Accept > Accept All Changes, or Review > Reject > Reject All Changes. Accepting does not delete the record until you save.',
      'This document records no tracked changes. Every part that could carry one was read, and there are none.',
      revisionItems,
      { authors: revisionAuthors({ revisions: input.revisions, formats: input.formats }) },
    ),
  );

  /* formatting revisions */
  out.push(
    finding(
      'format-revisions',
      'notable',
      'Tracked formatting changes',
      'Changes to formatting rather than to words. They have no text, but they carry an author name exactly as an edit does.',
      'In Word: Review > Accept > Accept All Changes. These are cleared with the same command.',
      'This document records no tracked formatting changes.',
      input.formats.map((f) => ({ part: f.part, author: f.author, date: f.date, detail: `a change to ${f.what}` })),
    ),
  );

  /* comments */
  const grouped = threads(input.comments);
  const commentItems: Item[] = grouped.map((group) => ({
    part: 'comments',
    author: group.root.author,
    date: group.root.date,
    text: clip(group.root.text),
    variant: group.root.resolved === true ? 'resolved' : group.root.resolved === false ? 'open' : 'unknown',
    detail: group.root.anchor ? `on: ${clip(group.root.anchor, 120)}` : undefined,
    replies: group.replies.map((r) => ({
      part: 'comments',
      author: r.author,
      date: r.date,
      text: clip(r.text),
      variant: r.resolved === true ? 'resolved' : r.resolved === false ? 'open' : 'unknown',
    })),
  }));
  const resolvedCount = grouped.filter((g) => g.root.resolved === true).length;
  const commentFinding = finding(
    'comments',
    'disclosing',
    'Comments',
    input.comments.hasThreadInfo
      ? `Comment threads, including the ones marked resolved. Marking a thread resolved hides it from the margin; it does not remove it${resolvedCount > 0 ? `, and ${resolvedCount} of these are resolved` : ''}.`
      : 'Comments in the document. This file carries no thread information, so replies are listed flat and docxray cannot tell you which conversations were marked resolved.',
    'In Word: Review > Delete > Delete All Comments in Document. Resolving a comment does not remove it.',
    'This document contains no comments. The comment part is absent from the package entirely.',
    commentItems,
    { authors: commentAuthors(input.comments) },
  );
  if (commentItems.length > 0 && !input.comments.hasThreadInfo) commentFinding.state = 'partial';
  out.push(commentFinding);

  /* hidden text */
  const hiddenReasons = new Set(['vanish', 'spec-vanish', 'web-hidden', 'hidden-row']);
  const hiddenItems: Item[] = input.hidden
    .filter((h) => hiddenReasons.has(h.reason))
    .map((h) => ({
      part: h.part,
      text: clip(tidy(h.text)),
      variant: h.reason,
      detail:
        h.reason === 'hidden-row'
          ? 'in a table row formatted as hidden'
          : h.viaStyle
            ? `hidden by the style "${h.viaStyle}"`
            : h.reason === 'web-hidden'
              ? 'hidden in web layout'
              : 'formatted as hidden',
    }));
  const hiddenFinding = finding(
    'hidden-text',
    'disclosing',
    'Hidden text',
    'Text formatted so that Word does not display or print it. It is ordinary text in the file and anybody who turns on hidden-text display, or opens the file in another program, reads it.',
    'In Word: turn on Home > Show/Hide (or Preferences > View > Hidden text) to see it, then select and delete it, or clear Font > Hidden.',
    'This document contains no hidden text. Direct formatting and the style chain were both checked.',
    hiddenItems,
  );
  if (!input.stylesPresent && hiddenItems.length === 0) {
    hiddenFinding.state = 'partial';
    hiddenFinding.notRecorded =
      'This package has no styles part, so only direct formatting could be checked. Text hidden by a style would not have been found.';
  }
  out.push(hiddenFinding);

  /* invisible text */
  const invisibleItems: Item[] = input.hidden
    .filter((h) => h.reason === 'low-contrast' || h.reason === 'tiny')
    .map((h) => ({
      part: h.part,
      text: clip(tidy(h.text)),
      variant: h.reason,
      detail:
        h.reason === 'tiny'
          ? `sized at ${(h.points ?? 0).toFixed(1)}pt`
          : `${contrastLabel(h.ratio ?? 21)} — contrast ratio ${(h.ratio ?? 0).toFixed(2)}:1, ${h.color} on ${h.background}`,
    }));
  out.push(
    finding(
      'invisible-text',
      'notable',
      'Text you cannot read',
      'Text whose colour is too close to its background to be legible, or sized so small it cannot be read. It is not formatted as hidden, so Word will print it and every extraction tool will find it.',
      'In Word: select the text and set a normal colour and size from the Home tab.',
      'No text in this document is coloured or sized so as to be unreadable.',
      invisibleItems,
    ),
  );

  /* cropped and oversized images */
  const cropItems: Item[] = [];
  const seenCrops = new Set<string>();
  for (const { part, ref } of input.pictures) {
    if (!isCropped(ref.crop)) continue;
    // Two pictures can share one relationship id with DIFFERENT crops — the same
    // photograph placed twice and trimmed differently — so the key includes the
    // rectangle. Keying on the relationship alone would drop the second.
    const key = `${part}#${ref.relId}#${ref.crop.left},${ref.crop.top},${ref.crop.right},${ref.crop.bottom}`;
    if (seenCrops.has(key)) continue;
    seenCrops.add(key);

    const mediaPart = input.mediaFor(part, ref.relId);
    const bytes = mediaPart ? input.inflate(mediaPart) : undefined;

    cropItems.push({
      part: mediaPart ?? part,
      variant: ref.via,
      detail: `cropped ${[
        ref.crop.left ? `${(ref.crop.left * 100).toFixed(1)}% left` : '',
        ref.crop.top ? `${(ref.crop.top * 100).toFixed(1)}% top` : '',
        ref.crop.right ? `${(ref.crop.right * 100).toFixed(1)}% right` : '',
        ref.crop.bottom ? `${(ref.crop.bottom * 100).toFixed(1)}% bottom` : '',
      ]
        .filter(Boolean)
        .join(', ')}${mediaPart && isUndecodable(mediaPart) ? ' — this picture is in a format no browser can decode, so the reveal cannot be drawn' : ''}`,
      image: bytes
        ? {
            part: mediaPart as string,
            bytes,
            left: ref.crop.left,
            top: ref.crop.top,
            right: ref.crop.right,
            bottom: ref.crop.bottom,
            via: ref.via,
          }
        : undefined,
    });
  }
  out.push(
    finding(
      'cropped-images',
      'disclosing',
      'Cropped photographs',
      'Cropping a picture in Word hides part of it; the whole original file stays in the document. Everything outside the crop travels with the file and can be recovered by anyone who receives it.',
      'In Word: select the picture, then Picture Format > Compress Pictures and tick "Delete cropped areas of pictures". Do it for every picture, then save.',
      'No picture in this document is cropped. Every picture was checked in the body, the headers, the footers and the notes.',
      cropItems,
    ),
  );

  /* document properties */
  const propertyItems: Item[] = [];
  const addProperty = (name: string, value: string | undefined, part: string) => {
    if (value && value.trim()) propertyItems.push({ part, detail: name, text: value.trim() });
  };
  addProperty('Author', input.core.creator, 'docProps/core.xml');
  addProperty('Last modified by', input.core.lastModifiedBy, 'docProps/core.xml');
  addProperty('Title', input.core.title, 'docProps/core.xml');
  addProperty('Subject', input.core.subject, 'docProps/core.xml');
  addProperty('Description', input.core.description, 'docProps/core.xml');
  addProperty('Keywords', input.core.keywords, 'docProps/core.xml');
  addProperty('Category', input.core.category, 'docProps/core.xml');
  addProperty('Status', input.core.contentStatus, 'docProps/core.xml');
  addProperty('Save count', input.core.revision, 'docProps/core.xml');
  addProperty('Created', input.core.created, 'docProps/core.xml');
  addProperty('Last modified', input.core.modified, 'docProps/core.xml');
  addProperty('Last printed', input.core.lastPrinted, 'docProps/core.xml');
  for (const name of APP_HIGHLIGHTS) {
    addProperty(name, input.app.find((p) => p.name === name)?.value, 'docProps/app.xml');
  }
  out.push(
    finding(
      'document-properties',
      'notable',
      'Document properties',
      'The names, dates and application details Word stores with the file. The author name is the account that created it, which is often a person’s full name, and the template path can name an internal server.',
      'In Word: File > Info > Check for Issues > Inspect Document on Windows. On a Mac, edit them in File > Properties, and use Word > Preferences > Security > "Remove personal information from this file on save".',
      'This document carries no readable properties of this kind.',
      propertyItems,
    ),
  );

  /* custom properties */
  out.push(
    finding(
      'custom-properties',
      'disclosing',
      'Custom properties',
      'Properties added by something other than Word — usually a document-management system. This is where matter numbers, client names, classification labels and retention codes are stamped, and none of them appear anywhere on the page.',
      'In Word: File > Properties > Custom, then remove each one. Your document system may add them back when you save into it.',
      'This document has no custom properties.',
      input.custom.map((p) => ({ part: 'docProps/custom.xml', detail: p.name, text: p.value })),
    ),
  );

  /* document variables */
  out.push(
    finding(
      'document-variables',
      'notable',
      'Document variables',
      'Named values stored by a macro or a mail merge. They never appear on the page and survive every visible edit.',
      'They can only be removed by a macro, or by copying the document’s content into a new blank file.',
      'This document stores no document variables.',
      input.settings.docVars.map((v) => ({ part: 'word/settings.xml', detail: v.name, text: v.value })),
    ),
  );

  /* editing sessions */
  const allRsids = new Set([...input.contentRsids]);
  const sessionItems: Item[] = [];
  if (input.settings.rsidCount > 0 || allRsids.size > 0) {
    sessionItems.push({
      part: 'word/settings.xml',
      detail: 'Editing sessions recorded',
      text: String(Math.max(input.settings.rsidCount, allRsids.size)),
    });
    if (input.settings.rsidRoot) {
      sessionItems.push({ part: 'word/settings.xml', detail: 'Originating session ID', text: input.settings.rsidRoot });
    }
  }
  if (input.settings.docId) {
    sessionItems.push({ part: 'word/settings.xml', detail: 'Document ID (follows copies of this file)', text: input.settings.docId });
  }
  const sessions = finding(
    'editing-sessions',
    'informational',
    'Editing sessions',
    'Word stamps a file with one identifier per editing session. What they reveal is linkage: two documents sharing these identifiers were built from the same source file, which is how a contract drafted from another client’s document can be traced. The count is an upper bound — the table also accumulates identifiers from templates and pasted content.',
    'In Word for Windows: File > Info > Check for Issues > Inspect Document. There is no supported way to clear them on a Mac other than copying the content into a new blank document.',
    'This document records no editing-session identifiers.',
    sessionItems,
  );
  if (sessionItems.length === 0) {
    sessions.state = input.settings.present ? 'none' : 'not-recorded';
    sessions.notRecorded =
      'This package has no settings part, which is normal for documents produced by applications other than Word. It means the file does not record editing sessions at all, rather than that it has been through none.';
  }
  out.push(sessions);

  /* commenter identities */
  out.push(
    finding(
      'commenter-identities',
      'disclosing',
      'Commenter identities',
      'A directory of everyone who commented, with the account identifier their organisation or Microsoft account uses. It survives after the comments themselves are deleted, and almost nothing shows it to you.',
      'In Word: it is removed with the comments only if the identity list is rebuilt. Copying the content into a new blank document is the reliable route.',
      'This document carries no commenter directory.',
      input.people.map((p) => ({
        part: 'word/people.xml',
        author: p.author,
        detail: p.providerId ? `via ${p.providerId}` : undefined,
        text: p.userId,
      })),
    ),
  );

  /* embedded objects */
  out.push(
    finding(
      'embedded-objects',
      'disclosing',
      'Embedded files',
      'Whole files carried inside the document — most often a spreadsheet, complete with its own metadata, its own hidden rows and often far more data than the chart it was inserted for.',
      'In Word: select the object and delete it, or replace it with a picture (Paste Special > Picture).',
      'This document carries no embedded files.',
      input.embedded.map((e) => ({
        part: e.part,
        detail: `${e.progId ?? 'embedded object'}${e.linked ? ' (linked to an external file)' : ''}`,
        text: e.size > 0 ? `${(e.size / 1024).toFixed(0)} KB` : undefined,
      })),
    ),
  );

  /* external targets */
  out.push(
    finding(
      'external-links',
      'disclosing',
      'Links out of the document',
      'Addresses the document points at. A link to a file path leaks a username, a drive letter or a server name; a picture loaded from the network reports back when the document is opened. docxray never requests any of them.',
      'In Word: select a link and use Remove Hyperlink. A link whose visible text was already deleted can only be cleared by copying the content into a new document.',
      'This document points at nothing outside itself.',
      input.external.map((t) => ({
        part: t.owner || 'the package',
        detail: [t.kind, t.orphan ? 'no longer referenced by any visible text' : '', t.tooltip ? `tooltip: ${t.tooltip}` : '']
          .filter(Boolean)
          .join(' — '),
        text: t.display,
        variant: t.linkText ? `shown as: ${t.linkText}` : undefined,
      })),
    ),
  );

  /* field paths */
  out.push(
    finding(
      'field-paths',
      'notable',
      'Field codes carrying a path',
      'Instructions Word runs when the document opens — including ones that name a file on disk, a data source, or the account that created the document. The visible result can be stale and disagree with the instruction.',
      'In Word: select the field and press Ctrl+Shift+F9 (Cmd+Shift+F9 on a Mac) to replace it with its current text.',
      'No field in this document carries a path or an identity.',
      input.fields
        .filter((f) => isRevealingField(f.instruction))
        .map((f) => ({
          part: f.part,
          detail: f.deleted ? 'in deleted text' : undefined,
          text: clip(decodeTarget(f.instruction), 300),
          variant: f.cachedResult ? `currently showing: ${clip(f.cachedResult, 80)}` : undefined,
        })),
    ),
  );

  return out;
}

/** Distinct author names across every finding that has them. */
export function allAuthors(findings: Finding[]): string[] {
  return distinctAuthors(findings.flatMap((f) => f.authors ?? []));
}

/** Findings that actually fired, in severity order. */
export function firedFindings(findings: Finding[]): Finding[] {
  const rank: Record<Severity, number> = { disclosing: 0, notable: 1, informational: 2 };
  return findings.filter((f) => f.items.length > 0).sort((a, b) => rank[a.severity] - rank[b.severity]);
}

export { walkContent, NS };
