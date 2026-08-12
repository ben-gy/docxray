// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * The shapes that cross the worker boundary, and the finding model.
 *
 * ONE DESIGN DECISION RUNS THROUGH ALL OF THIS: a finding kind that produced no
 * items is not the same as a finding kind that was never looked for. A document
 * from a producer that does not write revision-save identifiers has none; a
 * document that has been cleaned has none; a document docxray could not read
 * has none. Reporting all three as an empty list is how a tool tells somebody
 * their file is clean when it has simply not looked, so every kind carries an
 * explicit `state` and the interface renders the three differently.
 */

/** Every category of thing docxray reveals. The order is the order they are shown in. */
export type FindingKind =
  | 'tracked-changes'
  | 'format-revisions'
  | 'comments'
  | 'hidden-text'
  | 'invisible-text'
  | 'cropped-images'
  | 'document-properties'
  | 'commenter-identities'
  | 'custom-properties'
  | 'document-variables'
  | 'editing-sessions'
  | 'embedded-objects'
  | 'external-links'
  | 'field-paths';

export type FindingState =
  | 'found'
  /** Looked for, definitively absent. The confident "no, there are none" answer. */
  | 'none'
  /** The parts that would carry it are not in this package at all. */
  | 'not-recorded'
  /** Something in this part could not be read; the count may be short. */
  | 'partial';

export type Severity = 'disclosing' | 'notable' | 'informational';

/**
 * One revealed thing.
 *
 * `text` is the document's own content, quoted verbatim. It is never
 * interpreted, summarised or scored — the whole promise of the tool is that
 * what you see is what is in the file.
 */
export interface Item {
  /** The part this came from, e.g. `word/header2.xml`. */
  part: string;
  /** Verbatim content, where the finding has content. */
  text?: string;
  author?: string;
  /** Exactly as recorded in the file; never reformatted into a different timezone. */
  date?: string;
  /** A short machine label — `insert`, `delete`, `move-from`, `resolved`, ... */
  variant?: string;
  /** Reply items, for comment threads. */
  replies?: Item[];
  /** For image findings only. */
  image?: ImageReveal;
  /** Free-form detail shown as a metadata line. */
  detail?: string;
}

/**
 * A picture whose stored file is larger than the part of it that is displayed.
 *
 * The crop rectangle is carried as FRACTIONS of the source image, already
 * normalised out of whichever units the file used — DrawingML writes
 * thousandths of a percent, VML writes fractions, and keeping both in the model
 * would push that distinction into the renderer where it would eventually be
 * got wrong.
 */
export interface ImageReveal {
  /** The media part, e.g. `word/media/image3.png`. */
  part: string;
  bytes: Uint8Array;
  /** Fraction of the source cropped off each edge; 0 means nothing removed. */
  left: number;
  top: number;
  right: number;
  bottom: number;
  /** `drawingml` or `vml` — which mechanism recorded the crop. */
  via: string;
  /** Filled in on the main thread after the bitmap is decoded. */
  naturalWidth?: number;
  naturalHeight?: number;
}

export interface Finding {
  kind: FindingKind;
  state: FindingState;
  severity: Severity;
  /** Short noun phrase, e.g. "Tracked changes". */
  title: string;
  /** One sentence saying what this is and why it is still in the file. */
  what: string;
  /** The exact route in Word that removes it. Shown because docxray will not. */
  fix: string;
  /** Wording used when `state` is `none` — a confident sentence, not an empty list. */
  absent: string;
  /** Wording used when `state` is `not-recorded`. */
  notRecorded?: string;
  items: Item[];
  /** Distinct author names across the items, where the kind has authors. */
  authors?: string[];
  /** Parts that contributed items, for the header line. */
  parts?: string[];
}

export interface ScanResult {
  fileName: string;
  fileSize: number;
  /** Parts present in the package, for the "what was read" disclosure. */
  partNames: string[];
  /** The parts that actually got the full content walkers. */
  scannedParts: string[];
  findings: Finding[];
  /** Non-fatal problems: a part that would not parse, an image that would not decode. */
  warnings: string[];
  /** Producer strings, used to explain absences honestly rather than to identify anyone. */
  producer: {
    application?: string;
    appVersion?: string;
  };
}

/* ── worker protocol ──────────────────────────────────────────────────────── */

export type ToWorker = { t: 'scan'; name: string; bytes: ArrayBuffer };

export type FromWorker =
  | { t: 'progress'; label: string; done: number; total: number }
  | { t: 'result'; result: ScanResult }
  | { t: 'error'; message: string; reason: string };
