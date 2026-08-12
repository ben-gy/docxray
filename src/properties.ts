// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * Document properties, document variables, editing sessions and commenter
 * identities.
 *
 * These are the least glamorous findings and, in practice, the ones most likely
 * to be the actual leak: a document-management system stamps a matter number
 * and a client name into `docProps/custom.xml`, a firm's template path sits in
 * `docProps/app.xml`, and `word/people.xml` holds a directory of every
 * commenter's corporate account id — which survives even after the comments
 * themselves have been deleted.
 *
 * THE ONE PLACE THIS MODULE REFUSES TO BE CLEVER IS THE REVISION-SAVE IDs.
 *
 * Word stamps a document with a set of rsids, one per editing session. It is
 * enormously tempting to draw a timeline from them, and it is not possible.
 * Microsoft's own implementer notes state that Word "generates a random number
 * for every rsid that is not necessarily larger than all earlier ones in the
 * same file", and the peer-reviewed work on this (Spennemann & Singh, IJDC
 * 2024) found the allocation order differed across every experiment they ran.
 * Independently of that, the table is SERIALISED SORTED — measured ascending in
 * twelve of twelve real Word files — so even chronological values would arrive
 * pre-shuffled. Two separate reasons, either sufficient. No chronology, ever.
 *
 * The COUNT is also softer than it looks and is reported as an upper bound: the
 * table accumulates through templates and pasted content, and in the same
 * twelve-file corpus between 33% and 79% of the ids in the table referred to
 * text that is no longer in the document. That last number is itself the
 * genuinely useful finding — it is evidence that content was removed.
 */

import { NS, walkContent, wVal } from './wordml';
import { attr, documentElement, type XNode } from './xml';

export interface NamedValue {
  name: string;
  value: string;
}

export interface CoreProperties {
  creator?: string;
  lastModifiedBy?: string;
  title?: string;
  subject?: string;
  description?: string;
  keywords?: string;
  category?: string;
  contentStatus?: string;
  revision?: string;
  created?: string;
  modified?: string;
  lastPrinted?: string;
}

const CORE_FIELDS: [keyof CoreProperties, string, string][] = [
  ['title', NS.dc, 'title'],
  ['subject', NS.dc, 'subject'],
  ['creator', NS.dc, 'creator'],
  ['description', NS.dc, 'description'],
  ['keywords', NS.cp, 'keywords'],
  ['lastModifiedBy', NS.cp, 'lastModifiedBy'],
  ['revision', NS.cp, 'revision'],
  ['category', NS.cp, 'category'],
  ['contentStatus', NS.cp, 'contentStatus'],
  ['lastPrinted', NS.cp, 'lastPrinted'],
  ['created', NS.dcterms, 'created'],
  ['modified', NS.dcterms, 'modified'],
];

export function readCoreProperties(root: XNode | undefined): CoreProperties {
  const out: CoreProperties = {};
  const element = documentElement(root ?? empty());
  if (!element) return out;
  for (const [key, ns, local] of CORE_FIELDS) {
    const node = element.children.find((c) => c.ns === ns && c.local === local);
    // An EMPTY element is not a value. `<dc:title></dc:title>` is extremely
    // common and reporting it as "Title: present" is noise that pushes the real
    // findings down the page.
    const text = node?.text.trim();
    if (text) out[key] = text;
  }
  return out;
}

/**
 * `docProps/app.xml`.
 *
 * Its elements are in the extended-properties namespace as the DEFAULT
 * namespace, i.e. unprefixed in the file. A reader that matches on a prefix
 * finds nothing here at all.
 */
export function readAppProperties(root: XNode | undefined): NamedValue[] {
  const out: NamedValue[] = [];
  const element = documentElement(root ?? empty());
  if (!element) return out;
  for (const node of element.children) {
    if (node.ns !== NS.ep) continue;
    const value = node.text.trim();
    if (value) out.push({ name: node.local, value });
  }
  return out;
}

/**
 * `docProps/custom.xml` — the highest-signal metadata part in practice.
 *
 * Every property is enumerated and none is filtered: this is where iManage,
 * NetDocuments, SharePoint content types and sensitivity labels write matter
 * numbers, client names and classification GUIDs, and a whitelist would be a
 * list of the vendors somebody happened to think of.
 */
export function readCustomProperties(root: XNode | undefined): NamedValue[] {
  const out: NamedValue[] = [];
  const element = documentElement(root ?? empty());
  if (!element) return out;
  for (const node of element.children) {
    if (node.ns !== NS.customProps || node.local !== 'property') continue;
    const name = attr(node, '', 'name');
    if (!name) continue;
    // The value is a single typed child in the variant-types namespace —
    // vt:lpwstr, vt:i4, vt:bool, vt:filetime and the rest. Taking the child's
    // text covers all of them without enumerating the type list.
    const child = node.children.find((c) => c.ns === NS.vt);
    const value = (child?.text ?? '').trim();
    out.push({ name, value });
  }
  return out;
}

export interface SettingsScan {
  present: boolean;
  docVars: NamedValue[];
  /** Distinct revision-save ids across the table. Never ordered. */
  rsidCount: number;
  rsidRoot?: string;
  /** Whether Word was told to strip personal information on save. */
  removePersonalInformation: boolean;
  removeDateAndTime: boolean;
  trackChangesOn: boolean;
  /** `w15:docId` — a stable identifier that follows copies of this file around. */
  docId?: string;
  /** A mail-merge data source path, which is often a UNC or local file. */
  mailMergeSource?: string;
  /** Present when the document carries write protection with a stored hash. */
  protected: boolean;
}

export function readSettings(root: XNode | undefined): SettingsScan {
  const out: SettingsScan = {
    present: root !== undefined,
    docVars: [],
    rsidCount: 0,
    removePersonalInformation: false,
    removeDateAndTime: false,
    trackChangesOn: false,
    protected: false,
  };
  const element = documentElement(root ?? empty());
  if (!element) return out;

  const rsids = new Set<string>();

  for (const node of element.children) {
    if (node.ns === NS.w && node.local === 'docVars') {
      for (const docVar of node.children) {
        if (docVar.ns !== NS.w || docVar.local !== 'docVar') continue;
        const name = attr(docVar, NS.w, 'name');
        if (name) out.docVars.push({ name, value: attr(docVar, NS.w, 'val') ?? '' });
      }
      continue;
    }
    if (node.ns === NS.w && node.local === 'rsids') {
      for (const rsid of node.children) {
        if (rsid.ns !== NS.w) continue;
        const value = wVal(rsid);
        if (!value) continue;
        if (rsid.local === 'rsidRoot') out.rsidRoot = value.toUpperCase();
        rsids.add(value.toUpperCase());
      }
      continue;
    }
    if (node.ns === NS.w && node.local === 'removePersonalInformation') out.removePersonalInformation = true;
    if (node.ns === NS.w && node.local === 'removeDateAndTime') out.removeDateAndTime = true;
    if (node.ns === NS.w && node.local === 'trackChanges') out.trackChangesOn = true;
    if (node.ns === NS.w && (node.local === 'documentProtection' || node.local === 'writeProtection')) {
      out.protected = true;
    }
    if (node.ns === NS.w15 && node.local === 'docId') out.docId = wVal(node);
    if (node.ns === NS.w && node.local === 'mailMerge') {
      const source = node.children.find((c) => c.ns === NS.w && (c.local === 'dataSource' || c.local === 'query'));
      const value = source ? (wVal(source) ?? source.text.trim()) : undefined;
      if (value) out.mailMergeSource = value;
    }
  }

  out.rsidCount = rsids.size;
  return out;
}

/**
 * Counts the distinct revision-save ids referenced by content, across every
 * part.
 *
 * Measured on real files, `settings.xml` UNDERCOUNTS: eleven of twelve
 * documents referenced ids from `document.xml`, headers or styles that were
 * absent from the table, by up to forty-two. The honest figure is the union.
 */
export function collectContentRsids(root: XNode, into: Set<string>): void {
  const attrs = ['rsidR', 'rsidRPr', 'rsidDel', 'rsidP', 'rsidTr', 'rsidSect', 'rsidRDefault'];
  walkContent(root, (node) => {
    for (const name of attrs) {
      const value = attr(node, NS.w, name);
      if (value) into.add(value.toUpperCase());
    }
    return undefined;
  });
}

export interface Person {
  author: string;
  providerId?: string;
  userId?: string;
}

/**
 * `word/people.xml` — a directory of commenter identities.
 *
 * `w15:presenceInfo/@w15:userId` is a corporate directory account or a personal
 * Microsoft account id. It persists after the comments are deleted, and almost
 * nothing reports it.
 */
export function readPeople(root: XNode | undefined): Person[] {
  const out: Person[] = [];
  const element = documentElement(root ?? empty());
  if (!element) return out;
  walkContent(element, (node) => {
    if (node.ns !== NS.w15 || node.local !== 'person') return undefined;
    const author = attr(node, NS.w15, 'author');
    if (!author) return false;
    const presence = node.children.find((c) => c.ns === NS.w15 && c.local === 'presenceInfo');
    out.push({
      author,
      providerId: presence ? attr(presence, NS.w15, 'providerId') : undefined,
      userId: presence ? attr(presence, NS.w15, 'userId') : undefined,
    });
    return false;
  });
  return out;
}

function empty(): XNode {
  return { ns: '', local: '#document', attrs: [], children: [], text: '' };
}

/** Property names in app.xml worth showing first, in this order. */
export const APP_HIGHLIGHTS = ['Company', 'Manager', 'Template', 'TotalTime', 'Application', 'AppVersion', 'HyperlinkBase'];
