// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

/*
 * The scanning worker.
 *
 * Everything expensive happens here: inflating the package, parsing every XML
 * part, and walking them. A three-hundred-page board pack is four to seven
 * megabytes of `document.xml`, which becomes thirteen megabytes of JavaScript
 * string, and parsing that on the main thread freezes the tab at exactly the
 * moment the progress bar should be moving.
 *
 * It is also the reason the XML reader in this project is first-party.
 * `DOMParser` is declared `[Exposed=Window]` in the HTML Standard, so it does
 * not exist in a dedicated worker in any engine — this is spec-mandated rather
 * than a browser quirk, and it was confirmed empirically before the reader was
 * written.
 */

import { ContainerError } from './opc';
import { scanDocument } from './scan';
import type { FromWorker, ToWorker } from './types';

const post = (message: FromWorker, transfer: Transferable[] = []) => {
  (self as unknown as Worker).postMessage(message, transfer);
};

self.onmessage = (event: MessageEvent<ToWorker>) => {
  const message = event.data;
  if (message.t !== 'scan') return;

  try {
    const bytes = new Uint8Array(message.bytes);
    const result = scanDocument(message.name, bytes, (label, done, total) => {
      post({ t: 'progress', label, done, total });
    });

    // The image bytes are the only large payload crossing back, and they are
    // transferred rather than copied. After this the worker's copies are
    // detached, which is correct: the scan is over and the main thread owns
    // them for the canvas reveal.
    const transfer: Transferable[] = [];
    for (const finding of result.findings) {
      for (const item of finding.items) {
        if (item.image && item.image.bytes.byteLength > 0) transfer.push(item.image.bytes.buffer as ArrayBuffer);
      }
    }
    post({ t: 'result', result }, transfer);
  } catch (error) {
    if (error instanceof ContainerError) {
      post({ t: 'error', message: error.message, reason: error.reason });
      return;
    }
    post({
      t: 'error',
      message: `This document could not be read: ${error instanceof Error ? error.message : String(error)}`,
      reason: 'unexpected',
    });
  }
};
