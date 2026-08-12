# Tool Plan: docxray

> **Run note.** This build RESUMES an abandoned 2026-08-12 run, which scaffolded the
> project and wrote `src/xml.ts` before dying. Nothing had been deployed, the repo did
> not exist and there was no registry entry. The directory keeps its original date;
> the ship date is 2026-08-13.

## Overview

- **Name:** docxray
- **Repo name:** docxray
- **Tagline:** See what is still hiding inside a Word file before you email it.

## Problem It Solves

You are about to email a contract, a report or a board pack to somebody outside your
organisation. The file has been round-tripped through three colleagues. You do not know
whether it still carries the clause one of them deleted with their name attached, the
comment somebody marked resolved, a paragraph formatted as hidden — or the parts of the
photographs that were cropped in Word, which hides pixels rather than removing them.

Word for Windows has a Document Inspector for exactly this. Word for Mac, Word on the
web, and Word on a Chromebook, an iPad or a phone do not, at any price. And the Windows
one removes findings without ever showing you what it is about to remove, so you cannot
use it to decide anything — only to destroy.

The Googled query is **"check word document for tracked changes before sending"**, plus
"does word for mac have document inspector" and "how to see hidden comments in a docx".

## Why This Must Be Client-Side

- **The document you most need to check is the one you are least allowed to upload.** A
  draft contract, an HR file, a board pack under embargo. Every hosted metadata cleaner
  requires you to hand it precisely that file.
- **No-account friction.** This is a thirty-second check taken immediately before
  pressing Send. Anything with a signup wall is not used at the moment of need.
- **Offline.** It works on a locked-down school Chromebook, an NHS laptop and a plane,
  because after the first visit there is nothing left to fetch.

## Browser APIs / Libraries Used

| API / Library | What it does for us | Fallback if unsupported |
|---|---|---|
| `fflate` (unzipSync) | Reads the OPC ZIP package | N/A — hard requirement |
| First-party XML reader (`src/xml.ts`) | Namespace-aware parse of every part, in a Worker | N/A — `DOMParser` is not available in a dedicated Worker |
| Web Worker (module) | Unzip + parse + walk off the main thread | None; a board pack freezes the tab without it |
| `createImageBitmap` + Canvas 2D | Decodes each picture at its true pixel size and re-draws it whole with the visible rectangle outlined | Finding is reported without the visual if decode fails |
| `canvas.toBlob` | Exports each revealed photograph as a full-frame PNG | Download omitted, finding still reported |
| Blob + `URL.createObjectURL` | Delivers the report and the CSV | N/A |
| `navigator.share` / `navigator.clipboard` | Mobile delivery of the report | Download link |
| Service Worker (vite-plugin-pwa) | Installable, fully offline | Page still works online |

## Workflow (input → process → output)

1. **Drop a `.docx`** (or tap to pick, or click "Try a sample").
2. **It is unzipped and every relevant part is walked in a Worker** — body, headers,
   footers, footnotes, endnotes, comments, settings and the document properties — while a
   determinate progress bar counts parts.
3. **You get a headline, a filterable finding list and a set of revealed photographs**,
   then `disclosure-report.html` (self-contained, printable), `findings.csv`, and a
   full-frame PNG per cropped image.

## Non-Goals

- **No cleaned `.docx`, ever.** Rewriting an OPC package means owning
  `[Content_Types].xml`, every `_rels` part and every relationship; one mistake is a Word
  repair dialog on somebody's contract, which is worse than the disclosure. docxray is
  strictly read-only and tells you the Word menu path instead.
- **No `.xlsx` and no `.pptx` in v1.** Different parts, different walkers, and the
  audience arrived with a Word file.
- **No verdict.** No "safe to send" badge, no risk score.
- **No chronology from revision-save identifiers.** The session count is a fact; the
  order is not.
- **No account, no cloud, no history.**

## Target Audience

A professional about to email an Office file outside their organisation: a lawyer at 11pm
sending a contract draft, an accountant sending a client report, an HR manager sending an
offer letter, a grants officer sending a submission. On a Mac or a Chromebook as often as
not — which is exactly the population Document Inspector does not exist for. Stressed,
in a hurry, and worried about the specific thing they cannot see.

## Style Direction

**Tone:** professional and calm — reassuring rather than alarming. A finding is a fact,
not an accusation.
**Colour palette:** warm paper white, near-black text, hairline rules, one ink-blue
accent. It should feel like a document tool, not a security scanner; the audience is not
technical and a dark terminal aesthetic would read as "this is not for me".
**UI density:** spacious.
**Dark/light theme:** light — consumer/professional audience per the factory's own table.
**Reference tools for feel:** Stripe's docs surface, Linear's settings pages.

## Technical Architecture

- **Stack:** Vite 7 + vanilla TypeScript. There is one linear flow and one result view;
  React would be overhead.
- **Key libraries:** `fflate` 0.8.3 — the only runtime dependency. No model, no CDN
  asset, no remote data.
- **Worker strategy:** one dedicated module Worker doing unzip, parse and every walk.
  Only findings cross back to the main thread; image bytes are transferred for decode.
- **Storage:** none, beyond a single `localStorage` preference key.

## Privacy & Trust Model

**Protected**
- The document is unzipped, parsed and rendered in the tab; there is no upload endpoint.
- Zero network requests while it works — verifiable in a network inspector.
- Nothing written to disk: no IndexedDB, no OPFS, no cookies.
- The file is opened read-only; there is no code path that writes a `.docx`.

**Not protected**
- The report contains the revealed content by design, and is as sensitive as its source.
- Anything typed into the feedback form, and only when Send is pressed.
- The document itself once sent — docxray reveals, it cannot remove.

**Trust surface**
- The static bundle on GitHub Pages and the TLS chain to it.
- The Cloudflare Web Analytics beacon (anonymous page views, no cookies).
- `feedback.benrichardson.dev`, only on an explicit Send.
- Nothing else.

## UX Required Surfaces

Drop zone with tap-to-pick and "Try a sample"; determinate per-part progress; event-log
drawer with an in-drawer `×` and Escape; How-It-Works modal; Privacy (threat model)
modal; About modal; glossary tooltips for `tracked change`, `resolved comment`, `hidden
text`, `crop`, `revision-save ID`, `content control`; keyboard Escape/Enter; sticky
footer with the benrichardson.dev and lab.benrichardson.dev links; report + CSV + PNG
delivery with Web Share where available.
