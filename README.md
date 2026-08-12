# docxray

**See what is still hiding inside a Word file before you email it.**

Live: https://docxray.benrichardson.dev

---

## what it is

A Word document remembers more than it shows you. The clause somebody deleted is still in
there with their name on it. So is the comment marked resolved, the paragraph formatted as
hidden, the matter number your document system stamped into a custom property, and — the one
almost nobody knows about — the whole of every photograph that was cropped, because cropping
in Word hides pixels rather than removing them.

docxray opens a `.docx` in your browser tab and shows you all of it in one pass: every
tracked change with its author and date, every comment thread including the resolved ones,
hidden and unreadable text, cropped photographs redrawn whole with the visible area outlined,
the document properties, the commenter directory, the embedded files, and the paths the file
points at.

Word can show you most of this if you know where to look — the Reviewing Pane for changes and
comments, the Crop tool one picture at a time, Preferences for hidden text, Backstage for
metadata. Word's one-click **Document Inspector**, which does it in a single pass, is Windows
only: Microsoft's own documentation says Word for Mac "doesn't have a document inspector" and
that inspecting a document "isn't currently possible in Word for the web". And even the
Windows one removes without ever showing you what it is about to remove.

docxray is the single pass, on any platform, showing rather than removing. It is
**strictly read-only** — it never rewrites your document.

## how it works

A `.docx` is a ZIP of XML parts wired together by relationship parts, so no rendering engine
is involved. The file is read as data:

```
file  ──▶  ZIP (fflate, XML parts only)
           │
           ├─▶ relationship graph ──▶ which parts exist and what they point at
           │
           └─▶ first-party namespace-aware XML reader (in a Worker)
                     │
                     ├─ tracked changes    w:ins / w:del / w:moveFrom / w:moveTo  (+ w:delText)
                     ├─ formatting changes w:rPrChange / w:pPrChange / ...
                     ├─ comments           comments.xml  +  commentsExtended.xml (threads, resolved)
                     ├─ hidden text        w:vanish through the style cascade
                     ├─ unreadable text    WCAG contrast against the real background
                     ├─ cropped pictures   a:srcRect (DrawingML) and v:imagedata (VML)
                     ├─ properties         core.xml / app.xml / custom.xml / settings.xml
                     └─ links and fields   external relationship targets, field instructions
                                │
                                ▼
                  createImageBitmap + canvas ──▶ each photograph drawn WHOLE,
                                                 visible rectangle outlined
```

Parts scanned are found through the relationship graph rather than by filename, so headers,
footers, footnotes, endnotes, the comments themselves and the **glossary document** (a
complete second WordprocessingML document holding building blocks and AutoText, which almost
nothing scans) are all covered.

### the crop arithmetic

`a:srcRect`'s four values are **insets**, not coordinates: `l="25000"` means "cut 25% off the
left edge", in thousandths of a percent. Given the media file's real pixel size:

```
x0 = l·W    y0 = t·H    x1 = (1−r)·W    y1 = (1−b)·H
ratio = (W·H) / ((x1−x0)·(y1−y0))
```

A 4000×3000 photo with `l=25000 t=10000 r=0 b=40000` shows 3000×1500 of 12,000,000 pixels —
**2.67× more photograph is stored than was displayed**. Negative values are outsets (padding)
and are clamped; a crop that leaves nothing visible is reported rather than divided by.

VML expresses the same thing as plain fractions (`cropleft="0.25"`), a different unit system
for the identical idea — reading one with the other's scale is off by four orders of magnitude
and shows up as no crop at all.

## browser APIs used

- **fflate** — the OPC ZIP. Only the XML and `.rels` parts are extracted up front; media is
  extracted one entry at a time and only for pictures that actually carry a crop.
- **Web Worker (module)** — every parse and walk. A 300-page board pack is several megabytes
  of `document.xml`, and parsing that on the main thread freezes the tab.
- **First-party XML reader** — `DOMParser` is `[Exposed=Window]` in the HTML Standard, so it
  does not exist in a dedicated worker in any engine. Everything resolves by **namespace URI**,
  never by prefix, because `w:` is a convention rather than a name.
- **createImageBitmap** with `imageOrientation: 'none'` — the default applies EXIF rotation
  and hands back a bitmap whose axes no longer match the pixel grid `a:srcRect` addresses.
- **Canvas 2D** — the reveal, and the PNG export of it.
- **Service Worker** (vite-plugin-pwa) — installable, fully offline.

## security / privacy model

**Protected**
- The document is unzipped, parsed and rendered in the tab. There is no upload endpoint, and
  no network request is made while it works — verifiable in a network inspector.
- Nothing is written to disk: no IndexedDB, no Origin Private File System, no cookies. One
  `localStorage` key holds a display preference.
- The file is opened read-only. There is no code path that writes a `.docx`, and a build gate
  asserts `zipSync` never reaches the bundle.

**Not protected**
- The report contains the revealed content by design, and is exactly as sensitive as the
  document it came from.
- Anything typed into the feedback form, and only when Send is pressed.
- The document once you send it. docxray reveals; removing is a step you take in Word.

**Trust model**
- The static bundle on GitHub Pages and the TLS chain to it.
- A Cloudflare Web Analytics beacon (anonymous page views, no cookies, no fingerprinting).
- `feedback.benrichardson.dev`, only on an explicit Send.
- Nothing else. No model, no CDN asset, no remote data file.

**What it refuses to tell you**
- Whether a document is safe to send. That depends on who is receiving it and what was agreed.
- The order the document was edited in. Word allocates revision-save identifiers at random and
  stores them sorted, so any timeline would be invented. The count is reported; the order never
  is.
- That a file with no findings is clean — some producers do not write some of these records at
  all, which is reported as "not recorded" rather than as "none".

## stack

- Vite 7 + vanilla TypeScript
- `fflate` — the only runtime dependency
- Vitest, 116 tests
- GitHub Pages, deployed by GitHub Actions

No cookies, no fingerprinting, no third-party fonts. Anonymous, cookie-less page-view counts
via Cloudflare Web Analytics — no personal data, no cross-site tracking.

## local development

```bash
npm install
npm run dev      # vite dev server on :5173
npm test         # run the vitest suite
npm run sample   # regenerate public/samples/contract-draft.docx
npm run build    # produce dist/ for deploy
npm run preview  # serve dist/ locally
npm run notices  # rebuild THIRD-PARTY-NOTICES.md from the bundled packages
```

The sample contract is fictional and generated by `scripts/build-sample.mjs` — the company,
the people, the clauses and the photographs are all invented, and it is built to fire every
finding on the first click.

## deploying

A push to `main` triggers `.github/workflows/deploy.yml`, which builds, runs the tests
(several of which are gates over `dist/`, which is why the build runs first) and deploys to
GitHub Pages. The custom domain is set via `public/CNAME` — point a `CNAME` DNS record for
`docxray.benrichardson.dev` at `ben-gy.github.io`.

## license

[GNU Affero General Public License v3.0 or later](./LICENSE), with an attribution
requirement added under section 7(b) — see [ADDITIONAL-TERMS.md](./ADDITIONAL-TERMS.md).

In short: you may run, modify, redistribute and even sell this, but if you distribute it — or
run a modified version where other people can reach it — you have to publish your source under
the same licence and keep the attribution. A separate commercial licence without those
obligations is available on request: <hi@ben.gy>.

Third-party components keep their own licences — see
[THIRD-PARTY-NOTICES.md](./THIRD-PARTY-NOTICES.md).
