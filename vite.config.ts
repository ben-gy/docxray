// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 Ben Richardson <hi@ben.gy>
// Additional terms apply under AGPL-3.0 section 7(b) — see ADDITIONAL-TERMS.md

import { defineConfig } from 'vitest/config';
import { VitePWA } from 'vite-plugin-pwa';

export default defineConfig({
  base: '/',
  build: {
    target: 'es2022',
    sourcemap: true,
  },
  esbuild: {
    // docxray reads contracts, board packs and HR files. A stray debug line
    // would print their contents to the console, where a screen-share or a
    // support screenshot picks it up. `drop` removes every console.* and
    // debugger; a build gate over dist/ then asserts none survived, which is
    // what catches one added after this line was written.
    drop: ['console', 'debugger'],
  },
  worker: {
    format: 'es',
  },
  plugins: [
    VitePWA({
      registerType: 'autoUpdate',
      includeAssets: ['favicon.svg', 'apple-touch-icon.png', 'robots.txt', 'sitemap.xml'],
      workbox: {
        // `docx` is here for the sample. "Try a sample" is the only zero-friction
        // way in, and a tool that claims to work offline whose sample 404s
        // offline is not making that claim.
        globPatterns: ['**/*.{js,css,html,svg,png,ico,txt,xml,json,docx}'],
        globIgnores: ['**/*.map'],
        maximumFileSizeToCacheInBytes: 4 * 1024 * 1024,
        // NO runtimeCaching. workbox-expiration pulls IndexedDB into the bundle,
        // which would falsify the "nothing is written to disk" line in the
        // threat model. A build gate over dist/**/*.js asserts it stayed out —
        // dist/** and not dist/assets/**, because generateSW emits sw.js and
        // workbox-<hash>.js at the dist ROOT.
      },
      manifest: {
        id: '/',
        name: 'docxray — see what is still hiding in a Word file',
        short_name: 'docxray',
        description:
          'Reveal the tracked changes, comments, hidden text and cropped-away photographs still inside a .docx before you email it. Runs entirely in your browser.',
        start_url: '/',
        scope: '/',
        display: 'standalone',
        theme_color: '#2b50c8',
        background_color: '#fbfaf8',
        categories: ['productivity', 'business', 'utilities'],
        icons: [
          { src: '/icon-192.png', sizes: '192x192', type: 'image/png', purpose: 'any' },
          { src: '/icon-512.png', sizes: '512x512', type: 'image/png', purpose: 'any' },
          { src: '/icon-maskable-512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
          { src: '/apple-touch-icon.png', sizes: '180x180', type: 'image/png', purpose: 'any' },
          { src: '/favicon.svg', sizes: 'any', type: 'image/svg+xml', purpose: 'any' },
        ],
      },
    }),
  ],
  test: {
    // Every engine module is a pure function over strings and typed arrays, and
    // the .docx fixtures are built in-process with fflate, so the suite runs in
    // Node with no DOM and no Word.
    environment: 'node',
    globals: true,
    testTimeout: 30_000,
  },
});
