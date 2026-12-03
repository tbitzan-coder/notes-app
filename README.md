# Notes

A local-first, offline-capable notes and projects PWA.

## Current starter features
- Projects with up to 20 tabs each
- Rich Markdown-style editor with headings, emphasis, lists and blockquotes
- Tables, clickable links, image insertion and image paste support
- Local IndexedDB persistence
- Paper, Minimal, Dark and Forest themes
- English, German, French, Spanish, Italian, Dutch, Polish and Arabic UI
- Plain text and Markdown export
- PDF export through the browser print dialog
- Project PDF export
- JSON backup and restore
- PWA service worker for offline app-shell caching

## Privacy model
Notes and embedded images are stored in the browser's IndexedDB database on the current device. No account, app backend, analytics, telemetry, cloud sync, or remote image hosting is implemented. App code is served as static files. Browser storage can still be cleared by the user or operating system; use the built-in JSON backup regularly.

The first visit and installation require downloading the app files. After the app shell is cached, it can open offline. All npm packages are build-time dependencies and are bundled into the local build; no CDN fonts, analytics or runtime API calls are used.

## Run in GitHub Codespaces
```bash
npm install
npm run dev -- --host 0.0.0.0
```
Open the forwarded port 5173.

## Build
```bash
npm run build
```
The deployable static site is in `dist/`.

## GitHub Pages
For a repository named `notes-app`, use GitHub Actions to deploy the `dist` folder. This starter uses relative asset paths (`base: './'`) to support repository subpaths.

## Important limitations in this first starter
- PDF export uses the browser print dialog; choose "Save as PDF". This avoids sending note content to a PDF service.
- Arabic UI direction is supported, but full bidirectional editing and Arabic PDF typography need further device/browser testing.
- Markdown is represented by a rich-text editor; Markdown import/export is a first-pass implementation and should be tested against complex nested lists and tables.
- PPTX export is intentionally not included.
- This is a starter build, not a security audit. For sensitive material, protect the device itself and keep encrypted backups under your control.
