# DocuFlow 2.0

Browser-first document conversion workspace with local file processing.

## Highlights

- 29 document, PDF, and image tools.
- PDF page thumbnails, selection, and drag reordering.
- Reorderable input file lists for multi-document workflows.
- Batch conversion for supported PDF and Office converters, packaged as ZIP.
- PDF optimization modes:
  - **Lossless:** re-saves the PDF while preserving text and vector content; size reduction is not guaranteed.
  - **Balanced / Smallest:** rasterizes each page into JPEG-backed pages to reduce file size. Text in these modes is no longer selectable or searchable.
- Cooperative cancellation for supported processing loops.
- 100 MB maximum per file and 300 MB maximum per job.
- Account-scoped processing history with status and size metadata.
- Three navigation patterns inspired by React Bits:
  - **Pill Nav:** sliding active category indicator and rolling labels.
  - **Card Nav:** expandable category cards with direct shortcuts to common tools.
  - **Staggered Menu:** layered mobile navigation with staggered menu-item entrance.

## Navigation implementation

The navigation patterns are adapted to the existing HTML/CSS/vanilla JavaScript application. They do not add a React, GSAP, or other navigation runtime dependency. Responsive behavior, keyboard close via Escape, focusable controls, and reduced-motion support are included.

Design references:
- [React Bits Pill Nav](https://reactbits.dev/components/pill-nav)
- [React Bits Card Nav](https://reactbits.dev/components/card-nav)
- [React Bits Staggered Menu](https://reactbits.dev/components/staggered-menu)

## Privacy model

Document processing runs in the user's browser. The processing-history feature stores metadata only: tool, file count, total input/output sizes, status, duration, and timestamp. Original file contents and filenames are not uploaded to the history database.

Google sign-in is declared but requires the project owner to complete the Google OAuth setup with a verified custom domain and Google OAuth client credentials in Hatchable. The hosted Hatchable login page remains available for the configured email sign-in flow.

## Hosted app

https://docuflow-document.hatchable.site

## Project files

- `public/index.html` — application markup
- `public/styles.css` — application styles and animations
- `public/app.js` — browser processing and UI interactions
- `api/history.js` — authenticated processing-history API
- `migrations/0001_create_document_jobs.sql` — processing-history table
- `hatchable.toml` — authentication and row-access configuration

## Notes

Conversion fidelity depends on the source document and the selected tool. PDF-to-Word and PDF-to-Excel are text-extraction workflows rather than full layout-preserving Office conversions. PowerPoint-to-PDF reconstructs slide text and does not reproduce every original visual element.
