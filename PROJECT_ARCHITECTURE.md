# Project Architecture

Slide Flow is a browser-based presentation editor built with vanilla JavaScript modules and Vite. Application source, styles, and static assets are all at the repository root.

- `index.html` and `landing.css`: static, search-friendly product homepage.
- `editor.html`: application entry point.
- `store.js`: presentation state, autosave, recovery, and undo/redo snapshots.
- `main.js`: UI shell, ribbon commands, canvas interactions, slideshow, and file workflows.
- `styles.css`: editor layout, themes, canvas, ribbon, backstage, and responsive styles.
- Root-level image, manifest, robots, and sitemap files: static assets and search metadata.
- `vite.config.js`: configures the app build and writes production output to `dist/`.
- `pages.yml`: formerly `.github/workflows/pages.yml`; GitHub Actions will not discover it at the repository root.

The presentation model stores slide dimensions, theme, slides, objects, backgrounds, transitions, animations, notes, media data, and metadata.
