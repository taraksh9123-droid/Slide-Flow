# Project Architecture

Slide Flow is a browser-based presentation editor built with vanilla JavaScript modules and Vite. Application source, styles, and static assets are all at the repository root.

- `index.html` and `landing.css`: static, search-friendly product homepage.
- `editor.html`: application entry point.
- `store.js`: presentation state, autosave, recovery, and undo/redo snapshots.
- `main.js`: UI shell, ribbon commands, canvas interactions, slideshow, and file workflows.
- `styles.css`: editor layout, themes, canvas, ribbon, backstage, and responsive styles.
- `public/`: icons, install manifest, social preview, `robots.txt`, and sitemap; Vite copies these static assets to the deployed site root.
- `vite.config.js`: configures the app build and writes production output to `dist/`.
- `package.json` and `package-lock.json`: define the Vite development and production build.
- `.github/workflows/pages.yml`: builds the site and deploys `dist/` to GitHub Pages.

The presentation model stores slide dimensions, theme, slides, objects, backgrounds, transitions, animations, notes, media data, and metadata.
