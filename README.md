# Slide Flow

Slide Flow is a browser-based presentation editor with editable slide layouts, five coordinated themes, transitions, notes, and optional Groq-powered presentation drafting.

The public homepage is a static, search-friendly landing page. Open the editor from its **Open the editor** links. Chrome can install Slide Flow as an app using the included web manifest and branded icons.

## Development

Requires Node.js 20 or newer. Run `npm ci` to install the locked dependencies, `npm run dev` to start the local server, and `npm run build` to create the production site in `dist/`.

## Groq AI

Open the **AI** panel and provide your own Groq API key. The key is stored in the browser's local storage and sent directly to Groq when you run an AI action. Do not use a personal key on a shared or untrusted computer.

## Deployment

GitHub Pages deploys from the `main` branch through `.github/workflows/pages.yml`. The workflow installs locked dependencies and builds the site before publishing `dist/`.

The canonical URL, `robots.txt`, sitemap, and web manifest are configured for `https://taraksh9123-droid.github.io/Slide-Flow/`. Update them if the published URL changes. After the site is public, verify the URL-prefix property in Google Search Console and submit `https://taraksh9123-droid.github.io/Slide-Flow/sitemap.xml`.

GitHub Pages project sites live under a repository path, so this repository cannot control the `github.io` host's root `/robots.txt`; submit the sitemap directly in Search Console. Google controls crawling, indexing, and search-result appearance, so these changes do not guarantee rankings or indexing.
