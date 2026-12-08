# Slide Flow

Slide Flow is a browser-based presentation editor with editable slide layouts, five coordinated themes, transitions, notes, and optional Groq-powered presentation drafting.

The public homepage is a static, search-friendly landing page. Open the editor from its **Open the editor** links. Chrome can install Slide Flow as an app using the included web manifest and branded icons.

Project files have been flattened into the repository root. The npm manifests were removed, so local npm commands and production builds are unavailable until they are restored.

## Groq AI

Open the **AI** panel and provide your own Groq API key. The key is stored in the browser's local storage and sent directly to Groq when you run an AI action. Do not use a personal key on a shared or untrusted computer.

## Deployment

Deployment is currently inactive: the Pages workflow is at the repository root as `pages.yml`, where GitHub Actions will not discover it. The npm manifests required to build the site were also removed.

The canonical URL, `robots.txt`, and XML sitemap are configured for `https://taraksh9123-droid.github.io/slideFlow-By-Taraksh/`. Update them and the web manifest if the published URL changes. After the site is public, verify the URL-prefix property in Google Search Console and submit `https://taraksh9123-droid.github.io/slideFlow-By-Taraksh/sitemap.xml`.

GitHub Pages project sites live under a repository path, so this repository cannot control the `github.io` host's root `/robots.txt`; submit the sitemap directly in Search Console. Google controls crawling, indexing, and search-result appearance, so these changes do not guarantee rankings or indexing.
