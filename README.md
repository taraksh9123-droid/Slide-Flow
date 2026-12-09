# Slide Flow

Slide Flow is a browser-based presentation editor with editable slide layouts, five coordinated themes, transitions, notes, and optional Groq-powered presentation drafting.

The public homepage is a static, search-friendly landing page. Open the editor from its **Open the editor** links. Chrome can install Slide Flow as an app using the included web manifest and branded icons.

## Development

Requires Node.js 20 or newer. Run `npm ci` to install the locked dependencies, `npm run dev` to start the local server, and `npm run build` to create the production site in `dist/`.

## Groq AI

The assistant sends requests through a Cloudflare Worker; the Groq API key is stored as a Worker secret, not in visitors' browsers. It uses GPT-OSS 120B by default, with GPT-OSS 20B as a faster option. Web research is enabled by default for generation, outlines, and speaker notes. Deck generation researches first, then creates the required JSON in a separate request.

### Deploy the AI Worker

The Worker URL is `https://powerflow.tarakshchoudhary.workers.dev`. Its accepted browser origins are configured in `worker/wrangler.toml`:

- `https://taraksh9123-droid.github.io` (published app)
- `http://localhost:5173` and `http://127.0.0.1:5173` (Vite development server)
- `http://localhost:4173` and `http://127.0.0.1:4173` (Vite preview server)

In the Cloudflare dashboard, open **Workers & Pages** > **powerflow** > **Settings** > **Variables and Secrets**. Add `GROQ_API_KEY` as an encrypted **Secret** using your Groq API key; never add it as a plaintext variable or commit it to the repository. If deploying without the checked-in Wrangler config, also add `ALLOWED_ORIGINS` as a **Text** variable with the comma-separated origins listed above. Save and deploy the Worker.

To deploy the checked-in Worker implementation from VS Code instead, run `npx wrangler login`, then from the repository root run `npx wrangler secret put GROQ_API_KEY --config worker/wrangler.toml` and `npx wrangler deploy --config worker/wrangler.toml`. The Wrangler config already includes `ALLOWED_ORIGINS`.

The app defaults to the Worker URL above. Set `VITE_GROQ_WORKER_URL` locally or the GitHub Actions variable `GROQ_WORKER_URL` only if you use a different Worker URL. If the site is served from another domain, update `ALLOWED_ORIGINS` in `worker/wrangler.toml` and redeploy.

The Worker accepts requests only from the configured browser origins and limits models and request shapes. Origin checks are not user authentication; before sharing the app publicly, configure a Cloudflare rate-limiting rule for the Worker to limit abuse and unexpected Groq usage.

## Deployment

GitHub Pages deploys from the `main` branch through `.github/workflows/pages.yml`. The workflow installs locked dependencies and builds the site before publishing `dist/`.

The canonical URL, `robots.txt`, sitemap, and web manifest are configured for `https://taraksh9123-droid.github.io/Slide-Flow/`. Update them if the published URL changes. After the site is public, verify the URL-prefix property in Google Search Console and submit `https://taraksh9123-droid.github.io/Slide-Flow/sitemap.xml`.

GitHub Pages project sites live under a repository path, so this repository cannot control the `github.io` host's root `/robots.txt`; submit the sitemap directly in Search Console. Google controls crawling, indexing, and search-result appearance, so these changes do not guarantee rankings or indexing.
