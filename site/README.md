# TheoryCashing website

This directory contains the static TheoryCashing landing page. It has no build
step, framework, analytics, third-party fonts, or runtime dependencies.

## Local preview

Serve this directory with any static HTTP server. For example, from the
repository root:

```powershell
py -m http.server 4173 --directory site
```

Then open `http://127.0.0.1:4173/`.

## Deployment

The repository workflow at `.github/workflows/pages.yml` publishes this
directory to GitHub Pages after a change to `site/` reaches `main`. It can also
be started manually from the repository's Actions page.

After the first deployment, configure:

- `theorycashing.com` as the canonical hostname
- `www.theorycashing.com` to redirect to `https://theorycashing.com/`
- HTTPS for both hostnames

The page currently links to the future `mjnbrn/TheoryCashing` GitHub repository
and its latest release. Those links will become live as part of the public
repository rename and v1.1.0 release cutover.
