# office-assets

The premium templates and fonts of Ziziyi Office, served from their own domain.
`manifest.json` lists them. The website reads it at run time
(`website/src/utils/premium-manifest.ts`), so adding one needs no website build.

| Folder | What | License |
| --- | --- | --- |
| `public/templates/v1/` | 25 templates in English and Chinese, with previews | Our own work, made by `scripts/`. No third-party images or fonts inside |
| `public/fonts/v1/` | 12 font families, unchanged from [google/fonts](https://github.com/google/fonts) | SIL Open Font License 1.1, one `*-OFL.txt` per family |

The Open Font License lets the fonts be part of a paid plan. It does not let
them be sold by themselves, or be locked with DRM: keep the license files next
to them, and let people keep the fonts they installed.

## Build

```sh
pip install python-pptx python-docx openpyxl
python scripts/build_templates.py   # templates
python scripts/fetch_fonts.py       # fonts, from a fixed commit
```

`manifest.json` is the one to edit. `scripts/build_manifests.py` checks it against
the files and writes a copy for each site into `public/`, with its CORS rule in
`public/_headers` (one exact origin fits there, no `*.ziziyi.com`). Sites are
listed at the top of that script; the website asks for
`manifest.<first part of its domain>.json`, so a new one needs no change there.

Its lists are what the website shows, in that order: move a line to move a
template or font (fonts are grouped by script first, the visitor's own on top).

- The website's own are only named, and those not listed come last:
  - a template by its `url` there, starting with `/`: `{"url": "/files/Name.pptx"}`.
    `name` (`en`, `zh` or both) and `category` are optional, shown in place of the website's.
  - a font by its `id`: `{"id": "selawik"}`. `localName` is optional, likewise.
- The ones here are described in full, with addresses relative to `public/`:
  - a template: `url` (`{lang}` stands for `en` and `zh`; its preview has the same
    name, as `.jpg`), `category`, `name`.
  - a font: `id` (kept with the installed files: never change it), `family`,
    `script`, `files`, `license`, `source`; optional `localName`, `aliases`, `substitutes`.
  - `"premium": true` for members only; free without it.
- `category` is one of `TEMPLATE_CATEGORIES` in the website's `src/utils/templates.ts`,
  which has their names in every language.

Then build the manifests and deploy; the website needs no build. Without this
domain, it shows its own templates and fonts only.

To add one: write it in `scripts/`, add a preview, list it in
`manifest.json`, and run `python scripts/build_manifests.py`. The website
skips types it doesn't know. Browsers
see a new list within about 5 minutes.

The previews (`*.jpg`) are captures of the templates in the editor.

Once deployed, the files in a `v1` folder must not change (they are cached for
a year): put changes in a `v2` folder and point `manifest.json` at it.

## Deploy

```sh
python scripts/build_manifests.py
npx wrangler deploy   # Cloudflare Workers static assets, 25 MiB per file at most
```

The domain is https://office-assets.ziziyi.com. Then build the website with
`VITE_PREMIUM_ASSETS` set to it
(`website/.env.example` lists the other settings).
