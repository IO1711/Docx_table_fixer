# Deployable JS Version

This folder contains a browser-only Vite app that previews a `.docx` file and
downloads a converted copy where every table is normalized to a plain
Word-style grid.

## Local development

```bash
cd deployable_js_version
npm install
npm run dev
```

## Production build

```bash
cd deployable_js_version
npm run build
```

The generated site is written to `dist/`.

## Netlify

Use these settings:

- Base directory: `deployable_js_version`
- Build command: `npm run build`
- Publish directory: `dist`

The app is fully client-side. Files are processed in the browser and are not
uploaded to a server.
