# AnyView

An Obsidian plugin that opens and renders common file formats — TXT, DOCX, PDF, PPTX, HTML and more — directly inside the app.

> **Status:** skeleton only. The plugin currently registers no file formats and contains no rendering logic.

## Requirements

- Obsidian 1.15.1 or newer (`minAppVersion` in `manifest.json`)
- Node.js 18 or newer

## Development

```bash
npm install
npm run dev
```

`npm run dev` watches `src/` and rebuilds on every save. After each successful build, the output (`main.js`, `manifest.json`, `styles.css`) is copied automatically into the plugin folder configured in `.deploy-target` (or the `ANYVIEW_VAULT_PLUGIN_DIR` environment variable), so no manual sync is needed. Reload Obsidian — or use a hot-reload plugin — to pick up the new bundle.

## Production build

```bash
npm run build
```

Runs `tsc` for type checking, then produces a minified `main.js` and deploys it to the same target.

## Releasing

```bash
npm version patch    # or minor / major
git push --follow-tags
```

Pushing the tag triggers the release workflow, which builds the bundle and creates a GitHub release (draft) with `main.js`, `manifest.json` and `styles.css`.

Tag signing: `npm version` creates a signed tag because `sign-git-tag` is enabled in `.npmrc`. This repository's local Git config sets `tag.gpgSign=false` so plain lightweight tags (`git tag 1.2.3`) work even when tag signing is enabled globally; to create a signed tag manually, use `git tag -s -m "1.2.3" 1.2.3`.

## Project layout

```text
manifest.json        Plugin manifest (id: anyview)
src/main.ts          Plugin entry point — lifecycle only
styles.css           Stylesheet shipped with the plugin
esbuild.config.mjs   Build configuration and vault auto-deploy
version-bump.mjs     Version bumping helper for releases
versions.json        Plugin version → minimum Obsidian version
```

## Naming

- Plugin ID: `anyview` (must stay stable after publishing)
- Display name: `AnyView`
