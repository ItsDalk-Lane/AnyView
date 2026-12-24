# AnyView

An early scaffold for a file viewer in Obsidian. No file formats are supported yet.

> **Status (0.0.2):** skeleton only. The plugin currently registers no file formats and contains no rendering logic. If you depend on the features of 1.0.x, you can keep using your already-installed version. See the [1.0.2 release](https://github.com/ItsDalk-Lane/AnyView/releases/tag/1.0.2) for the previous feature build.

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
