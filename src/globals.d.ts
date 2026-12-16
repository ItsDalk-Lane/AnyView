declare const __ANYVIEW_LINKEDOM_BUNDLE__: string;

/** Installed by the build banner before Office package code runs. */
interface Window {
	__anyview_lookup_asset: ((key: string) => string) | undefined;
}

declare module 'virtual:html-worker' {
	const source: string;
	export default source;
}

declare module '*.css' {
	const text: string;
	export default text;
}

declare module 'virtual:office-assets' {
	const manifest: {
		workers: Record<string, string>;
		workerKeys: Record<string, string>;
		assets: Record<string, { path: string; mime: string }>;
		css: string;
	};
	export default manifest;
}

declare module 'virtual:pdf-edit-worker' {
	const source: string;
	export default source;
}
