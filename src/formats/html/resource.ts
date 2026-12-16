import { AppError } from '../../core/contracts';

export type ResourceKind = 'image' | 'font' | 'style' | 'media' | 'other';

export type ResourceRequest = {
	key: string;
	kind: ResourceKind;
	spec: string;
	/** Vault path of the HTML or CSS file that declared the reference. */
	basePath: string;
	origin: string;
};

export type LoadedResource = {
	url: string;
	bytes: Uint8Array;
	type: string;
	remote: boolean;
};

export type ResourceFailure = { key: string; reason: string; category: string };

export type ResourceLimits = {
	maxItems: number;
	maxStyleBytes: number;
	maxImageBytes: number;
	maxFontBytes: number;
	maxMediaBytes: number;
	maxTotalBytes: number;
};

export type ResourceLoaderOptions = {
	allowRemote: boolean;
	readLocal: (path: string) => Promise<Uint8Array | null>;
	fetchImpl?: typeof fetch;
	limits?: Partial<ResourceLimits>;
	mobile?: boolean;
	signal?: AbortSignal;
};

const DEFAULT_LIMITS: ResourceLimits = {
	maxItems: 64,
	maxStyleBytes: 1024 * 1024,
	maxImageBytes: 8 * 1024 * 1024,
	maxFontBytes: 8 * 1024 * 1024,
	maxMediaBytes: 24 * 1024 * 1024,
	maxTotalBytes: 48 * 1024 * 1024,
};

const EXTENSIONS: Record<ResourceKind, readonly string[]> = {
	image: ['png', 'jpg', 'jpeg', 'webp', 'gif'],
	font: ['woff', 'woff2', 'ttf', 'otf'],
	style: ['css'],
	media: ['mp3', 'wav', 'ogg', 'm4a', 'aac', 'mp4', 'webm'],
	other: [],
};

const MIME: Record<string, string> = {
	png: 'image/png',
	jpg: 'image/jpeg',
	jpeg: 'image/jpeg',
	webp: 'image/webp',
	gif: 'image/gif',
	woff: 'font/woff',
	woff2: 'font/woff2',
	ttf: 'font/ttf',
	otf: 'font/otf',
	css: 'text/css',
	mp3: 'audio/mpeg',
	wav: 'audio/wav',
	ogg: 'audio/ogg',
	m4a: 'audio/mp4',
	aac: 'audio/aac',
	mp4: 'video/mp4',
	webm: 'video/webm',
};

function extensionOf(path: string): string {
	const name = path.split('/').pop() ?? path;
	const dot = name.lastIndexOf('.');
	return dot >= 0 ? name.slice(dot + 1).toLowerCase() : '';
}

function byteLengthLimit(kind: ResourceKind, limits: ResourceLimits): number {
	switch (kind) {
		case 'style': return limits.maxStyleBytes;
		case 'image': return limits.maxImageBytes;
		case 'font': return limits.maxFontBytes;
		case 'media': return limits.maxMediaBytes;
		default: return limits.maxImageBytes;
	}
}

function decodePercent(input: string): string {
	try {
		return decodeURIComponent(input);
	} catch {
		throw new AppError('resource-limit', '资源地址编码无效');
	}
}

/** Normalizes a vault-relative path and rejects escapes or hidden parts. */
export function resolveVaultRelative(basePath: string, spec: string): string {
	const clean = decodePercent(spec.split('#')[0]!.split('?')[0]!);
	if (clean.startsWith('/')) {
		return normalizeSegments(clean.slice(1));
	}
	const directory = basePath.includes('/') ? basePath.slice(0, basePath.lastIndexOf('/')) : '';
	return normalizeSegments(directory ? `${directory}/${clean}` : clean);
}

function normalizeSegments(input: string): string {
	const parts = input.split('/');
	const output: string[] = [];
	for (const part of parts) {
		if (part === '' || part === '.') continue;
		if (part === '..') {
			if (output.length === 0) throw new AppError('permission', '资源路径越出库根');
			output.pop();
			continue;
		}
		if (part.startsWith('.')) throw new AppError('permission', '资源不能来自隐藏目录');
		output.push(part);
	}
	if (output.length === 0) throw new AppError('permission', '资源路径为空');
	return output.join('/');
}

function isPrivateHost(hostname: string): boolean {
	const host = hostname.toLowerCase().replace(/^\[|\]$/g, '').replace(/\.$/, '');
	if (
		host === 'localhost' || host.endsWith('.localhost') ||
		host.endsWith('.local') || host.endsWith('.internal') ||
		host === 'ip6-localhost' || host === 'ip6-loopback' ||
		host === '::' || host === '::1'
	) return true;
	const ipv4 = host.match(/^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/);
	if (ipv4) {
		const octets = ipv4.slice(1).map(Number);
		if (octets.some((octet) => octet > 255)) return true;
		const [a = 0, b = 0, c = 0] = octets;
		if (a === 0) return true; // "this network" and unspecified
		if (a === 10) return true; // private
		if (a === 100 && b >= 64 && b <= 127) return true; // carrier-grade NAT
		if (a === 127) return true; // loopback
		if (a === 169 && b === 254) return true; // link-local
		if (a === 172 && b >= 16 && b <= 31) return true; // private
		if (a === 192 && b === 0 && c === 0) return true;
		if (a === 192 && b === 0 && c === 2) return true; // documentation
		if (a === 192 && b === 168) return true; // private
		if (a === 198 && (b === 18 || b === 19)) return true; // benchmarking
		if (a === 198 && b === 51 && c === 100) return true; // documentation
		if (a === 203 && b === 0 && c === 113) return true; // documentation
		if (a >= 224) return true; // multicast and reserved
		return false;
	}
	if (host.includes(':')) {
		// IPv6 loopback, unspecified, link-local, unique-local, multicast, documentation and IPv4-mapped forms.
		if (/^fe[89ab][0-9a-f]:/i.test(host)) return true;
		if (/^f[cd][0-9a-f]{0,2}:/i.test(host)) return true;
		if (/^ff[0-9a-f]{0,2}:/i.test(host)) return true;
		if (/^2001:db8:/i.test(host)) return true;
		if (/^::ffff:/i.test(host)) return true;
		if (/^::?$/.test(host)) return true;
		return false;
	}
	// A single-label host name is not a public address.
	if (!host.includes('.')) return true;
	return false;
}

export type SourceKind = 'local' | 'remote' | 'data';

export type ResolvedSource =
	| { kind: 'local'; path: string }
	| { kind: 'remote'; url: string }
	| { kind: 'data'; value: string };

/**
 * Loads only resources declared by the page, with byte limits, no credentials,
 * no referrer, no redirect following, and no filesystem fallback.
 */
export class ResourceLoader {
	readonly requests: ResourceRequest[] = [];
	readonly loaded = new Map<string, LoadedResource>();
	readonly failures = new Map<string, ResourceFailure>();
	private readonly keys = new Map<string, string>();
	private readonly limits: ResourceLimits;
	private readonly allowRemote: boolean;
	private readonly readLocalFn: (path: string) => Promise<Uint8Array | null>;
	private readonly fetchFn: typeof fetch;
	private readonly signal?: AbortSignal;
	private totalBytes = 0;
	private disposed = false;

	constructor(options: ResourceLoaderOptions) {
		this.allowRemote = options.allowRemote;
		this.readLocalFn = options.readLocal;
		this.fetchFn = options.fetchImpl ?? ((...args) => fetch(...args));
		this.limits = { ...DEFAULT_LIMITS, ...options.limits };
		if (options.mobile) this.limits.maxTotalBytes = Math.min(this.limits.maxTotalBytes, 20 * 1024 * 1024);
		this.signal = options.signal;
	}

	/** Registers a declared reference; identical references share one key. */
	register(kind: ResourceKind, spec: string, basePath: string, origin: string): string {
		if (this.requests.length >= this.limits.maxItems) {
			throw new AppError('resource-limit', `单页资源超过 ${this.limits.maxItems} 项`);
		}
		const normalized = `${kind}@${basePath}@${spec}`;
		const existing = this.keys.get(normalized);
		if (existing) return existing;
		const key = `r${this.requests.length}`;
		this.requests.push({ key, kind, spec, basePath, origin });
		this.keys.set(normalized, key);
		return key;
	}

	url(key: string): string | null {
		return this.loaded.get(key)?.url ?? null;
	}

	failure(key: string): ResourceFailure | null {
		return this.failures.get(key) ?? null;
	}

	async loadAll(): Promise<void> {
		for (const request of this.requests) {
			if (this.disposed) return;
			if (this.loaded.has(request.key) || this.failures.has(request.key)) continue;
			try {
				await this.loadOne(request);
			} catch (error) {
				this.failures.set(request.key, {
					key: request.key,
					reason: error instanceof Error ? error.message : String(error),
					category: error instanceof AppError ? error.code : 'resource-limit',
				});
			}
		}
	}

	resolve(request: ResourceRequest): ResolvedSource {
		const spec = request.spec.trim();
		if (!spec) throw new AppError('resource-limit', '资源地址为空');
		if (/^https:/i.test(request.basePath) && !/^[a-z][a-z0-9+.-]*:/i.test(spec) && !spec.startsWith('//')) {
			const resolved = new URL(spec, request.basePath).toString();
			if (!this.allowRemote) throw new AppError('resource-limit', 'HTTPS 静态资源开关未开启');
			let url: URL;
			try {
				url = new URL(resolved);
			} catch {
				throw new AppError('resource-limit', 'HTTPS 地址无效');
			}
			if (!/^https:$/.test(url.protocol) || url.username || url.password) {
				throw new AppError('resource-limit', '只允许无凭据的 HTTPS 地址');
			}
			if (isPrivateHost(url.hostname)) throw new AppError('resource-limit', '不允许回环或内网地址');
			if (url.port && url.port !== '443') throw new AppError('resource-limit', '只允许标准 HTTPS 端口');
			const remoteExtension = extensionOf(url.pathname);
			if (remoteExtension && !EXTENSIONS[request.kind].includes(remoteExtension)) {
				throw new AppError('resource-limit', `${remoteExtension} 不能作为${kindLabel(request.kind)}加载`);
			}
			return { kind: 'remote', url: url.toString() };
		}
		if (spec.startsWith('data:')) {
			if (request.kind !== 'image') throw new AppError('resource-limit', '只有图片允许 data 地址');
			return { kind: 'data', value: spec };
		}
		if (/^(blob|app|obsidian|file|http):/i.test(spec)) {
			throw new AppError('resource-limit', '不允许的协议');
		}
		if (/^https:/i.test(spec)) {
			if (!this.allowRemote) throw new AppError('resource-limit', 'HTTPS 静态资源开关未开启');
			let url: URL;
			try {
				url = new URL(spec);
			} catch {
				throw new AppError('resource-limit', 'HTTPS 地址无效');
			}
			if (url.username || url.password) throw new AppError('resource-limit', '地址不能包含凭据');
			if (isPrivateHost(url.hostname)) throw new AppError('resource-limit', '不允许回环或内网地址');
			if (url.port && url.port !== '443') throw new AppError('resource-limit', '只允许标准 HTTPS 端口');
			const remoteExtension = extensionOf(url.pathname);
			if (remoteExtension && !EXTENSIONS[request.kind].includes(remoteExtension)) {
				throw new AppError('resource-limit', `${remoteExtension} 不能作为${kindLabel(request.kind)}加载`);
			}
			return { kind: 'remote', url: url.toString() };
		}
		if (/^[a-z][a-z0-9+.-]*:/i.test(spec)) {
			throw new AppError('resource-limit', '未知或不允许的协议');
		}
		const path = resolveVaultRelative(request.basePath, spec);
		const extension = extensionOf(path);
		if (!EXTENSIONS[request.kind].includes(extension)) {
			throw new AppError('resource-limit', `${extension || '无扩展名'} 不能作为${kindLabel(request.kind)}加载`);
		}
		return { kind: 'local', path };
	}

	async loadText(spec: string, basePath: string, kind: ResourceKind = 'style'): Promise<{ text: string; basePath: string }> {
		const request: ResourceRequest = { key: 'css', kind, spec, basePath, origin: 'css' };
		const source = this.resolve(request);
		const limit = byteLengthLimit(kind, this.limits);
		if (source.kind === 'local') {
			const bytes = await this.readLocalFn(source.path);
			if (!bytes) throw new AppError('not-found', `库内资源不存在：${source.path}`);
			if (bytes.length > limit) throw new AppError('resource-limit', '样式表超过大小限制');
			return { text: new TextDecoder().decode(bytes), basePath: source.path };
		}
		if (source.kind === 'remote') {
			const bytes = await this.fetchRemote(source.url, kind, limit);
			return { text: new TextDecoder().decode(bytes), basePath: source.url };
		}
		throw new AppError('resource-limit', '样式表不能用 data 地址');
	}

	async loadOne(request: ResourceRequest): Promise<void> {
		const source = this.resolve(request);
		const limit = byteLengthLimit(request.kind, this.limits);
		let bytes: Uint8Array;
		let remote = false;
		if (source.kind === 'local') {
			const data = await this.readLocalFn(source.path);
			if (!data) throw new AppError('not-found', `库内资源不存在：${source.path}`);
			bytes = data;
		} else if (source.kind === 'data') {
			bytes = decodeDataImage(source.value, limit);
		} else {
			remote = true;
			bytes = await this.fetchRemote(source.url, request.kind, limit);
		}
		if (bytes.length > limit) throw new AppError('resource-limit', '资源超过单项大小限制');
		this.totalBytes += bytes.length;
		if (this.totalBytes > this.limits.maxTotalBytes) {
			throw new AppError('resource-limit', '页面资源总量超过限制');
		}
		if (request.kind === 'image') validateImageMagic(bytes);
		const type = mimeOf(request.kind, source.kind === 'local' ? source.path : request.spec);
		const blobBytes = new Uint8Array(bytes);
		const url = URL.createObjectURL(new Blob([blobBytes], { type }));
		this.loaded.set(request.key, { url, bytes, type, remote });
	}

	private async fetchRemote(url: string, kind: ResourceKind, limit: number): Promise<Uint8Array> {
		const response = await this.fetchFn(url, {
			method: 'GET',
			credentials: 'omit',
			referrerPolicy: 'no-referrer',
			redirect: 'error',
			signal: this.signal,
		});
		if (!response.ok) throw new AppError('resource-limit', `远端资源返回 ${response.status}`);
		const declaredType = (response.headers.get('content-type') ?? '').toLowerCase();
		if (!contentTypeMatches(declaredType, kind)) {
			throw new AppError('resource-limit', `资源类型 ${declaredType || '未知'} 与用途不符`);
		}
		if (!response.body) return new Uint8Array(await response.arrayBuffer());
		const reader = response.body.getReader();
		const chunks: Uint8Array[] = [];
		let total = 0;
		try {
			for (;;) {
				const { done, value } = await reader.read();
				if (done) break;
				total += value.length;
				if (total > limit) {
					await reader.cancel();
					throw new AppError('resource-limit', '远端资源超过大小限制');
				}
				chunks.push(value);
			}
		} finally {
			reader.releaseLock();
		}
		const joined = new Uint8Array(total);
		let offset = 0;
		for (const chunk of chunks) {
			joined.set(chunk, offset);
			offset += chunk.length;
		}
		return joined;
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		for (const resource of this.loaded.values()) URL.revokeObjectURL(resource.url);
		this.loaded.clear();
	}
}

function kindLabel(kind: ResourceKind): string {
	switch (kind) {
		case 'image': return '图片';
		case 'font': return '字体';
		case 'style': return '样式表';
		case 'media': return '音视频';
		default: return '资源';
	}
}

function contentTypeMatches(type: string, kind: ResourceKind): boolean {
	if (!type) return false;
	if (kind === 'image') return /^image\/(png|jpeg|gif|webp)/.test(type);
	if (kind === 'font') return /^font\/|^application\/(font|octet-stream|x-font)/.test(type);
	if (kind === 'style') return type.startsWith('text/css');
	if (kind === 'media') return type.startsWith('audio/') || type.startsWith('video/');
	return false;
}

function mimeOf(kind: ResourceKind, pathOrSpec: string): string {
	const extension = extensionOf(pathOrSpec.split('?')[0]!.split('#')[0]!);
	return MIME[extension] ?? (kind === 'style' ? 'text/css' : 'application/octet-stream');
}

export function validateImageMagic(bytes: Uint8Array): void {
	const png = bytes.length > 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47;
	const jpeg = bytes.length > 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
	const gif = bytes.length > 4 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46;
	const webp = bytes.length > 12 && bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
		bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50;
	if (!(png || jpeg || gif || webp)) {
		throw new AppError('resource-limit', '图片内容与扩展名不符');
	}
}

function decodeDataImage(spec: string, limit: number): Uint8Array {
	const comma = spec.indexOf(',');
	if (comma < 0) throw new AppError('resource-limit', 'data 图片格式无效');
	if (!/^data:image\/(png|jpeg|gif|webp);base64/i.test(spec.slice(0, comma))) {
		throw new AppError('resource-limit', 'data 图片类型不允许');
	}
	const encoded = spec.slice(comma + 1);
	if (encoded.length > limit * 2) throw new AppError('resource-limit', 'data 图片超过大小限制');
	let decoded: string;
	try {
		decoded = atob(encoded);
	} catch {
		throw new AppError('resource-limit', 'data 图片 Base64 无效');
	}
	const bytes = new Uint8Array(decoded.length);
	for (let i = 0; i < decoded.length; i++) bytes[i] = decoded.charCodeAt(i);
	validateImageMagic(bytes);
	return bytes;
}

/** Remote CSS is fetched through the same loader and then inlined. */

