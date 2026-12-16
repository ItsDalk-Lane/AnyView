import { PluginSettingTab, type App, type SettingDefinitionItem, type SettingDefinitionGroup } from 'obsidian';
import type AnyViewPlugin from '../main';
import type { Format } from '../core/contracts';
import { formatLabel } from '../core/formats';

export type AnyViewSettings = {
	version: 1;
	enabled: Record<Format, boolean>;
	autoSave: boolean;
	textWrap: boolean;
	defaultEmbedHeight: number;
	allowHttpsResources: boolean;
	recoveryEnabled: boolean;
};

export const DEFAULT_SETTINGS: AnyViewSettings = {
	version: 1,
	enabled: {
		text: true,
		html: true,
		csv: true,
		docx: true,
		xlsx: true,
		pptx: true,
		pdf: true,
	},
	autoSave: true,
	textWrap: true,
	defaultEmbedHeight: 420,
	allowHttpsResources: false,
	recoveryEnabled: true,
};

const FORMAT_HELP: Record<Format, string> = {
	text: 'TXT、日志与代码文件。支持编辑、查找替换与编码处理；代码只按文本显示，不执行也不提供 IDE 功能。',
	html: 'HTML 源码编辑与静态沙箱预览。内联脚本与外部脚本均不执行，远程静态资源默认关闭。',
	csv: '按单元格查看与编辑，并保留未修改字段的原始字节。',
	docx: 'Word 文档只读预览：支持段落、标题、列表、表格、图片、页眉页脚基础显示，不能编辑或保存。',
	xlsx: 'Excel 工作簿只读预览：支持工作表切换、单元格值与缓存公式结果、基础格式，不能编辑或重算。',
	pptx: 'PowerPoint 演示只读预览：支持按页查看、文本、图片与基础形状布局，不播放动画，不能编辑或导出。',
	pdf: 'PDF 由 Obsidian 原生阅读器打开，当前版本仅支持只读阅读；AnyView 不接管、不修改 PDF。',
};

function clampHeight(value: number): number {
	if (!Number.isFinite(value)) return DEFAULT_SETTINGS.defaultEmbedHeight;
	return Math.min(1200, Math.max(120, Math.round(value)));
}

/** Validates persisted data; unknown or out-of-range values fall back safely. */
export function normalizeSettings(raw: unknown): AnyViewSettings {
	if (!raw || typeof raw !== 'object') return structuredClone(DEFAULT_SETTINGS);
	const input = raw as Partial<AnyViewSettings> & { enabled?: Partial<Record<Format, unknown>> };
	const enabled = structuredClone(DEFAULT_SETTINGS.enabled);
	if (input.enabled && typeof input.enabled === 'object') {
		for (const key of Object.keys(enabled) as Format[]) {
			if (typeof input.enabled[key] === 'boolean') enabled[key] = input.enabled[key];
		}
	}
	return {
		version: 1,
		enabled,
		autoSave: typeof input.autoSave === 'boolean' ? input.autoSave : DEFAULT_SETTINGS.autoSave,
		textWrap: typeof input.textWrap === 'boolean' ? input.textWrap : DEFAULT_SETTINGS.textWrap,
		defaultEmbedHeight: clampHeight(
			typeof input.defaultEmbedHeight === 'number'
				? input.defaultEmbedHeight
				: DEFAULT_SETTINGS.defaultEmbedHeight,
		),
		allowHttpsResources:
			typeof input.allowHttpsResources === 'boolean'
				? input.allowHttpsResources
				: DEFAULT_SETTINGS.allowHttpsResources,
		recoveryEnabled:
			typeof input.recoveryEnabled === 'boolean'
				? input.recoveryEnabled
				: DEFAULT_SETTINGS.recoveryEnabled,
	};
}

export function settingsKey(key: string): { key: string; format?: Format } {
	if (key.startsWith('enabled.')) {
		return { key, format: key.slice('enabled.'.length) as Format };
	}
	return { key };
}

export class AnyViewSettingTab extends PluginSettingTab {
	constructor(app: App, private readonly plugin: AnyViewPlugin) {
		super(app, plugin);
	}

	override getControlValue(key: string): unknown {
		const parsed = settingsKey(key);
		if (parsed.format) return this.plugin.settings.enabled[parsed.format];
		switch (parsed.key) {
			case 'autoSave': return this.plugin.settings.autoSave;
			case 'textWrap': return this.plugin.settings.textWrap;
			case 'defaultEmbedHeight': return this.plugin.settings.defaultEmbedHeight;
			case 'allowHttpsResources': return this.plugin.settings.allowHttpsResources;
			case 'recoveryEnabled': return this.plugin.settings.recoveryEnabled;
			default: return undefined;
		}
	}

	override async setControlValue(key: string, value: unknown): Promise<void> {
		const parsed = settingsKey(key);
		if (parsed.format) {
			if (typeof value !== 'boolean') return;
			this.plugin.settings.enabled[parsed.format] = value;
		} else if (key === 'autoSave' && typeof value === 'boolean') {
			this.plugin.settings.autoSave = value;
		} else if (key === 'textWrap' && typeof value === 'boolean') {
			this.plugin.settings.textWrap = value;
		} else if (key === 'defaultEmbedHeight' && typeof value === 'number') {
			this.plugin.settings.defaultEmbedHeight = clampHeight(value);
		} else if (key === 'allowHttpsResources' && typeof value === 'boolean') {
			this.plugin.settings.allowHttpsResources = value;
		} else if (key === 'recoveryEnabled' && typeof value === 'boolean') {
			this.plugin.settings.recoveryEnabled = value;
		} else {
			return;
		}
		await this.plugin.saveSettings();
		this.update?.();
	}

	override getSettingDefinitions(): SettingDefinitionItem<string>[] {
		const formatGroup: SettingDefinitionGroup<string> = {
			type: 'group',
			heading: '启用的格式',
			items: (Object.keys(this.plugin.settings.enabled) as Format[]).map((format) => ({
				name: formatLabel(format),
				desc: format === 'pdf'
					? FORMAT_HELP[format]
					: `${FORMAT_HELP[format]} 切换后需要重新加载插件。`,
				control: { type: 'toggle' as const, key: `enabled.${format}` },
			})),
		};
		return [
			formatGroup,
			{
				type: 'group',
				heading: '可编辑格式的保存',
				items: [
					{
						name: '自动保存',
						desc: '仅适用于文本、代码、CSV 与 HTML 的可编辑视图；Office 与 PDF 只读预览不会写入文件。关闭后仍会保留本地恢复稿。',
						control: { type: 'toggle' as const, key: 'autoSave' },
					},
					{
						name: '文本自动换行',
						desc: '纯文本默认换行；代码文件在编辑器内仍可单独切换。',
						control: { type: 'toggle' as const, key: 'textWrap' },
					},
					{
						name: '本地恢复稿',
						desc: '仅用于可编辑格式，在设备本地保存待保存候选与写入前副本；只读格式不会生成恢复稿。清除应用数据可能删除它们。',
						control: { type: 'toggle' as const, key: 'recoveryEnabled' },
					},
					],
			},
			{
				type: 'group',
				heading: '预览',
				items: [
					{
						name: '默认嵌入高度',
						desc: '笔记内只读预览的初始高度，单位为 CSS 像素。手机默认 300。',
						control: {
							type: 'number' as const,
							key: 'defaultEmbedHeight',
							min: 120,
							max: 1200,
							step: 10,
						},
					},
					{
						name: '允许 HTTPS 静态资源',
						desc: '默认关闭。开启后 HTML 预览可加载页面声明的 HTTPS 图片、样式、字体与音视频；只取静态资源，任何脚本都不会执行。远端服务器能看到资源请求与网络地址；其他格式不发起网络请求。',
						control: { type: 'toggle' as const, key: 'allowHttpsResources' },
					},
				],
			},
			{
				name: '清除恢复记录',
				desc: '删除本库在本机保存的全部恢复稿。只应在确认没有未保存工作后使用。',
				action: () => {
					void this.plugin.clearRecoveryRecords();
				},
			},
			{
				name: '格式注册情况',
				desc: this.plugin.registrationReport(),
			},
		];
	}
}
