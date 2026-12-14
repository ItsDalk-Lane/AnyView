import { Plugin } from 'obsidian';

/**
 * Plugin entry point.
 *
 * This is a skeleton: only the lifecycle is wired up. File format handlers
 * and views will be registered from here later.
 */
export default class AnyViewPlugin extends Plugin {
	async onload() {
		// Register format handlers and views here.
	}

	onunload() {
		// Everything registered through the plugin helpers is cleaned up by Obsidian.
	}
}
