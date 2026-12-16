/**
 * Isolated HTML script runtime. The worker's native global scope never
 * executes document code: all page scripts run inside a QuickJS virtual
 * machine whose DOM is provided by a bundled LinkeDOM build.
 */
import variant from '@jitl/quickjs-singlefile-cjs-release-sync';
import { newQuickJSWASMModuleFromVariant, type QuickJSContext, type QuickJSRuntime } from 'quickjs-emscripten-core';
import type { EventBinding, ScriptSource, SafeDocument } from '../formats/html/sanitizer';

type InitMessage = {
	type: 'init';
	requestId?: number;
	doc: Pick<SafeDocument, 'nodes'>;
	scripts: ScriptSource[];
	handlers: EventBinding[];
	memoryBytes: number;
	stackBytes: number;
	execMs: number;
	meta: { path: string };
};

type EventMessage = {
	type: 'event';
	requestId?: number;
	event: { id: number; type: string; [key: string]: unknown };
};

type StopMessage = { type: 'stop' };

type Incoming = InitMessage | EventMessage | StopMessage;

type Diagnostics = string[];

const LINKEDOM_BUNDLE = __ANYVIEW_LINKEDOM_BUNDLE__;

const BOOTSTRAP = `
function __av_bootstrap() {
  if (typeof atob === 'undefined') {
    globalThis.atob = function (input) {
      var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
      var result = '', bits = 0, acc = 0;
      var clean = String(input).replace(/\\s/g, '').replace(/=+$/, '');
      for (var i = 0; i < clean.length; i++) {
        var value = chars.indexOf(clean[i]);
        if (value < 0) throw new TypeError('bad base64');
        acc = (acc << 6) | value;
        bits += 6;
        if (bits >= 8) {
          bits -= 8;
          result += String.fromCharCode((acc >>> bits) & 255);
        }
      }
      return result;
    };
  }
  if (typeof Intl === 'undefined') {
    globalThis.Intl = { NumberFormat: function () {
      this.format = function (n) { return String(Number(Number(n).toFixed(6))); };
    } };
  }
}
__av_bootstrap();
`;

const SETUP = `
var __av = { nodes: new Map(), timers: new Map(), nextNodeId: 100000, nextTimer: 1, diagnostics: [] };
globalThis.__av = __av;
function __av_log(level, value) {
  try {
    __hostLog(String(level), String(value).slice(0, 300));
  } catch (error) { /* logging must never break the page */ }
}
var console = {
  log: function () { __av_log('log', Array.prototype.join.call(arguments, ' ')); },
  info: function () { __av_log('info', Array.prototype.join.call(arguments, ' ')); },
  warn: function () { __av_log('warn', Array.prototype.join.call(arguments, ' ')); },
  error: function () { __av_log('error', Array.prototype.join.call(arguments, ' ')); }
};
globalThis.console = console;
var __timerAdd = function (callback, delay, repeat) {
  if (typeof callback !== 'function') return 0;
  var id = __av.nextTimer++;
  __av.timers.set(id, { callback: callback, repeat: !!repeat });
  __hostSchedule(id, Number(delay) || 0, !!repeat);
  return id;
};
globalThis.setTimeout = function (callback, delay) { return __timerAdd(callback, delay, false); };
globalThis.setInterval = function (callback, delay) { return __timerAdd(callback, delay, true); };
globalThis.clearTimeout = function (id) {
  if (typeof id === 'number') { __av.timers.delete(id); __hostClear(id); }
};
globalThis.clearInterval = globalThis.clearTimeout;
globalThis.requestAnimationFrame = function (callback) { return __timerAdd(function () { callback(Date.now()); }, 16, false); };
globalThis.cancelAnimationFrame = globalThis.clearTimeout;

globalThis.__av_fireTimer = function (id) {
  var timer = __av.timers.get(id);
  if (!timer) return;
  if (!timer.repeat) __av.timers.delete(id);
  try { timer.callback(); } catch (error) { __av_log('error', error && error.stack ? error.stack : error); }
};

globalThis.__av_runScript = function (code, filename) {
  try { (0, eval)(code); } catch (error) { __av_log('error', (filename || 'inline') + ': ' + (error && error.stack ? error.stack : error)); }
};

var __page = parsePage('<!doctype html><html><head></head><body></body></html>');
var __document = __page.document;
var __window = __page.window;
globalThis.document = __document;
globalThis.window = __window;
globalThis.self = __window;
globalThis.top = __window;
globalThis.parent = __window;

// ---- form controls: the virtual document offers their values, these complete them ----
var __av_checked = new WeakMap();
Object.defineProperty(__window.HTMLInputElement.prototype, 'checked', {
  configurable: true, enumerable: true,
  get: function () {
    var state = __av_checked.get(this);
    return state ? state.value : this.hasAttribute('checked');
  },
  set: function (value) { __av_checked.set(this, { value: !!value }); }
});
__window.HTMLInputElement.prototype.click = function () {
  var type = String(this.getAttribute('type') || '').toLowerCase();
  var chooses = type === 'checkbox' || type === 'radio';
  if (type === 'checkbox') this.checked = !this.checked;
  else if (type === 'radio') this.checked = true;
  var click = new __window.Event('click', { bubbles: true, cancelable: true });
  this.dispatchEvent(click);
  if (chooses && !click.defaultPrevented) {
    this.dispatchEvent(new __window.Event('input', { bubbles: true }));
    this.dispatchEvent(new __window.Event('change', { bubbles: true }));
  }
};
function __av_options(select) {
  var list = [], options = select.options;
  for (var i = 0; i < options.length; i++) list.push(options[i]);
  return list;
}
var __av_optionValue = Object.getOwnPropertyDescriptor(__window.HTMLOptionElement.prototype, 'value');
Object.defineProperty(__window.HTMLOptionElement.prototype, 'value', {
  configurable: true, enumerable: true,
  get: function () {
    var value = __av_optionValue.get.call(this);
    // Like a browser, an option without a value attribute offers its text.
    return value == null ? String(this.textContent == null ? '' : this.textContent).trim() : value;
  },
  set: function (value) { __av_optionValue.set.call(this, value); }
});
Object.defineProperty(__window.HTMLSelectElement.prototype, 'selectedIndex', {
  configurable: true, enumerable: true,
  get: function () {
    var options = __av_options(this);
    for (var i = 0; i < options.length; i++) if (options[i].selected) return i;
    // Without a marked option a single-choice select shows its first.
    return !this.hasAttribute('multiple') && options.length > 0 ? 0 : -1;
  },
  set: function (index) {
    var options = __av_options(this), chosen = Number(index);
    for (var i = 0; i < options.length; i++) options[i].selected = i === chosen;
  }
});
Object.defineProperty(__window.HTMLSelectElement.prototype, 'value', {
  configurable: true, enumerable: true,
  get: function () {
    var index = this.selectedIndex;
    return index < 0 ? '' : __av_options(this)[index].value;
  },
  set: function (value) {
    var options = __av_options(this), wanted = String(value), found = false;
    for (var i = 0; i < options.length; i++) {
      var match = !found && options[i].value === wanted;
      options[i].selected = match;
      if (match) found = true;
    }
  }
});
// ---- output: what a script shows as its result. The virtual document has no element of that kind, so its value is given
// here as a browser has it: the text it shows, or what was last set as its value ----
var __av_outputs = new WeakMap();
function __av_asOutput(element) {
  var tag = String(element && (element.tagName || element.localName) || '').toLowerCase();
  if (tag !== 'output' || __av_outputs.has(element)) return element;
  var state = { value: null };
  __av_outputs.set(element, state);
  var text = function () { return String(element.textContent == null ? '' : element.textContent); };
  Object.defineProperty(element, 'value', {
    configurable: true, enumerable: true,
    get: function () { return state.value === null ? text() : state.value; },
    // Shown as the text, which is what the display page receives: a page's output holds text, not elements.
    set: function (value) { state.value = String(value); element.textContent = state.value; }
  });
  Object.defineProperty(element, 'defaultValue', {
    configurable: true, enumerable: true,
    get: text,
    set: function (value) { element.textContent = String(value); }
  });
  return element;
}
var __av_createElement = __document.createElement.bind(__document);
__document.createElement = function (tag) { return __av_asOutput(__av_createElement(tag)); };
globalThis.Event = __window.Event;
globalThis.CustomEvent = __window.CustomEvent;
globalThis.HTMLElement = __window.HTMLElement;
globalThis.HTMLInputElement = __window.HTMLInputElement;
globalThis.HTMLTextAreaElement = __window.HTMLTextAreaElement;
globalThis.HTMLSelectElement = __window.HTMLSelectElement;
globalThis.Node = __window.Node;
globalThis.NodeList = __window.NodeList;
globalThis.DOMParser = __window.DOMParser;
globalThis.XMLSerializer = __window.XMLSerializer;
globalThis.navigator = __window.navigator;
globalThis.location = {
  href: 'about:blank', protocol: 'about:', host: '', hostname: '', port: '',
  pathname: '/', search: '', hash: ''
};
globalThis.fetch = undefined;
globalThis.XMLHttpRequest = undefined;
globalThis.WebSocket = undefined;
globalThis.Worker = undefined;
globalThis.importScripts = undefined;
globalThis.postMessage = undefined;

globalThis.__av_init = function (payloadJson) {
  var payload = JSON.parse(payloadJson);
  var scripts = payload.scripts || [];
  var handlers = payload.handlers || [];
  var sequence = 0;
  var classicRun = {};
  var moduleScripts = [];
  function runAt(position) {
    for (var i = 0; i < scripts.length; i++) {
      if (classicRun[i]) continue;
      var script = scripts[i];
      if (script.position !== position) continue;
      classicRun[i] = true;
      if (script.kind === 'module') { moduleScripts.push(script); continue; }
      globalThis.__av_runScript(script.code, 'inline-script-' + i);
    }
  }
  function makeNode(node) {
    if (!node || node.kind === 'text') {
      return __document.createTextNode(node && typeof node.text === 'string' ? node.text : '');
    }
    var tag = String(node.tag || 'div').toLowerCase();
    var element;
    try { element = __document.createElement(tag); } catch (error) { element = __document.createElement('div'); }
    var attrs = node.attrs || {};
    for (var name in attrs) {
      if (!Object.prototype.hasOwnProperty.call(attrs, name)) continue;
      try { element.setAttribute(name, String(attrs[name])); } catch (error) { /* ignore invalid names */ }
    }
    if (typeof node.id === 'number' && node.id > 0) {
      element.__avId = node.id;
      __av.nodes.set(node.id, element);
    }
    if (typeof node.value === 'string' && (tag === 'input' || tag === 'textarea' || tag === 'select')) {
      try { element.value = node.value; } catch (error) { /* ignore */ }
    }
    if (typeof node.checked === 'boolean' && tag === 'input') element.checked = node.checked;
    return element;
  }
  function append(node, parent) {
    if (!node) return;
    if (node.kind === 'text') {
      var text = __document.createTextNode(typeof node.text === 'string' ? node.text : '');
      parent.appendChild(text);
      return;
    }
    var element = makeNode(node);
    parent.appendChild(element);
    sequence += 1;
    runAt(sequence);
    var children = node.children || [];
    for (var i = 0; i < children.length; i++) append(children[i], element);
    sequence += 1;
    runAt(sequence);
  }
  runAt(0);
  var nodes = payload.doc && payload.doc.nodes ? payload.doc.nodes : [];
  for (var i = 0; i < nodes.length; i++) append(nodes[i], __document.body);
  for (var h = 0; h < handlers.length; h++) {
    var binding = handlers[h];
    var target = __av.nodes.get(binding.element);
    if (!target) continue;
    try {
      var handler = (0, eval)('(function(event){' + binding.code + '\\n})');
      target.addEventListener(binding.type, function (event) { try { handler.call(this, event); } catch (error) { __av_log('error', error && error.stack ? error.stack : error); } });
    } catch (error) {
      __av_log('error', 'inline handler ' + binding.type + ': ' + (error && error.stack ? error.stack : error));
    }
  }
  globalThis.__av_modules = moduleScripts;
  try { __document.dispatchEvent(new Event('DOMContentLoaded', { bubbles: true })); } catch (error) { __av_log('error', error && error.stack ? error.stack : error); }
  try { __window.dispatchEvent(new Event('load')); } catch (error) { __av_log('error', error && error.stack ? error.stack : error); }
};

globalThis.__av_dispatch = function (payloadJson) {
  var payload = JSON.parse(payloadJson);
  var node = __av.nodes.get(payload.id);
  if (!node) return;
  if (typeof payload.value === 'string' && ('value' in node)) {
    try { node.value = payload.value; } catch (error) { /* ignore */ }
  }
  if (typeof payload.checked === 'boolean' && ('checked' in node)) node.checked = payload.checked;
  if (typeof payload.selectedIndex === 'number' && ('selectedIndex' in node)) {
    try { node.selectedIndex = payload.selectedIndex; } catch (error) { /* ignore */ }
  }
  var type = String(payload.type);
  var mapped = type === 'focusin' ? 'focus' : type === 'focusout' ? 'blur' : type;
  var event;
  try {
    event = new Event(mapped, { bubbles: true, cancelable: true });
  } catch (error) {
    event = { type: mapped, bubbles: true, cancelable: true, preventDefault: function () {} };
  }
  var fields = ['key', 'code', 'shiftKey', 'ctrlKey', 'altKey', 'metaKey'];
  for (var i = 0; i < fields.length; i++) {
    var field = fields[i];
    if (payload[field] === undefined) continue;
    try { Object.defineProperty(event, field, { value: payload[field], configurable: true }); } catch (error) { /* ignore */ }
  }
  try { node.dispatchEvent(event); } catch (error) { __av_log('error', error && error.stack ? error.stack : error); }
};

globalThis.__av_snapshot = function () {
  var count = 0;
  function snapshot(node) {
    if (!node) return null;
    if (node.nodeType === 3) return { kind: 'text', text: String(node.textContent || '') };
    if (node.nodeType !== 1) return null;
    count += 1;
    if (count > 5000) return null;
    var id = node.__avId;
    if (typeof id !== 'number') {
      id = __av.nextNodeId++;
      node.__avId = id;
      __av.nodes.set(id, node);
    }
    var attrs = {};
    var names = [];
    try { names = node.getAttributeNames ? node.getAttributeNames() : []; } catch (error) { names = []; }
    if (!names.length && node.attributes) {
      for (var i = 0; i < node.attributes.length; i++) names.push(node.attributes[i].name);
    }
    for (var n = 0; n < names.length; n++) {
      var name = names[n];
      if (name === 'data-av-id') continue;
      try { attrs[name] = node.getAttribute(name); } catch (error) { /* ignore */ }
    }
    var out = { kind: 'element', id: id, tag: String(node.tagName || node.nodeName || 'div').toLowerCase(), attrs: attrs, children: [] };
    if ('value' in node) out.value = String(node.value);
    if (String(node.tagName || '').toUpperCase() === 'INPUT') out.checked = !!node.checked;
    var children = node.childNodes || [];
    for (var c = 0; c < children.length; c++) {
      var child = snapshot(children[c]);
      if (child) out.children.push(child);
    }
    return out;
  }
  var result = [];
  var bodyChildren = __document.body ? __document.body.childNodes : [];
  for (var i = 0; i < bodyChildren.length; i++) {
    var item = snapshot(bodyChildren[i]);
    if (item) result.push(item);
  }
  return JSON.stringify({ nodes: result, title: String(__document.title || '') });
};
`;

class VmSession {
	private readonly rt: QuickJSRuntime;
	private readonly vm: QuickJSContext;
	private readonly execMs: number;
	private deadline = 0;
	private stopped = false;
	private readonly diagnostics: Diagnostics = [];
	private readonly timers = new Map<number, { delay: number; repeat: boolean }>();
	private stoppedCallback: (() => void) | null = null;

	constructor(module: Awaited<ReturnType<typeof newQuickJSWASMModuleFromVariant>>, init: InitMessage) {
		this.execMs = Math.max(20, Math.min(init.execMs, 500));
		this.rt = module.newRuntime();
		this.rt.setMemoryLimit(init.memoryBytes);
		this.rt.setMaxStackSize(init.stackBytes);
		this.rt.setInterruptHandler(() => this.deadline > 0 && Date.now() > this.deadline);
		this.vm = this.rt.newContext();
		this.installHostFunctions();
	}

	private installHostFunctions(): void {
		const schedule = this.vm.newFunction('__hostSchedule', (idHandle, delayHandle, repeatHandle) => {
			// Values read back from the page's script are untrusted: their shape is never assumed.
			const id: unknown = this.vm.dump(idHandle);
			const delay: unknown = this.vm.dump(delayHandle);
			const repeat: unknown = this.vm.dump(repeatHandle);
			if (typeof id !== 'number') return this.vm.undefined;
			const record = { delay: Math.max(0, Math.min(Number(delay) || 0, 3_600_000)), repeat: repeat === true };
			this.timers.set(id, record);
			this.scheduleTimer(id, record);
			return this.vm.undefined;
		});
		const clear = this.vm.newFunction('__hostClear', (idHandle) => {
			const id: unknown = this.vm.dump(idHandle);
			if (typeof id === 'number') this.timers.delete(id);
			return this.vm.undefined;
		});
		const log = this.vm.newFunction('__hostLog', (levelHandle, valueHandle) => {
			const level: unknown = this.vm.dump(levelHandle);
			const value: unknown = this.vm.dump(valueHandle);
			if (this.diagnostics.length < 100) {
				this.diagnostics.push(`${String(level)}: ${String(value).slice(0, 300)}`);
			}
			return this.vm.undefined;
		});
		if (schedule) this.vm.setProp(this.vm.global, '__hostSchedule', schedule);
		if (clear) this.vm.setProp(this.vm.global, '__hostClear', clear);
		if (log) this.vm.setProp(this.vm.global, '__hostLog', log);
		schedule.dispose();
		clear.dispose();
		log.dispose();
	}

	private scheduleTimer(id: number, record: { delay: number; repeat: boolean }): void {
		globalThis.setTimeout(() => {
			if (this.stopped) return;
			this.fireTimer(id);
			this.runJobs();
			const state = this.state();
			postMessage({ type: 'state', ...state });
			if (record.repeat && this.timers.has(id)) this.scheduleTimer(id, record);
		}, record.delay);
	}

	setStoppedCallback(callback: () => void): void {
		this.stoppedCallback = callback;
	}

	private run(source: string, filename: string, module = false): void {
		if (this.stopped) return;
		this.deadline = Date.now() + this.execMs;
		const result = this.vm.evalCode(source, filename, module ? { type: 'module' } : undefined);
		this.deadline = 0;
		if (result.error) {
			const error: unknown = this.vm.dump(result.error);
			result.error.dispose();
			const message = this.messageOf(error);
			if (this.diagnostics.length < 100) this.diagnostics.push(`error: ${message.slice(0, 300)}`);
			if (/interrupt/i.test(message)) {
				this.stopped = true;
				this.increment();
			}
			return;
		}
		try {
			result.value.dispose();
		} catch {
			// Ignore disposal errors from handles already released by the runtime.
		}
	}

	/** Text of a failure the page's script raised; its shape is never assumed. */
	private messageOf(dumped: unknown): string {
		if (typeof dumped === 'object' && dumped && 'message' in dumped) return String(dumped.message);
		try {
			return JSON.stringify(dumped) ?? String(dumped);
		} catch {
			return String(dumped);
		}
	}

	private increment(): void {
		this.stoppedCallback?.();
	}

	private runJobs(): void {
		if (this.stopped) return;
		this.deadline = Date.now() + this.execMs;
		let cycles = 0;
		while (this.rt.hasPendingJob() && cycles++ < 200) {
			const result = this.rt.executePendingJobs();
			if (result.error) {
				const dumped: unknown = this.vm.dump(result.error);
				result.error.dispose();
				const message = this.messageOf(dumped);
				if (this.diagnostics.length < 100) this.diagnostics.push(`promise: ${message.slice(0, 300)}`);
				break;
			}
			if (this.deadline > 0 && Date.now() > this.deadline) {
				this.stopped = true;
				this.increment();
				break;
			}
		}
		this.deadline = 0;
	}

	private fireTimer(id: number): void {
		this.run(`__av_fireTimer(${id})`, 'timer');
	}

	init(init: InitMessage): void {
		this.run(BOOTSTRAP, 'bootstrap');
		this.run(LINKEDOM_BUNDLE, 'linkedom');
		if (this.stopped) return;
		this.run(SETUP, 'setup');
		if (this.stopped) return;
		const payload = JSON.stringify({
			doc: init.doc,
			scripts: init.scripts,
			handlers: init.handlers,
		});
		this.run(`__av_init(${JSON.stringify(payload)})`, 'init');
		this.runJobs();
		this.runModules();
	}

	private runModules(): void {
		const modulesHandle = this.vm.evalCode('JSON.stringify(globalThis.__av_modules || [])', 'modules-list');
		if (modulesHandle.error) {
			modulesHandle.error.dispose();
			return;
		}
		const value = this.vm.dump(modulesHandle.value) as string;
		modulesHandle.value.dispose();
		let scripts: ScriptSource[] = [];
		try {
			scripts = JSON.parse(value) as ScriptSource[];
		} catch {
			return;
		}
		for (const script of scripts) {
			if (this.stopped) return;
			this.run(script.code, 'inline-module', true);
			this.runJobs();
		}
	}

	event(payload: unknown): void {
		this.run(`__av_dispatch(${JSON.stringify(JSON.stringify(payload))})`, 'event');
		this.runJobs();
	}

	state(): { tree: unknown; diagnostics: string[]; stopped: boolean } {
		if (this.stopped) {
			return { tree: null, diagnostics: [...this.diagnostics], stopped: true };
		}
		const handle = this.vm.evalCode('__av_snapshot()', 'snapshot');
		if (handle.error) {
			const error: unknown = this.vm.dump(handle.error);
			handle.error.dispose();
			return { tree: null, diagnostics: [...this.diagnostics, `snapshot: ${this.messageOf(error)}`], stopped: true };
		}
		const value: unknown = this.vm.dump(handle.value);
		handle.value.dispose();
		let tree: unknown = null;
		try {
			tree = JSON.parse(String(value));
		} catch {
			tree = null;
		}
		return { tree, diagnostics: [...this.diagnostics], stopped: this.stopped };
	}

	dispose(): void {
		this.stopped = true;
		this.timers.clear();
		for (const timer of this.timers.values()) void timer;
		try {
			this.vm.dispose();
			this.rt.dispose();
		} catch {
			// The runtime may already be torn down after termination.
		}
	}

	markStopped(): void {
		if (this.stopped) return;
		this.stopped = true;
		this.increment();
	}
}

let session: VmSession | null = null;
let modulePromise: Promise<Awaited<ReturnType<typeof newQuickJSWASMModuleFromVariant>>> | null = null;

function loadModule(): Promise<Awaited<ReturnType<typeof newQuickJSWASMModuleFromVariant>>> {
	modulePromise ??= newQuickJSWASMModuleFromVariant(variant);
	return modulePromise;
}

self.onmessage = (event: MessageEvent<Incoming>) => {
	void (async () => {
		const message = event.data;
		if (message.type === 'stop') {
			session?.dispose();
			session = null;
			self.close();
			return;
		}
		if (message.type === 'init') {
			session?.dispose();
		 try {
				if (!modulePromise) modulePromise = loadModule();
				const module = await modulePromise;
				session = new VmSession(module, message);
				session.setStoppedCallback(() => {
					postMessage({ type: 'stopped' });
				});
				session.init(message);
				postMessage({ type: 'state', requestId: message.requestId, ...session.state() });
			} catch (error) {
				postMessage({ type: 'error', requestId: message.requestId, message: error instanceof Error ? error.message : String(error) });
			}
			return;
		}
		if (message.type === 'event' && session) {
			try {
				session.event(message.event);
				postMessage({ type: 'state', requestId: message.requestId, ...session.state() });
			} catch (error) {
				postMessage({ type: 'error', requestId: message.requestId, message: error instanceof Error ? error.message : String(error) });
			}
		}
	})();
};
