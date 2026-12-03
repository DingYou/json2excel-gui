const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const root = path.join(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8');
const installerSource = fs.readFileSync(path.join(root, 'src/mcp-install.js'), 'utf8');
const html = fs.readFileSync(path.join(root, 'src/index.html'), 'utf8');

test('viewport prevents edge overscroll and has a theme-aware canvas behind the page', () => {
  const css = fs.readFileSync(path.join(root, 'src/styles.css'), 'utf8');
  const viewport = css.match(/^html\s*\{([^}]+)\}/m)?.[1] ?? '';
  assert.match(viewport, /\boverscroll-behavior:\s*none\s*;/);
  assert.match(viewport, /\bbackground-color:\s*var\(--bg-gradient-mid\)\s*;/);
  assert.doesNotMatch(viewport, /\boverflow(?:-[xy])?\s*:/);
  for (const selector of ['body', '\\.code-textarea', '\\.mcp-dialog']) {
    const rule = css.match(new RegExp('^' + selector + '\\s*\\{([^}]+)\\}', 'm'))?.[1] ?? '';
    assert.match(rule, /\boverflow(?:-[xy])?:\s*auto\s*;/, selector);
    assert.doesNotMatch(rule, /\boverscroll-behavior\b/, selector);
  }
});


class Element {
  constructor(tag = 'div', attrs = {}) {
    this.tagName = tag; this.attrs = { ...attrs }; this.children = []; this.style = {};
    this.value = ''; this.listeners = {}; this.disabled = false; this.hidden = false; this.textContent = '';
    this.classList = {
      add: name => { this.className = [...new Set([...(this.className || '').split(' ').filter(Boolean), name])].join(' '); },
      remove: name => { this.className = (this.className || '').split(' ').filter(value => value !== name).join(' '); },
      toggle: (name, enabled) => { if (enabled) this.classList.add(name); else this.classList.remove(name); },
    };
  }
  appendChild(child) { this.children.push(child); return child; }
  descendants() { return this.children.flatMap(child => [child, ...child.descendants()]); }
  replaceChildren(...children) {
    if (this.descendants().includes(this.ownerDocument?.activeElement)) this.ownerDocument.activeElement = null;
    this.children = children;
  }
  addEventListener(event, handler) { this.listeners[event] = handler; }
  setAttribute(key, value) { this.attrs[key] = value; }
  getAttribute(key) { return this.attrs[key] ?? null; }
  removeAttribute(key) { delete this.attrs[key]; }
  focus() { this.ownerDocument.activeElement = this; }
  showModal() { this.open = true; }
  close() { this.open = false; this.listeners.close?.(); }
  querySelectorAll(selector) {
    const all = this.descendants();
    if (selector.includes("input[type='checkbox']")) return all.filter(el => el.type === 'checkbox' && (!selector.endsWith(':checked') || el.checked));
    if (selector.startsWith('.')) return all.filter(el => el.className?.split(' ').includes(selector.slice(1)));
    return all.filter(el => el.tagName === selector);
  }
  querySelector(selector) { return this.querySelectorAll(selector)[0] ?? null; }
  set innerHTML(_) { throw new Error('HTML injection sinks are not permitted'); }
}

function setup({ savedLang = null, invoke, writeClipboard, execCopy } = {}) {
  const elements = Object.fromEntries(Array.from(html.matchAll(/\bid="([^"]+)"/g), match => [`#${match[1]}`, new Element()]));
  const convert = elements['#btn-convert'];
  const text = new Element('span'); text.className = 'btn-text'; convert.appendChild(text);
  const loading = new Element('span'); loading.className = 'btn-loading'; loading.appendChild(new Element('span')); convert.appendChild(loading);
  const langText = new Element('span'); langText.className = 'lang-text'; langText.textContent = '中文'; elements['#btn-lang'].appendChild(langText);
  const translated = Array.from(html.matchAll(/\bdata-i18n="([^"]+)"/g), match => new Element('span', { 'data-i18n': match[1] }));
  const placeholders = Array.from(html.matchAll(/\bdata-i18n-placeholder="([^"]+)"/g), match => new Element('input', { 'data-i18n-placeholder': match[1] }));
  const calls = [];
  const selection = {
    range: null,
    removeAllRanges() { this.range = null; },
    addRange(range) { this.range = range; }
  };
  const storage = new Map(savedLang === null ? [] : [['json2excel-lang', savedLang]]);
  const callbacks = {};
  const document = {
    activeElement: null,
    documentElement: new Element('html', { lang: 'zh-CN' }),
    createElement: tag => { const element = new Element(tag); element.ownerDocument = document; return element; },
    createRange: () => ({ selectNodeContents(element) { this.element = element; } }),
    getSelection: () => selection,
    execCommand: command => execCopy?.(command, selection.range?.element.textContent),
    querySelector: selector => elements[selector] || null,
    querySelectorAll: selector => {
      if (selector.startsWith('#field-list ')) return elements['#field-list'].querySelectorAll(selector.slice(12));
      if (selector === '.container input, .container textarea, .container button') {
        return Object.entries(elements).filter(([id]) => !id.startsWith('#mcp-')).map(([, element]) => element);
      }
      if (selector === '[data-i18n]') return translated;
      if (selector === '[data-i18n-placeholder]') return placeholders;
      return [];
    },
  };
  for (const el of [...Object.values(elements), ...Object.values(elements).flatMap(el => el.descendants()), ...translated, ...placeholders, document.documentElement]) el.ownerDocument = document;
  const context = vm.createContext({
    document, localStorage: { getItem: key => storage.get(key) ?? null, setItem: (key, value) => storage.set(key, value) }, setTimeout() {}, clearTimeout() {}, console,
    navigator: writeClipboard ? { clipboard: { writeText: writeClipboard } } : {},
    window: {
      __TAURI__: { core: { invoke: async (name, args) => {
        calls.push({ name, args });
        return invoke ? invoke(name, args) : [{ path: 'root', count: 1, is_matrix: false }];
      } }, dialog: {} },
      matchMedia: () => ({ matches: false, addEventListener() {} }), addEventListener: (event, callback) => { callbacks[event] = callback; },
    },
  });
  vm.runInContext(installerSource.replace(/^export (?=function)/m, ''), context);
  vm.runInContext(source.replace(/^import \{ createMcpInstaller \} from "\.\/mcp-install\.js";\n/m, ''), context);
  callbacks.DOMContentLoaded();
  return { context, elements, calls, storage, document, translated, run: code => vm.runInContext(code, context) };
}

test('array keys remain literal text and checkbox values, selection survives rerender', () => {
  const { context, elements, run } = setup();
  const key = 'root/summary <draft> "quoted" & 中文';
  context.fields = [{ path: key, count: 2, is_matrix: false }, { path: 'root/a~1b', count: 1, is_matrix: true }];
  run('showFieldSelector(fields)');
  const first = elements['#field-list'].children[0];
  assert.equal(first.children[0].value, key);
  assert.equal(first.children[2].textContent, key);
  assert.equal(first.children[2].children.length, 0);
  first.children[0].checked = false;
  run('currentLang="en"; showFieldSelector(fields)');
  assert.equal(elements['#field-list'].children[0].children[0].checked, false);
  assert.deepEqual(Array.from(run('getSelectedPaths()')), ['root/a~1b']);
});

test('paste and repeated parse preserve long numeric tokens without browser number conversion', async () => {
  const { elements, calls, run } = setup();
  const original = ' \n[{"id":123456789012345678901234567890,"nested":{"id":9007199254740993}}]\n ';
  elements['#json-input'].value = original;
  await run('activeTab="json"; parseJsonInput()');
  await run('parseJsonInput()');
  assert.equal(elements['#json-input'].value, original);
  assert.equal(calls.length, 2);
  assert.equal(calls[0].args.content, original.trim());
  assert.equal(calls[1].args.content, original.trim());
  run('invalidateParsedInput()');
  assert.equal(run('currentJsonContent'), '');
  assert.equal(run('rawFieldsOptions.length'), 0);
  assert.equal(elements['#btn-convert'].disabled, true);
});

test('pending work prevents repeated conversion and switching; cancellation restores usable UI', () => {
  const { elements, run } = setup();
  run('setLoading(true, "pending"); setLoading(true);');
  assert.equal(elements['#btn-convert'].disabled, true);
  assert.equal(elements['#json-input'].disabled, true);
  run('switchTab("json")');
  assert.equal(run('activeTab'), 'file');
  run('setLoading(false)');
  assert.equal(elements['#btn-convert'].disabled, true);
  run('setLoading(false)');
  assert.equal(elements['#json-input'].disabled, false);
  run('switchTab("json")');
  assert.equal(run('activeTab'), 'json');
});

test('strict CSP permits IPC and packaged assets without inline/eval sinks', () => {
  const config = JSON.parse(fs.readFileSync(path.join(root, 'src-tauri/tauri.conf.json'), 'utf8'));
  const csp = config.app.security.csp;
  assert.match(csp, /script-src 'self'/);
  assert.match(csp, /style-src 'self'/);
  assert.match(csp, /connect-src ipc: http:\/\/ipc.localhost/);
  assert.doesNotMatch(csp, /unsafe-inline|unsafe-eval/);
  assert.doesNotMatch(source + installerSource, /innerHTML|outerHTML|insertAdjacentHTML|JSON\.parse|JSON\.stringify|\beval\s*\(/);
  assert.doesNotMatch(html, /\sstyle=|\son\w+=/);
});

function assertLocale(app, lang) {
  const button = app.elements['#btn-lang'];
  assert.equal(app.run('currentLang'), lang);
  assert.equal(button.querySelector('.lang-text').textContent, lang === 'zh' ? '中文' : 'EN');
  assert.equal(button.getAttribute('data-tooltip'), lang === 'zh' ? '切换到英文' : 'Switch to Chinese');
  assert.equal(button.getAttribute('aria-label'), lang === 'zh' ? '当前语言：中文，切换到英文' : 'Current language: English. Switch to Chinese');
  assert.equal(app.document.documentElement.getAttribute('lang'), lang === 'zh' ? 'zh-CN' : 'en');
  assert.equal(app.translated.find(el => el.getAttribute('data-i18n') === 'tabFile').textContent, lang === 'zh' ? '文件' : 'File');
}

test('initial language markup and live boot show current language, target tooltip and accessible action', () => {
  assert.match(html, /id="btn-lang"[^>]*data-tooltip="切换到英文"[^>]*aria-label="当前语言：中文，切换到英文"/);
  assert.match(html, /class="lang-text">中文<\/span>/);
  assertLocale(setup(), 'zh');
});

test('actual click binding toggles in both directions and persists the selected current language', () => {
  const app = setup();
  const button = app.elements['#btn-lang'];
  button.focus(); button.listeners.click();
  assertLocale(app, 'en');
  assert.equal(app.storage.get('json2excel-lang'), 'en');
  assert.equal(app.document.activeElement, button);
  button.listeners.click();
  assertLocale(app, 'zh');
  assert.equal(app.storage.get('json2excel-lang'), 'zh');
  assert.equal(app.document.activeElement, button);
});

test('persisted boot restores matching labels/accessibility and invalid saved values fall back safely', () => {
  for (const lang of ['zh', 'en']) assertLocale(setup({ savedLang: lang }), lang);
  assertLocale(setup({ savedLang: 'invalid' }), 'zh');
});

test('locale change preserves checkbox identity/state/focus and pasted-text selection without rebuilding fields', () => {
  const app = setup();
  app.context.fields = [{ path: 'root/one', count: 2, is_matrix: false }, { path: 'root/two', count: 1, is_matrix: true }];
  app.run('rawFieldsOptions=fields; showFieldSelector(fields)');
  const checkboxes = app.elements['#field-list'].querySelectorAll("input[type='checkbox']");
  checkboxes[0].checked = false;
  checkboxes[1].focus();
  const input = app.elements['#json-input'];
  input.value = '[{"id":9007199254740993}]'; input.selectionStart = 7; input.selectionEnd = 23;
  app.run('toggleLang()');
  assertLocale(app, 'en');
  assert.equal(app.document.activeElement, checkboxes[1]);
  assert.equal(app.elements['#field-list'].querySelectorAll("input[type='checkbox']")[1], checkboxes[1]);
  assert.equal(checkboxes[0].checked, false);
  assert.deepEqual(Array.from(app.run('getSelectedPaths()')), ['root/two']);
  assert.match(app.elements['#field-list'].querySelectorAll('.field-meta')[1].textContent, /items, matrix/);
  const button = app.elements['#btn-lang']; button.focus(); button.listeners.click();
  assert.equal(app.document.activeElement, button);
  assert.equal(input.selectionStart, 7); assert.equal(input.selectionEnd, 23);
  assert.equal(input.value, '[{"id":9007199254740993}]');
  assert.equal(checkboxes[0].checked, false);
  assert.match(app.elements['#field-list'].querySelectorAll('.field-meta')[1].textContent, /项, 矩阵/);
});

function mcpControl(app, name) {
  return app.elements[`#mcp-${name}`];
}

function openMcp(app) {
  return app.elements['#btn-install-mcp'].listeners.click();
}

function mcpRow(app, list, clientId) {
  return mcpControl(app, list).children.find(row =>
    row.descendants().some(element => element.id?.endsWith(`-${clientId}-status`)));
}

function check(control, value = true) {
  control.checked = value;
  control.listeners.change();
}

function installRequests(app) {
  return app.calls.filter(call => call.name === 'install_mcp').map(({ args: { request } }) => ({
    clients: Array.from(request.clients),
    replace: Array.from(request.replace)
  }));
}

function pending() {
  let resolve;
  let reject;
  const promise = new Promise((onSuccess, onError) => { resolve = onSuccess; reject = onError; });
  return { promise, resolve, reject };
}

const installedPath = '/Applications/JSON to Excel/app data/<MCP>/json2excel-mcp';
const detectedCodex = { id: 'codex', name: 'Codex', status: 'available' };
const detectedClaude = { id: 'claude', name: 'Claude Code', status: 'available' };

test('MCP entry precedes language and loads only detected clients when opened; cancel keeps configuration unchanged', async () => {
  assert.match(html, /class="top-controls">\s*<button[^>]*id="btn-install-mcp"[\s\S]*?<button[^>]*id="btn-lang"/);
  const app = setup({ invoke: async () => ({ installed: true, clients: [detectedCodex] }) });
  assert.equal(app.calls.length, 0);
  assert.equal(mcpControl(app, 'button-label').textContent, '安装 MCP');
  await openMcp(app);
  assert.deepEqual(app.calls, [{ name: 'inspect_mcp_installation', args: undefined }]);
  assert.equal(mcpControl(app, 'dialog').open, true);
  assert.equal(app.document.activeElement, mcpControl(app, 'title'));
  assert.match(mcpControl(app, 'description').textContent, /已安装/);
  assert.equal(mcpControl(app, 'client-list').children.length, 1);
  const [choice] = mcpRow(app, 'client-list', 'codex').querySelectorAll("input[type='checkbox']");
  assert.equal(Boolean(choice.checked), false);
  assert.equal(mcpControl(app, 'install-register').disabled, true);
  check(choice);
  assert.equal(mcpControl(app, 'install-register').disabled, false);
  mcpControl(app, 'cancel').listeners.click();
  assert.equal(mcpControl(app, 'dialog').open, false);
  assert.equal(app.document.activeElement, app.elements['#btn-install-mcp']);
  assert.equal(installRequests(app).length, 0);
});

test('MCP detection is cancelable and a stale response cannot overwrite the next opening', async () => {
  const first = pending();
  const second = pending();
  let attempts = 0;
  const app = setup({ invoke: () => (++attempts === 1 ? first.promise : second.promise) });
  const initial = openMcp(app);
  assert.equal(mcpControl(app, 'install-only').disabled, true);
  mcpControl(app, 'cancel').listeners.click();
  const reopened = openMcp(app);
  second.resolve({ installed: false, clients: [detectedClaude] });
  await reopened;
  first.resolve({ installed: false, clients: [detectedCodex] });
  await initial;
  assert.ok(mcpRow(app, 'client-list', 'claude'));
  assert.equal(mcpRow(app, 'client-list', 'codex'), undefined);
});

test('empty and failed detection allow install-only, and failed detection can be retried', async () => {
  let inspections = 0;
  const app = setup({ invoke: async name => {
    if (name === 'install_mcp') return { path: installedPath, results: [] };
    if (++inspections === 1) throw 'Could not read the configuration directory';
    return { installed: false, clients: [] };
  } });
  await openMcp(app);
  assert.match(mcpControl(app, 'detection-message').textContent, /无法检测客户端/);
  assert.equal(mcpControl(app, 'detect-again').hidden, false);
  assert.equal(mcpControl(app, 'install-only').disabled, false);
  await mcpControl(app, 'detect-again').listeners.click();
  assert.equal(mcpControl(app, 'detect-again').hidden, true);
  assert.match(mcpControl(app, 'detection-message').textContent, /未检测到支持/);
  await mcpControl(app, 'install-only').listeners.click();
  assert.deepEqual(installRequests(app), [{ clients: [], replace: [] }]);
  assert.equal(mcpControl(app, 'path').textContent, installedPath);
  assert.match(mcpControl(app, 'description').textContent, /稍后/);
  assert.equal(mcpControl(app, 'result-list').hidden, true);
});

test('selected conflicts need their own replacement confirmations and retain focus and selection across language changes', async () => {
  const detail = 'Existing command: /previous/<command>';
  const conflict = client => ({ ...client, status: 'conflict', detail });
  const app = setup({ invoke: async name => name === 'inspect_mcp_installation'
    ? { installed: false, clients: [conflict(detectedCodex), conflict(detectedClaude)] }
    : { path: installedPath, results: [{ id: 'codex', status: 'registered' }, { id: 'claude', status: 'already_registered' }] }
  });
  await openMcp(app);
  const codex = mcpRow(app, 'client-list', 'codex');
  const claude = mcpRow(app, 'client-list', 'claude');
  const [chooseCodex, replaceCodex] = codex.querySelectorAll("input[type='checkbox']");
  const [chooseClaude, replaceClaude] = claude.querySelectorAll("input[type='checkbox']");
  assert.equal(codex.querySelector('.mcp-replace').hidden, true);
  assert.equal(codex.querySelector('.mcp-client-detail').textContent, detail);
  check(chooseCodex);
  check(chooseClaude);
  assert.equal(codex.querySelector('.mcp-replace').hidden, false);
  check(replaceCodex);
  replaceCodex.focus();
  app.run('toggleLang()');
  assert.equal(mcpControl(app, 'title').textContent, 'Install MCP');
  assert.equal(codex.querySelector('.mcp-client-status').textContent, 'Registration conflict');
  assert.equal(chooseCodex.checked, true);
  assert.equal(replaceCodex.checked, true);
  assert.equal(app.document.activeElement, replaceCodex);
  assert.equal(mcpControl(app, 'install-register').disabled, true);
  check(chooseCodex, false);
  assert.equal(replaceCodex.checked, false);
  check(chooseCodex);
  check(replaceClaude);
  assert.equal(mcpControl(app, 'install-register').disabled, true);
  check(replaceCodex);
  await mcpControl(app, 'install-register').listeners.click();
  assert.deepEqual(installRequests(app), [
    { clients: ['codex', 'claude'], replace: ['codex', 'claude'] }
  ]);
  assert.equal(mcpRow(app, 'result-list', 'claude').querySelector('.mcp-client-status').textContent, 'Already registered');
});

test('MCP install blocks reentry and dismissal; command errors preserve the chosen clients', async () => {
  const operation = pending();
  const app = setup({ invoke: name => name === 'inspect_mcp_installation'
    ? { installed: false, clients: [detectedCodex] }
    : operation.promise
  });
  await openMcp(app);
  const [choice] = mcpRow(app, 'client-list', 'codex').querySelectorAll("input[type='checkbox']");
  check(choice);
  const installation = mcpControl(app, 'install-register').listeners.click();
  mcpControl(app, 'install-register').listeners.click();
  mcpControl(app, 'install-only').listeners.click();
  mcpControl(app, 'cancel').listeners.click();
  mcpControl(app, 'close').listeners.click();
  let escaped = false;
  mcpControl(app, 'dialog').listeners.cancel({ preventDefault() { escaped = true; } });
  assert.equal(escaped, true);
  assert.equal(mcpControl(app, 'dialog').open, true);
  assert.equal(choice.disabled, true);
  assert.match(mcpControl(app, 'install-feedback').textContent, /正在安装/);
  assert.deepEqual(installRequests(app), [{ clients: ['codex'], replace: [] }]);
  operation.reject(new Error('Packaged executable missing'));
  await installation;
  assert.equal(mcpControl(app, 'result').hidden, true);
  assert.equal(choice.checked, true);
  assert.equal(choice.disabled, false);
  assert.equal(mcpControl(app, 'install-register').disabled, false);
  assert.match(mcpControl(app, 'install-error').textContent, /Packaged executable missing/);
  assert.equal(mcpControl(app, 'cancel').disabled, false);
});

test('MCP retries only failed registrations, confirms new conflicts, and keeps successful results', async () => {
  const clients = [detectedCodex, detectedClaude, { id: 'gemini', name: 'Gemini CLI', status: 'available' }];
  const written = [];
  const app = setup({
    writeClipboard: async path => { written.push(path); },
    invoke: async (name, args) => {
      if (name === 'inspect_mcp_installation') return { installed: false, clients };
      const request = args.request;
      const results = Array.from(request.clients, id => {
        if (request.clients.length === 3 && id === 'claude') return { id, status: 'error', detail: 'Permission denied' };
        if (id === 'gemini' && !request.replace.includes(id)) return { id, status: 'conflict', detail: '/old/mcp' };
        return { id, status: 'registered' };
      });
      return { path: installedPath, results };
    }
  });
  await openMcp(app);
  for (const client of clients) check(mcpRow(app, 'client-list', client.id).querySelector('input'));
  await mcpControl(app, 'install-register').listeners.click();
  assert.match(mcpControl(app, 'description').textContent, /仍有客户端/);
  assert.equal(mcpRow(app, 'result-list', 'claude').querySelector('.mcp-client-detail').textContent, 'Permission denied');
  assert.equal(mcpRow(app, 'result-list', 'codex').querySelector('.mcp-client-status').textContent, '已注册');
  await mcpControl(app, 'retry').listeners.click();
  assert.equal(mcpControl(app, 'retry').disabled, true);
  check(mcpRow(app, 'result-list', 'gemini').querySelector('input'));
  await mcpControl(app, 'retry').listeners.click();
  assert.deepEqual(installRequests(app), [
    { clients: ['codex', 'claude', 'gemini'], replace: [] },
    { clients: ['claude'], replace: [] },
    { clients: ['gemini'], replace: ['gemini'] }
  ]);
  assert.equal(mcpControl(app, 'retry').hidden, true);
  assert.equal(mcpControl(app, 'result-list').children.length, 3);
  assert.match(mcpControl(app, 'description').textContent, /已完成注册/);
  await mcpControl(app, 'copy-path').listeners.click();
  assert.deepEqual(written, [installedPath]);
  assert.equal(mcpControl(app, 'copy-feedback').textContent, '已复制路径');
});

test('MCP copy can copy a selected path when the clipboard interface is unavailable', async () => {
  const attempts = [];
  const app = setup({
    invoke: async name => name === 'inspect_mcp_installation'
      ? { installed: false, clients: [] }
      : { path: installedPath, results: [] },
    execCopy: (command, path) => { attempts.push([command, path]); return true; }
  });
  await openMcp(app);
  await mcpControl(app, 'install-only').listeners.click();
  await mcpControl(app, 'copy-path').listeners.click();
  assert.deepEqual(attempts, [['copy', installedPath]]);
  assert.equal(mcpControl(app, 'copy-feedback').textContent, '已复制路径');
});
