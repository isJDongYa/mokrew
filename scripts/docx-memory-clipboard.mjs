/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// Scope clipboard data to this renderer. Drive only the ribbon controls, never
// CDP clipboard commands or platform shortcuts (those bypass navigator).
export async function installMemoryClipboard({ evaluate }) {
  await evaluate('(' + (() => {
    if (window.__docxMemoryClipboard) throw new Error('Clipboard already installed');
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    const command = Object.getOwnPropertyDescriptor(document, 'execCommand');
    const nativeExec = document.execCommand;
    let items = [];
    const clipboard = {
      async read() { return [...items] },
      async readText() {
        const item = items.find(entry => entry.types.includes('text/plain'));
        return item ? (await item.getType('text/plain')).text() : '';
      },
      async write(next) {
        if (!Array.isArray(next) || next.some(item => !(item instanceof ClipboardItem))) throw new TypeError('Expected ClipboardItem[]');
        for (const item of next) for (const type of item.types) await item.getType(type);
        items = [...next];
      },
      async writeText(text) {
        items = [new ClipboardItem({ 'text/plain': new Blob([String(text)], { type: 'text/plain' }) })];
      },
    };
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: clipboard });
    Object.defineProperty(document, 'execCommand', { configurable: true, value: function (name, ...args) {
      if (/^(?:copy|cut|paste)$/i.test(name)) throw new Error('Native clipboard commands are blocked in this test');
      return nativeExec.call(this, name, ...args);
    } });
    const block = event => { if (event.isTrusted) event.preventDefault() };
    for (const type of ['copy', 'cut', 'paste']) document.addEventListener(type, block, true);
    window.__docxMemoryClipboard = {
      async write(entries) {
        const data = {};
        for (const [type, value] of Object.entries(entries)) {
          const bytes = typeof value === 'string' ? value : Uint8Array.from(atob(value.base64), char => char.charCodeAt(0));
          data[type] = new Blob([bytes], { type });
        }
        await clipboard.write(Object.keys(data).length ? [new ClipboardItem(data)] : []);
      },
      async read() {
        const result = {};
        for (const item of items) for (const type of item.types) {
          const blob = await item.getType(type);
          if (type.startsWith('text/')) result[type] = await blob.text();
          else {
            const bytes = new Uint8Array(await blob.arrayBuffer());
            let binary = '';
            for (const byte of bytes) binary += String.fromCharCode(byte);
            result[type] = { base64: btoa(binary) };
          }
        }
        return result;
      },
      dispose() {
        if (original) Object.defineProperty(navigator, 'clipboard', original);
        else delete navigator.clipboard;
        if (command) Object.defineProperty(document, 'execCommand', command);
        else delete document.execCommand;
        for (const type of ['copy', 'cut', 'paste']) document.removeEventListener(type, block, true);
        delete window.__docxMemoryClipboard;
      },
    };
    if (navigator.clipboard !== clipboard) throw new Error('Unable to isolate clipboard');
    return true;
  }).toString() + ')()');
  const write = items => evaluate('window.__docxMemoryClipboard.write(' + JSON.stringify(items) + ').then(()=>true)');
  return {
    read: () => evaluate('window.__docxMemoryClipboard.read()'),
    write,
    clear: () => write({}),
    dispose: () => evaluate('window.__docxMemoryClipboard?.dispose(); true'),
  };
}
