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
import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import electron from 'electron';

if (resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const { Host } = await import('../dist/tree/node_modules/@mokrew/tree/dist/transport.js');
  const dir = mkdtempSync(join(tmpdir(), 'growth-ui-'));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(dir, 'project');
  const host = await Host.open(join(dir, 'profile'), { port: 0 });
  try {
    const inbox = (await host.runtime.dispatch('growth.list')).inbox;
    mkdirSync(inbox, { recursive: true });
    execFileSync(process.execPath, ['scripts/growth.mjs', 'create', join(inbox, 'my.calendar')]);
    await runGrowthDesktop(host, dir, 'licenses');
    await runGrowthDesktop(host, dir, 'dynamic');
    assert.equal(host.runtime.snapshot().extensions.entries.length, 0);
    console.log('Growth management UI verified discovery, installation, opening and deactivation.');
  } finally {
    await host.close();
    rmSync(dir, { recursive: true, force: true });
  }
}

export async function runGrowthDesktop(host, dir, task) {
  const driver = join(dir, task + '.cjs');
  writeFileSync(driver, '(' + desktop.toString() + ')()');
  const env = { ...process.env, TEST_TASK: task, TEST_URL: host.address.url, TEST_TOKEN: host.token };
  delete env.ELECTRON_RUN_AS_NODE;
  const child = spawn(electron, [driver, '--disable-gpu', '--headless', '--user-data-dir=' + join(dir, 'chromium')], { env, stdio: 'inherit', timeout: 60000 });
  const [exit] = await once(child, 'exit');
  assert.equal(exit, 0);
}

async function desktop() {
  const { app, BrowserWindow } = require('electron');
  await app.whenReady();
  const win = new BrowserWindow({ width: 1240, height: 860, show: false, webPreferences: { backgroundThrottling: false } });
  win.webContents.on('console-message', ({ level, message }) => {
    if (level === 'error' || level === 'warning') console.warn(message);
  });
  const run = command => win.webContents.executeJavaScript(command);
  const wait = async command => {
    for (let count = 0; count < 160; count++) {
      if (await run(command)) return;
      await new Promise(resolve => setTimeout(resolve, 75));
    }
    console.error(await run('performance.getEntriesByType("resource").filter(e=>e.name.includes("_ui/")).map(e=>[e.name,e.responseStatus])'));
    throw Error(command + '\n' + await run('document.body.innerText.slice(0,800)'));
  };
  const click = async selector => {
    const expression = 'document.querySelector(' + JSON.stringify(selector) + ')';
    await wait('!!' + expression);
    await run(expression + '.click()');
  };
  try {
    await win.loadURL(process.env.TEST_URL);
    await run('sessionStorage.setItem("mokrew-token",' + JSON.stringify(process.env.TEST_TOKEN) + ')');
    await win.loadURL(process.env.TEST_URL);
    if (process.env.TEST_TASK === 'open-xlsx') {
      await run('new MutationObserver(() => { const message = document.querySelector("#notice").textContent; if (message) console.warn(message) }).observe(document.querySelector("#notice"), {childList:true})');
      const rail = '#activity [data-rail-view=files]';
      await wait('!!document.querySelector(' + JSON.stringify(rail) + ')');
      if (!await run('!!document.querySelector("#activity [data-rail-view=files][aria-pressed=true]")')) await click(rail);
      await click('.file-row[aria-label="standalone.xlsx"]');
      await wait('!!document.querySelector(".document-mode")');
      await wait('document.querySelector("td[data-cell=A1]")?.textContent.includes("standalone-xlsx-421")');
      app.exit(0);
      return;
    }
    if (process.env.TEST_TASK === 'licenses') {
      await click('.account-rail-button');
      await click('[data-management-focus=module-about]');
      await wait('document.querySelector(".legal-text")?.textContent.includes("Mokrew License")');
      await wait('!!document.querySelector(".legal-controls details summary")');
      await run('const change = (i,v) => { const s=document.querySelectorAll(".legal-toolbar select")[i]; s.value=v; s.dispatchEvent(new Event("change")) }; change(1,"en")');
      await wait('document.querySelector(".legal-text")?.textContent.includes("All rights reserved")');
      await run('change(1,"zh-CN")');
      await wait('document.querySelector(".legal-text")?.textContent.includes("陈建东")');
      if (process.env.MOKREW_GROWTH_CAPTURE) require('node:fs').writeFileSync(process.env.MOKREW_GROWTH_CAPTURE,
        (await win.webContents.capturePage()).toPNG());
      await run('change(0,"MCCALA")');
      await wait('document.querySelector(".legal-text")?.textContent.includes("C2.11")');
      await run('change(0,"third-party")');
      await wait('document.querySelector(".legal-text")?.textContent.includes("Fira Code")');
      app.exit(0);
      return;
    }
    const manage = async () => {
      await click('.account-rail-button');
      await click('[data-management-focus=module-growths]');
      await wait('!!document.querySelector("[data-growth]")');
    };
    await manage();
    await click('.management-growths .environment-controls:first-child button:last-child');
    await click('.growth-rows > .text-button');
    await run('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    if (process.env.MOKREW_GROWTH_CAPTURE) require('node:fs').writeFileSync(process.env.MOKREW_GROWTH_CAPTURE,
      (await win.webContents.capturePage()).toPNG());
    await click('.growth-preview .primary-button');
    if (process.env.TEST_TASK === 'install-xlsx') {
      await wait('!!document.querySelector(\'[data-growth="mokrew.document.xlsx"]\') && !document.querySelector(".growth-preview .primary-button")');
      app.exit(0);
      return;
    }
    const row = '[data-growth="my.calendar"]';
    await click(row + ' .environment-actions .text-button');
    await wait('document.querySelector(\'.growth-module[data-growth="my.calendar"] pre\')?.textContent.includes("Hello, Mokrew")');
    await manage();
    await click(row + ' .environment-actions button:last-child');
    await click('.growth-preview .primary-button');
    await wait('!document.querySelector(".growth-preview .primary-button")');
    app.exit(0);
  } catch (e) { console.error(e); app.exit(1) }
}
