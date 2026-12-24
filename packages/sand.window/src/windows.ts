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
import { readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { chromeCandidate, prepareChromeExtension } from './chrome-extension.js';

export interface EmbeddedPage {
  command(method: string, params: Record<string, unknown>): Promise<Record<string, unknown>>;
  close(): void;
}
export interface BrowserHost {
  available?(): boolean;
  create(id: string, url: string, events: {
    changed(title: string, url: string): void;
    closed(): void;
  }): EmbeddedPage;
}

function chromeEndpoint(): string | undefined {
  const home = homedir();
  const appData = process.env.LOCALAPPDATA || join(home, 'AppData', 'Local');
  const config = process.env.CHROME_CONFIG_HOME || process.env.XDG_CONFIG_HOME || join(home, '.config');
  const profiles = process.platform === 'darwin'
    ? ['Google/Chrome', 'Google/ChromeForTesting', 'Chromium'].map(name => join(home, 'Library/Application Support', name))
    : process.platform === 'win32'
      ? ['Google/Chrome', 'Google/Chrome for Testing', 'Chromium'].map(name => join(appData, name, 'User Data'))
      : ['google-chrome', 'google-chrome-for-testing', 'chromium'].map(name => join(config, name));
  if (process.env.CHROME_USER_DATA_DIR) profiles.unshift(process.env.CHROME_USER_DATA_DIR);
  for (const data of profiles) {
    try {
      const [port, path] = readFileSync(join(data, 'DevToolsActivePort'), 'utf8').split(/\r?\n/u).map(line => line.trim());
      if (port && /^[1-9]\d{0,4}$/u.test(port) && Number(port) <= 65535 && path
        && /^\/devtools\/browser(?:\/[0-9a-f-]{36})?$/iu.test(path)) return 'ws://127.0.0.1:' + port + path;
    } catch { /* The profile may not be running or listening. */ }
  }
  return undefined;
}

export function windows(browserHost?: BrowserHost) {
  return Object.freeze({
    hasEmbedded: () => browserHost?.available?.() ?? browserHost !== undefined,
    chromeCandidate,
    prepareChromeExtension,
    debugPage(address: URL) { return new WebSocket(address) },
    chromeEndpoint,
    openEmbedded: (...args: Parameters<BrowserHost['create']>) => browserHost?.create(...args),
  });
}
export type WindowEnvironment = ReturnType<typeof windows>;
