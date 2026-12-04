import { spawn } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

export interface EmbeddedPage {
  command(method: string, params: Record<string, unknown>): Promise<Record<string, unknown>>;
  close(): void;
}
export interface BrowserHost {
  create(id: string, url: string, events: {
    changed(title: string, url: string): void;
    closed(): void;
  }): EmbeddedPage;
}

function chromeEndpoint(): string | undefined {
  const home = homedir();
  const data = process.platform === 'darwin' ? join(home, 'Library', 'Application Support', 'Google', 'Chrome')
    : process.platform === 'win32' ? join(process.env.LOCALAPPDATA || join(home, 'AppData', 'Local'), 'Google', 'Chrome', 'User Data')
      : process.env.CHROME_USER_DATA_DIR || join(process.env.CHROME_CONFIG_HOME || process.env.XDG_CONFIG_HOME || join(home, '.config'), 'google-chrome');
  try {
    const [port, path] = readFileSync(join(data, 'DevToolsActivePort'), 'utf8').split(/\r?\n/u).map(line => line.trim());
    if (port && /^[1-9]\d{0,4}$/u.test(port) && Number(port) <= 65535 && path
      && /^\/devtools\/browser(?:\/[0-9a-f-]{36})?$/iu.test(path)) return 'ws://127.0.0.1:' + port + path;
  } catch { /* Chrome may not be running or listening. */ }
}

export function windows(browserHost?: BrowserHost) {
  return Object.freeze({
    startChrome(path: string, args: string[]) { return spawn(path, args, { stdio: 'ignore' }) },
    debugPage(address: URL) { return new WebSocket(address) },
    chromeEndpoint,
    openEmbedded: (...args: Parameters<BrowserHost['create']>) => browserHost?.create(...args),
  });
}
export type WindowEnvironment = ReturnType<typeof windows>;
