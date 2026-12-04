import { windows } from './windows.js';
import type { BrowserHost } from './windows.js';

export function open(_wiring: unknown, _vault: unknown, browserHost?: BrowserHost) { return windows(browserHost) }
