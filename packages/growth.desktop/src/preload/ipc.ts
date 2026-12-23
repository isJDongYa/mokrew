import { ipcRenderer } from 'electron';
import type { DesktopConnection, DesktopTab } from '@mokrew/contracts/desktop-bridge';

import { flag, officeWindow, optionalText, record, text, type Guard } from '../values.js';

export function request<Args extends unknown[], Result>(channel: string, check: Guard<Result>) {
  return async (...args: Args): Promise<Result> => {
    const result: unknown = await ipcRenderer.invoke(channel, ...args);
    if (!check(result)) throw new Error('Invalid desktop reply for ' + channel);
    return result;
  };
}

export function notify<Args extends unknown[]>(channel: string) {
  return (...args: Args): Promise<void> => ipcRenderer.invoke(channel, ...args).then(() => {});
}

function connected(value: unknown): value is DesktopConnection<DesktopTab> {
  return record(value) && text(value.token) && flag(value.local)
    && optionalText(value.browserHostToken) && optionalText(value.scope)
    && (value.officeWindow === undefined || officeWindow(value.officeWindow));
}
export const connection = request<[], DesktopConnection<DesktopTab>>('mokrew/connection', connected);
