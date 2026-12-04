import type { WebContentsPrintOptions } from 'electron';

type Printer = { name: string; displayName: string };
export type WordPrintSettings = { deviceName: string; copies: number; collate: boolean; duplex: 'simplex' | 'longEdge' | 'shortEdge'; background: boolean };

export function wordPrintOptions(value: unknown, devices: readonly Printer[]): WebContentsPrintOptions {
  if (!value || typeof value !== 'object') throw new TypeError('Choose valid Word print settings.');
  const { deviceName, copies, collate, duplex, background } = value as Partial<WordPrintSettings>;
  if (typeof deviceName !== 'string' || typeof copies !== 'number' || !Number.isSafeInteger(copies) || copies < 1 || copies > 99
    || typeof collate !== 'boolean' || typeof background !== 'boolean'
    || (duplex !== 'simplex' && duplex !== 'longEdge' && duplex !== 'shortEdge')) {
    throw new TypeError('Choose valid Word print settings.');
  }
  if (deviceName && !devices.some(device => device.name === deviceName)) throw new Error('The selected printer is no longer available.');
  return {
    silent: Boolean(deviceName), ...(deviceName ? { deviceName } : {}), copies, collate,
    duplexMode: duplex, printBackground: background, margins: { marginType: 'none' },
  };
}
