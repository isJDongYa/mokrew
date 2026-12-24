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
import { record } from './values.js';
import type { WebContentsPrintOptions } from 'electron';

type Printer = { name: string; displayName: string };

export function wordPrintOptions(value: unknown, devices: readonly Printer[]): WebContentsPrintOptions {
  if (!record(value)) throw new TypeError('Choose valid Word print settings.');
  const { deviceName, copies, collate, duplex, background } = value;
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
