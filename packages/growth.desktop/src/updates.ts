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
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { DesktopUpdate, ReleaseStatus } from '@mokrew/contracts/desktop-bridge';
import { finite, record, text } from './values.js';

type Identity = { version: string; build: number | undefined };
type Row = { version: string; build: number; status: ReleaseStatus };

function positive(value: unknown): value is number {
  return finite(value) && Number.isSafeInteger(value) && value > 0;
}

function release(row: unknown): row is Row {
  if (!record(row) || !text(row.version) || !/^(?:0|[1-9]\d{0,4})(?:\.(?:0|[1-9]\d{0,4})){2}$/u.test(row.version)) return false;
  const series = row.version.slice(0, row.version.lastIndexOf('.'));
  return positive(row.build) && (row.status === 'dev' || row.status === 'stable')
    && row.url === 'https://mokrew.com/releases/' + series + '#v' + row.version
    && positive(row.size) && text(row.sha256) && /^[0-9a-f]{64}$/u.test(row.sha256);
}

export function desktopUpdate(input: unknown, target: string, local: Identity): DesktopUpdate {
  const { version, build } = local;
  if (!build || !record(input) || input.product !== 'mokrew' || input.target !== target
      || !['available','unavailable'].some(s => s === input.availability)) throw Error('Invalid update response');
  const { installed, recommended, update } = input;
  const identity = { version, build };
  if (input.availability === 'unavailable' && installed === null && update === null && recommended === null) {
    return { ...identity, result: 'unavailable' };
  }
  if (input.availability !== 'available' || !release(recommended)
    || installed !== null && (!release(installed) || installed.version !== version || installed.build !== build)) {
    throw Error('Mismatched installation');
  }
  const current = installed ? { ...identity, status: installed.status } : identity;
  if (update === null) return { ...current, result: installed ? 'current' : 'unknown' };
  if (!release(update) || update.version.localeCompare(version, 'en', { numeric: true }) <= 0
    || (installed?.status === 'stable' && update.status !== 'stable')) throw Error('Invalid update target');
  return { ...current, result: 'available', update: { version: update.version, status: update.status } };
}

// Always identify the local installed tree, including when the workspace runs on another device.
export async function checkApplicationUpdate(local: Identity, profile: string, request = fetch): Promise<DesktopUpdate> {
  const { version, build } = local;
  const os = { darwin: 'mac', win32: 'win', linux: 'linux' }[String(process.platform)];
  const target = os + '-' + process.arch;
  if (!build || !os || !['x64','arm64'].includes(process.arch) || target === 'win-arm64') return { version, result: 'unknown' };
  const path = join(profile, 'last-release-' + target + '-' + version + '.' + build);
  try {
    const url = new URL('https://mokrew.com/api/updates/mokrew/' + target);
    url.searchParams.set('version', version);
    url.searchParams.set('build', String(build));
    const response = await request(url, { redirect: 'error', credentials: 'omit', signal: AbortSignal.timeout(8000) });
    if (!response.ok) throw Error('Cannot check for updates');
    const data: unknown = await response.json();
    const result = desktopUpdate(data, target, local);
    await writeFile(path, result.status ?? '', { mode: 0o600 }).catch(() => {});
    return result;
  } catch {
    const cached = await readFile(path, 'utf8').catch(() => '');
    return { version, build, result: 'offline', ...(cached === 'dev' || cached === 'stable' ? { status: cached } : {}) };
  }
}
