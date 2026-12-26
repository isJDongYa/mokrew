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
import { trait } from '@mokrew/trait';
import type { CanvasEnvironment, CredentialEnvironment, FileEnvironment, ManagedCredentialEnvironment, NetworkEnvironment, ProcessEnvironment, WindowEnvironment } from './environment.js';
import type * as Programs from '@mokrew/sand.process/programs';
export type ProgramEnvironment = typeof Programs;

export const file = trait<FileEnvironment>('sand.file', 'call',
  'createReadStream', 'existsSync', 'mkdirSync', 'readFileSync', 'readdirSync', 'realpathSync', 'renameSync', 'rmSync', 'statSync', 'unlinkSync', 'atomicWrite');
export const mobileFileReader = trait<Pick<FileEnvironment, 'readFileSync' | 'readdirSync' | 'realpathSync' | 'statSync'>>(
  'sand.file', 'call', 'readFileSync', 'readdirSync', 'realpathSync', 'statSync');
export const fileReader = trait<Pick<FileEnvironment, 'readFileSync'>>('sand.file', 'call', 'readFileSync');
export const processSand = trait<ProcessEnvironment>('sand.process', 'mixed', 'spawn', 'openTerminal', 'startCommand');
export const interactiveTerminalSand = trait<Pick<ProcessEnvironment, 'supportsPty' | 'openShellTerminal' | 'terminalApplications' | 'launchExternalTerminal'>>(
  'sand.interactive-terminal', 'mixed', 'supportsPty', 'openShellTerminal', 'terminalApplications', 'launchExternalTerminal');
export const processPipe = trait<Pick<ProcessEnvironment, 'openPipe'>>('sand.process', 'mixed', 'openPipe');
export const processProbe = trait<Pick<ProcessEnvironment, 'probeCommand'>>('sand.process.probe', 'call', 'probeCommand');
export const programSand = trait<ProgramEnvironment>('sand.programs', 'mixed', 'programHost', 'programCandidates', 'inspectProgram', 'shellLaunch');
export const net = trait<NetworkEnvironment>('sand.network', 'stream', 'request');
export const windowSand = { ...trait<WindowEnvironment>('sand.window', 'mixed',
  'hasEmbedded', 'chromeCandidate', 'prepareChromeExtension', 'debugPage', 'chromeEndpoint', 'openEmbedded'), version: 4 };
export const canvasSand = trait<CanvasEnvironment>('sand.canvas', 'call', 'context');
export const credential = trait<CredentialEnvironment>('sand.credentials', 'call', 'get', 'put');
export const managedCredential = trait<ManagedCredentialEnvironment>('sand.credentials', 'call', 'get', 'put', 'remove');
