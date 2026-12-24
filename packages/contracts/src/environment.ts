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
export type { FileEnvironment } from '@mokrew/sand.file/files';
export type { NetworkEnvironment } from '@mokrew/sand.network/network';
export type { ProcessEnvironment } from '@mokrew/sand.process/processes';
export type { BrowserHost, EmbeddedPage, WindowEnvironment } from '@mokrew/sand.window/windows';
export type { CanvasEnvironment } from '@mokrew/sand.canvas/canvas';
export interface CredentialEnvironment {
  get(id: string): string;
  put(value: string, replace?: string): string;
}

export interface ManagedCredentialEnvironment extends CredentialEnvironment {
  remove(id: string): void;
}
