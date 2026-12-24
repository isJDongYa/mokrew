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
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import type { DocumentFields } from '@mokrew/contracts/document-engine';

/** A device is scoped to the format provider's environment bond. Parsed content
 * and authored positions never need a live graphics device. */
export class DocumentDevice implements CanvasEnvironment {
  constructor(private readonly canvas: CanvasEnvironment | undefined,
    readonly capability: string, readonly required: (request: DocumentFields) => boolean) {}

  async context(signal?: AbortSignal) {
    signal?.throwIfAborted();
    try {
      if (this.canvas) return await this.canvas.context(signal);
    } catch (cause) {
      signal?.throwIfAborted();
      throw this.unavailable(cause);
    }
    throw this.unavailable();
  }

  private unavailable(cause?: unknown) {
    return Object.assign(new Error(this.capability + '不可用，请检查绘制环境。', { cause }),
      { code: 'DOCUMENT_DEVICE_UNAVAILABLE', capability: this.capability });
  }

  // Check the bond again after deferred work. Keeping the native canvas module
  // or a measured page alive does not keep the authorization alive.
  async run<T>(task: () => Promise<T>, signal?: AbortSignal): Promise<T> {
    signal?.throwIfAborted();
    await this.context(signal);
    signal?.throwIfAborted();
    const result = await task();
    signal?.throwIfAborted();
    await this.context(signal);
    signal?.throwIfAborted();
    return result;
  }

  async available() {
    try { await this.context(); return true }
    catch { return false }
  }
}
