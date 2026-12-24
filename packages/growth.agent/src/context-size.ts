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
import type { ModelMessage, ToolDescription } from '@mokrew/contracts/schema';

export interface InputEstimate {
  conversation: number;
  compression: number;
}

export function calibrate(previous: number, estimated: number, reported?: number): number {
  if (!reported || !Number.isSafeInteger(reported) || reported < 0) return previous;
  const observed = reported / estimated;
  // Raise the estimate when the provider counts more than expected. Ease
  // back gradually, keeping the byte estimate as the conservative baseline.
  return Math.max(1, observed, previous * .9 + observed * .1);
}

export function textCost(value: string): number {
  return Buffer.byteLength(value) / 3;
}

// Include the message envelope and its separator so costs can be added while planning.
export function messageCost(message: ModelMessage): number {
  if (message.role === 'tool' || message.role === 'assistant' || (!message.images?.length && !message.media?.length)) {
    return textCost(JSON.stringify(message)) + 1 / 3;
  }
  const images = (message.images ?? []).reduce((cost, image) => {
    const dimensions = image.dimensions;
    return cost + (dimensions ? 256 + 256 * Math.ceil(dimensions.width / 512) * Math.ceil(dimensions.height / 512)
      : Math.max(512, Math.ceil(image.data.length / 160)));
  }, 0);
  const media = (message.media ?? []).reduce((cost, part) => cost + Math.ceil((part.duration || 1) * (part.type === 'audio' ? 50 : 400)), 0);
  return textCost(JSON.stringify({ ...message, images: undefined, media: undefined })) + 1 / 3 + images + media;
}

export function estimate(system: string, messages: ModelMessage[], tools: ToolDescription[]): number {
  const fixed = textCost(JSON.stringify({ system, messages: [], tools }));
  return Math.ceil(fixed + messages.reduce((cost, message) => cost + messageCost(message), 0) - (messages.length ? 1 / 3 : 0));
}
