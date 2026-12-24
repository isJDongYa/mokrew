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
import { renderMarkdown } from './markdown.js';

export interface StreamingMarkdownOptions {
  width?: number;
}

export interface StreamingMarkdownPushResult {
  stable: string[];
  tail: string[];
}

export class StreamingMarkdown {
  private source = '';
  private emittedStableLines = 0;

  constructor(private readonly options: StreamingMarkdownOptions = {}) {}

  pushDelta(delta: string): StreamingMarkdownPushResult {
    this.source += delta;
    const { completeSource, tailSource } = splitCompleteSource(this.source);
    const stableRendered = completeSource
      ? renderMarkdown(completeSource, this.options).lines.map((entry) => entry.plainText)
      : [];
    const stable = stableRendered.slice(this.emittedStableLines);
    this.emittedStableLines = stableRendered.length;
    const tail = tailSource ? renderMarkdown(tailSource, this.options).lines.map((entry) => entry.plainText) : [];
    return { stable, tail };
  }

  finalize(): string[] {
    const rendered = renderMarkdown(this.source, this.options).lines.map((entry) => entry.plainText);
    const remaining = rendered.slice(this.emittedStableLines);
    this.emittedStableLines = rendered.length;
    return remaining;
  }

  reset(): void {
    this.source = '';
    this.emittedStableLines = 0;
  }
}

function splitCompleteSource(source: string): { completeSource: string; tailSource: string } {
  const lastNewline = source.lastIndexOf('\n');
  if (lastNewline === -1) {
    return { completeSource: '', tailSource: source };
  }
  return {
    completeSource: source.slice(0, lastNewline),
    tailSource: source.slice(lastNewline + 1),
  };
}
