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
import { optionalField } from '@mokrew/contracts/field-values';
import { renderAnsi } from './render.js';
import { Buffer, diffBuffers } from './buffer.js';
import { styleToAnsi, type Style } from './style.js';

export interface TerminalLike {
  columns?: number;
  rows?: number;
  getColorDepth?: () => number;
  write(chunk: string): boolean;
}

export interface InputLike {
  setRawMode?: (value: boolean) => void;
  resume?: () => void;
  pause?: () => void;
}

export interface TerminalRuntimeOptions {
  stdout: TerminalLike;
  stdin?: InputLike;
  width?: number;
  height?: number;
  screenMode?: 'alternate' | 'main';
  enhancedKeyboard?: boolean;
  bracketedPaste?: boolean;
  captureMouse?: boolean | 'drag';
  clearScrollback?: boolean;
  defaultStyle?: Style;
  colorDepth?: number;
}

export interface CursorOptions {
  x: number;
  y: number;
  visible?: boolean;
}

export interface DrawOptions {
  cursor?: CursorOptions;
  /** Transfer ownership of a frame that the caller will no longer modify. */
  takeBuffer?: boolean;
}

export class TerminalRuntime {
  private previous: Buffer | null = null;
  private started = false;

  constructor(private readonly options: TerminalRuntimeOptions) {
  }

  get width(): number {
    return this.options.width ?? this.options.stdout.columns ?? 80;
  }

  get height(): number {
    return this.options.height ?? this.options.stdout.rows ?? 24;
  }

  start(): void {
    if (this.started) return;
    this.started = true;
    if (this.options.clearScrollback) {
      this.write('\x1b[3J');
    }
    if (this.options.screenMode === 'alternate') {
      this.write('\x1b[?1049h');
    }
    this.clearScreen();
    if (this.options.clearScrollback) {
      this.write('\x1b[3J');
    }
    if (this.options.enhancedKeyboard !== false) {
      this.write('\x1b[>11u');
      this.write('\x1b[>4;2m');
    }
    if (this.options.captureMouse) {
      this.write(this.options.captureMouse === 'drag' ? '\x1b[?1002h' : '\x1b[?1000h');
      this.write('\x1b[?1006h');
      this.write('\x1b[?1007h');
    }
    if (this.options.bracketedPaste) this.write('\x1b[?2004h');
    this.write('\x1b[?25l');
    this.options.stdin?.setRawMode?.(true);
    this.options.stdin?.resume?.();
  }

  destroy(): void {
    if (!this.started) return;
    this.options.stdin?.setRawMode?.(false);
    this.options.stdin?.pause?.();
    if (this.options.enhancedKeyboard !== false) {
      this.write('\x1b[>4;0m');
      this.write('\x1b[<u');
    }
    if (this.options.captureMouse) {
      this.write('\x1b[?1007l');
      this.write('\x1b[?1006l');
      this.write(this.options.captureMouse === 'drag' ? '\x1b[?1002l' : '\x1b[?1000l');
    }
    if (this.options.bracketedPaste) this.write('\x1b[?2004l');
    this.write('\x1b[0m');
    this.write('\x1b[?25h');
    if (this.options.screenMode === 'alternate') {
      this.write('\x1b[?1049l');
    }
    this.started = false;
    this.previous = null;
  }

  draw(next: Buffer, options: DrawOptions = {}): boolean {
    const patches = this.previous ? diffBuffers(this.previous, next) : next.patches();
    let output = renderAnsi(next, patches, {
      ...optionalField('baseStyle', this.options.defaultStyle),
      colorDepth: this.colorDepth(),
    });
    if (options.cursor) {
      output += `\x1b[${options.cursor.y + 1};${options.cursor.x + 1}H`;
      output += options.cursor.visible === false ? '\x1b[?25l' : '\x1b[?25h';
    }
    const ready = !output || this.write(output);
    this.previous = options.takeBuffer ? next : next.clone();
    return ready;
  }

  forceFullRedraw(): void {
    this.previous = null;
    this.clearScreen();
  }

  invalidate(): void { this.previous = null }

  reset(): void { this.invalidate() }

  private write(chunk: string): boolean {
    return this.options.stdout.write(chunk);
  }

  private clearScreen(): void {
    this.write(`${styleToAnsi(this.options.defaultStyle, { colorDepth: this.colorDepth() })}\x1b[2J\x1b[H`);
  }

  private colorDepth(): number {
    return this.options.colorDepth
      ?? this.options.stdout.getColorDepth?.()
      ?? 24;
  }
}
