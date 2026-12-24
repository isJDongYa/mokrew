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
import type { Tty } from '@mokrew/contracts/tui';

export function open() {
  let current: Tty | undefined;
  return {
    open(): Tty {
      if (current) throw new Error('本地终端已由另一个界面使用');
      const input = process.stdin;
      const output = process.stdout;
      if (!input.isTTY || !output.isTTY) throw new Error('请在交互式终端运行 tui');
      const originalRaw = input.isRaw;
      const originalPaused = input.isPaused();
      let unlisten: (() => void) | undefined;
      const terminal: Tty = {
        size: () => ({ columns: output.columns || 80, rows: output.rows || 24 }),
        colorDepth: () => output.getColorDepth(),
        enhancedKeyboard: () => /kitty|wezterm|foot|ghostty/i.test([process.env.TERM, process.env.TERM_PROGRAM].join(' ')),
        write: text => output.write(text),
        raw: enabled => { input.setRawMode(enabled || originalRaw) },
        listen(handlers) {
          if (unlisten) throw new Error('本地终端已经在读取输入');
          input.on('data', handlers.data);
          input.on('end', handlers.close);
          input.on('error', handlers.error);
          output.on('error', handlers.error);
          output.on('resize', handlers.resize);
          output.on('drain', handlers.drain);
          process.on('SIGTERM', handlers.close);
          process.on('SIGINT', handlers.close);
          unlisten = () => {
            input.off('data', handlers.data);
            input.off('end', handlers.close);
            input.off('error', handlers.error);
            output.off('error', handlers.error);
            output.off('resize', handlers.resize);
            output.off('drain', handlers.drain);
            process.off('SIGTERM', handlers.close);
            process.off('SIGINT', handlers.close);
            unlisten = undefined;
          };
          input.resume();
          return unlisten;
        },
        close() {
          if (current !== terminal) return;
          current = undefined;
          unlisten?.();
          input.setRawMode(originalRaw);
          if (originalPaused || input.readableFlowing === true) input.pause();
        },
      };
      current = terminal;
      return terminal;
    },
    close() { current?.close() },
  };
}

export function close(provider: ReturnType<typeof open>): void { provider.close() }
