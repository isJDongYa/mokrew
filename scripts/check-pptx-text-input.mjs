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
export const slideTextEditor = '[data-slide-inline-editor]';
export const slideFormatInput = label => `.document-ribbon [data-slide-format-input][aria-label="${label}"]`;

export async function enterSlideFormat({ call, evaluate, ui, until }, selector, value) {
  const field = ui(selector + ':not(:disabled)');
  await until(() => evaluate(`Boolean(${field})`), 'show editable slide format ' + selector);
  await evaluate(`(() => {
    const input = ${field};
    input.focus();
    input.select();
  })()`);
  await call('Input.insertText', { text: value });
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  }
}

export function selectSlideText(editor, start, end = start) {
  return `(() => {
    const root = ${editor};
    if (root instanceof HTMLTextAreaElement) {
      root.setSelectionRange(${start}, ${end});
      root.dispatchEvent(new Event('select', { bubbles: true }));
      return;
    }
    const point = offset => {
      const runs = [...root.querySelectorAll('[data-slide-text-offset]')];
      const run = runs.find(span => Number(span.dataset.slideTextOffset) + Number(span.dataset.slideTextLength) >= offset) ?? runs.at(-1);
      const text = document.createTreeWalker(run, NodeFilter.SHOW_TEXT);
      let remaining = Math.max(0, offset - Number(run.dataset.slideTextOffset));
      for (let node = text.nextNode(); node; node = text.nextNode()) {
        if (remaining <= node.length) return [node, remaining];
        remaining -= node.length;
      }
      return [run, run.childNodes.length];
    };
    const [first, left] = point(${start});
    const [last, right] = point(${end});
    window.getSelection().setBaseAndExtent(first, left, last, right);
  })()`;
}

export async function replaceSlideTextInput({ call, evaluate, ui }, selector, text) {
  await evaluate(`(() => {
    const editor = ${ui(selector)};
    editor.focus();
    window.getSelection().selectAllChildren(editor);
  })()`);
  await call('Input.insertText', { text });
  await commitSlideText({ call });
}

// Plain Enter adds a paragraph. Use the explicit keyboard command when a
// test needs to leave the editor and inspect the newly committed revision.
export async function commitSlideText({ call }) {
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, modifiers: 2 });
  }
}

// Exercise the same keyboard route used by an author entering text on canvas.
export async function typeInSlideShape(ctx, surface, shapeId, start, text, end = start) {
  const { call, ui, until, evaluate } = ctx;
  const owner = surface + ' [data-slide-shape="' + shapeId + '"]';
  const editor = ui(owner + ' ' + slideTextEditor);
  await until(() => evaluate('!!' + ui(owner)), 'slide shape ready');
  await evaluate(ui(owner) + '.focus({preventScroll:true})');
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', {type, key: 'F2', code: 'F2', windowsVirtualKeyCode: 113});
  }
  await until(() => evaluate('document.activeElement===' + editor), 'editing slide shape');
  await evaluate(selectSlideText(editor, start, end));
  await call('Input.insertText', {text});
  await commitSlideText(ctx);
}
