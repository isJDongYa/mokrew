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
// Drag the real divider. Exiting a maximized dock restores its previous width.
export async function resizeEditorDock({ call, evaluate, until }, targetWidth) {
  const divider = await until(() => evaluate(`(() => {
    const dock = document.querySelector('.dock[data-window="editor"]');
    if (!dock) return;
    const bounds = dock.getBoundingClientRect();
    for (const edge of document.querySelectorAll('.dock > .handle.right[role=separator]')) {
      const box = edge.getBoundingClientRect();
      const x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2;
      const side = edge.parentElement === dock ? 1 : -1;
      if (box.width && Math.abs(x - (side > 0 ? bounds.right : bounds.left)) < 12 && edge.contains(document.elementFromPoint(x,y))) {
        return { x, y, side, width:bounds.width };
      }
    }
  })()`), 'find a draggable divider touching the editor dock');
  const { x, y, side, width } = divider;
  const target = targetWidth(width);
  const dx = (target - width) * side;
  if (Math.abs(dx) > 1) {
    const pointer = (type,x,buttons) => call('Input.dispatchMouseEvent',{ type,x,y,button:'left',buttons,clickCount:1 });
    await pointer('mousePressed',x,1);
    await pointer('mouseMoved',x+dx/2,1);
    await pointer('mouseMoved',x+dx,1);
    await pointer('mouseReleased',x+dx,0);
  }
  const after = await until(async () => {
    const actual = await evaluate('document.querySelector(\'.dock[data-window="editor"]\').getBoundingClientRect().width');
    return Math.abs(actual-target)<=3 && actual;
  }, 'resize the editor dock from '+width+' to '+target+' CSS pixels');
  console.log('Editor dock',JSON.stringify({before:width,after,target}));
  return {before:width,after};
}
