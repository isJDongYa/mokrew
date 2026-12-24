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
export function attachmentThumbnail(name: string, style: 'document'|'note' = 'document'): string {
  const canvas = document.createElement('canvas');
  canvas.width = 420;
  canvas.height = 68;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('Attachment preview is unavailable');
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.strokeStyle = '#c8d0dc';
  context.strokeRect(1, 1, canvas.width - 2, canvas.height - 2);
  context.strokeStyle = '#526682';
  context.lineWidth = 2;
  context.beginPath();
  context.moveTo(21, 17);
  context.lineTo(37, 17);
  context.lineTo(46, 26);
  context.lineTo(46, 51);
  context.lineTo(21, 51);
  context.closePath();
  context.moveTo(37, 17);
  context.lineTo(37, 26);
  context.lineTo(46, 26);
  if (style === 'note') {
    context.strokeStyle='#036855';
    for(const y of [31,37,43]){context.moveTo(26,y);context.lineTo(40,y)}
  }
  context.stroke();
  context.fillStyle = '#202938';
  context.font = '22px system-ui';
  context.textBaseline = 'middle';
  let visible = name;
  if (context.measureText(name).width > 342) {
    const characters = Array.from(name);
    while (characters.length && context.measureText(characters.join('') + '…').width > 342) characters.pop();
    visible = characters.join('') + '…';
  }
  context.fillText(visible, 58, 35);
  return canvas.toDataURL('image/png').split(',', 2)[1] ?? '';
}
