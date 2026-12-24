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
// These glyphs identify file types without shipping vendor logos.
// Preserve theme paths so file-name matching works for existing clients.
const variants = {
  word:['#448aea','text'], powerpoint:['#ec7351','slides'], table:['#3ca779','grid'], pdf:['#e35c62','text'],
  'adobe-illustrator':['#ec9a34','vector'], 'adobe-photoshop':['#439cdd','image'], 'adobe-swc':['#ed716e','code'],
  google:['#488ee9','cloud'], chrome:['#3e9c77','web'], edge:['#369ccc','web'], android:['#45ac81','mobile'],
  firebase:['#e59835','cloud'], azure:['#348cd8','cloud'], 'azure-pipelines':['#378fd9','flow'],
  vscode:['#3686cb','code'], visualstudio:['#9863cd','code'], figma:['#b276db','vector'],
  'github-sponsors':['#dd648d','heart'], gitlab:['#e37838','flow'], docker:['#388fd1','box'],
};
const details = {
  text:'M6 8h4M6 11h6M6 14h5', slides:'M5.5 8h7v5h-7zM9 13v2m-2 0h4',
  grid:'M5.5 8h7v6h-7zM5.5 11h7M8.5 8v6', vector:'M9 7l3.5 4-3.5 4-3.5-4zM9 11v4',
  image:'M5.5 14l2.5-4 2 2 1-1 1.5 3zM11.5 8h.1',
  code:'M7 9l-2 2 2 2m4-4 2 2-2 2M10 8l-2 6',
  cloud:'M6.5 14a2 2 0 0 1 0-4 2.6 2.6 0 0 1 5.1.2 1.9 1.9 0 1 1 .1 3.8z',
  web:'M5 11a4 4 0 1 0 8 0 4 4 0 1 0-8 0M5 11h8M9 7q-3 4 0 8 3-4 0-8',
  mobile:'M6.5 7.5h5v8h-5zM8.7 14h.6', flow:'M6 7v7M6 10l5.5 3V8M10.5 8h2M5 7h2M5 14h2',
  heart:'M9 14.5l-3-3a2 2 0 1 1 3-2.5 2 2 0 1 1 3 2.5z',
  box:'M5.5 9L9 7l3.5 2v4L9 15l-3.5-2zM5.5 9L9 11l3.5-2M9 11v4',
};
export function fileTypeIcon(filename) {
  const id=filename.replace(/\.svg$/u,'');
  if (!Object.hasOwn(variants,id)) return;
  const [color,detail]=variants[id];
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 18 18">
  <path fill="${color}" d="M3 2a1 1 0 0 1 1-1h6l5 5v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"/>
  <path fill="#fff" opacity=".5" d="M10 1v4a1 1 0 0 0 1 1h4z"/>
  <path d="${details[detail]}" fill="none" stroke="#fff" stroke-width="1.1" stroke-linecap="round" stroke-linejoin="round"/>
</svg>\n`;
}
