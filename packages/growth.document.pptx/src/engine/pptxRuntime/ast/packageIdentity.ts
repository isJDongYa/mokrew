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
export const MAIN_CONTENT_TYPES = Object.freeze({
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml': 'pptx',
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml': 'potx',
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml': 'ppsx',
  'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml': 'pptm',
  'application/vnd.ms-powerpoint.template.macroEnabled.main+xml': 'potm',
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml': 'ppsm',
} as const);

type PackageIdentity = typeof MAIN_CONTENT_TYPES[keyof typeof MAIN_CONTENT_TYPES];

export function pptxCopyIdentity(target:string,source:PackageIdentity) {
  const format=target.match(/\.(pptx|potx|ppsx|pptm|potm|ppsm)$/iu)?.[1]?.toLowerCase();
  const contentType=Object.entries(MAIN_CONTENT_TYPES).find(([,kind])=>kind===format)?.[0];
  if (!format || !contentType) throw new Error('请选择演示文稿、模板或放映格式的 OOXML 文件名。');
  if (format.endsWith('m')!==source.endsWith('m')) throw new Error('不能通过另存副本更改启用宏的文稿类型。');
  return format===source ? undefined : Object.freeze({format,contentType});
}
