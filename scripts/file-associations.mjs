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
import { documentExtensions } from '@mokrew/contracts/file-format';

const types = [
  {
    name: 'Word document', format: 'docx', extensions: documentExtensions.docx,
    apple: ['com.microsoft.word.doc', 'org.openxmlformats.wordprocessingml.document',
      'org.openxmlformats.wordprocessingml.document.macroenabled', 'org.openxmlformats.wordprocessingml.template',
      'org.openxmlformats.wordprocessingml.template.macroenabled'],
    mime: ['application/msword', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/vnd.ms-word.document.macroenabled.12', 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
      'application/vnd.ms-word.template.macroenabled.12'],
  },
  {
    name: 'Excel workbook', format: 'xlsx', extensions: documentExtensions.xlsx,
    apple: ['org.openxmlformats.spreadsheetml.sheet', 'org.openxmlformats.spreadsheetml.sheet.macroenabled',
      'org.openxmlformats.spreadsheetml.template', 'org.openxmlformats.spreadsheetml.template.macroenabled'],
    mime: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel.sheet.macroenabled.12',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.template', 'application/vnd.ms-excel.template.macroenabled.12'],
  },
  {
    name: 'PowerPoint presentation', format: 'pptx', extensions: documentExtensions.pptx,
    apple: ['com.microsoft.powerpoint.ppt', 'org.openxmlformats.presentationml.presentation',
      'org.openxmlformats.presentationml.presentation.macroenabled', 'org.openxmlformats.presentationml.template',
      'org.openxmlformats.presentationml.template.macroenabled', 'org.openxmlformats.presentationml.slideshow',
      'org.openxmlformats.presentationml.slideshow.macroenabled'],
    mime: ['application/vnd.ms-powerpoint', 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      'application/vnd.ms-powerpoint.presentation.macroenabled.12', 'application/vnd.openxmlformats-officedocument.presentationml.template',
      'application/vnd.ms-powerpoint.template.macroenabled.12', 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
      'application/vnd.ms-powerpoint.slideshow.macroenabled.12'],
  },
  { name: 'PDF', format: 'pdf', extensions: documentExtensions.pdf, apple: ['com.adobe.pdf'], mime: ['application/pdf'] },
  {
    name: 'Text document', extensions: ['.txt', '.md', '.markdown', '.csv', '.tsv', '.json', '.yaml', '.yml', '.xml',
      '.html', '.css', '.js', '.ts', '.jsx', '.tsx', '.py', '.sh', '.log'],
    apple: ['public.plain-text', 'net.daringfireball.markdown', 'public.comma-separated-values-text',
      'public.tab-separated-values-text', 'public.json', 'public.yaml', 'public.xml', 'public.html', 'public.css',
      'com.netscape.javascript-source', 'public.python-script', 'public.shell-script'],
    mime: ['text/plain', 'text/markdown', 'text/csv', 'text/tab-separated-values', 'application/json', 'application/yaml',
      'text/yaml', 'application/xml', 'text/xml', 'text/html', 'text/css', 'text/javascript', 'application/javascript',
      'text/x-python', 'application/x-shellscript'],
  },
  {
    name: 'Image', extensions: ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.bmp', '.tif', '.tiff', '.avif', '.ico'],
    apple: ['public.png', 'public.jpeg', 'org.webmproject.webp', 'com.compuserve.gif', 'com.microsoft.bmp', 'public.tiff',
      'public.avif', 'com.microsoft.ico'],
    mime: ['image/png', 'image/jpeg', 'image/webp', 'image/gif', 'image/bmp', 'image/tiff', 'image/avif', 'image/x-icon'],
    role: 'Viewer',
  },
];

export function fileAssociations(selection) {
  const enabled = selection.browser ? types.filter(item => !item.format || selection.formats.includes(item.format)) : [];
  const mimes = [...new Set(enabled.flatMap(type => type.mime))];
  return {
    macDocumentTypes: enabled.map(type => ({
      CFBundleTypeName: type.name, CFBundleTypeRole: type.role ?? 'Editor',
      LSHandlerRank: 'Alternate', LSItemContentTypes: type.apple,
    })),
    windowsOpenWithExtensions: [...new Set(enabled.flatMap(type => type.extensions))],
    linuxOpenWithMimes: mimes.length ? mimes.join(';') + ';' : '',
  };
}
