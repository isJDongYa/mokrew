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
export const headingContentsFixtures = ['docx-51-heading-contents.docx'];
export const previousContents = [['Tide board instructions (old)', '2'], ['Permit issuing procedure (old)', '3']];
export const headingContents = [['Check the tide board', '2'], ['Record the reading', '2'], ['Issue access permit', '3'], ['Notify shift supervisor', '3']];

// One native field for each linked page, with its cache in the same hyperlink.
export function linkedContentsPages(xml) {
  const pages = [];
  for (const [, bookmark, runs] of xml.matchAll(/<w:hyperlink w:anchor="(_Toc[0-9A-F]+)"[^>]*>([\s\S]*?)<\/w:hyperlink>/gu)) {
    const start = runs.lastIndexOf('<w:fldChar w:fldCharType="begin"/>');
    if (start < 0 || !xml.includes('w:name="' + bookmark + '"')) continue;
    const field = runs.slice(start);
    const cached = field.match(/<w:fldChar w:fldCharType="separate"\/><\/w:r><w:r>(?:<w:rPr>.+?<\/w:rPr>)?<w:t[^>]*>(\d+)<\/w:t><\/w:r><w:r><w:fldChar w:fldCharType="end"\/><\/w:r>$/u);
    if (cached && field.includes('>PAGEREF ' + bookmark + ' \\h</w:instrText>')) pages.push(cached[1]);
  }
  return pages;
}
