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
// ISO 32000-1 §14.8.4 and ISO 32000-2 §14.8.4, Annex L and Annex M.
const common = 'Document Part Div Sect NonStruct P H L LI Lbl LBody Table TR TH TD THead TBody TFoot Span Link Annot Form Ruby RB RT RP Warichu WT WP Caption Figure Formula'.split(' ');
const legacy = new Set([...common,'H1','H2','H3','H4','H5','H6',
  ...'Art BlockQuote BibEntry Code Index Note Private Quote Reference TOC TOCI'.split(' ')]);
const modern = new Set([...common, ...'DocumentFragment Aside Artifact Em FENote Strong Sub Title'.split(' ')]);

export function isStandardPdfStructureRole(role: string, namespace: string): boolean {
  return namespace === 'PDF1.7' ? legacy.has(role)
    : namespace === 'PDF2.0' && (modern.has(role) || /^H[1-9][0-9]*$/u.test(role));
}
