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
export const recipientRuleFixtures = ['docx-78-recipient-selection.docx', 'docx-78-legacy-recipient-selection.docx', 'docx-78-dispatch-list.csv'];

// Derive a second, distinct recipient part. A second reference to the same
// part would only exercise ID handling, not whole-package cardinality.
export function duplicateRecipientPart(parts) {
  const path='word/recipientData.xml';
  parts['word/recipientData2.xml']=parts[path];
  const xml=Buffer.from(parts['[Content_Types].xml']).toString();
  const declaration=xml.match(/<Override\b[^>]*PartName="\/word\/recipientData\.xml"[^>]*\/>/u)?.[0];
  if(!declaration)throw new Error('Recipient part declaration missing in fixture');
  parts['[Content_Types].xml']=Buffer.from(xml.replace(declaration,declaration+declaration.replace('Data.xml','Data2.xml')));
}
