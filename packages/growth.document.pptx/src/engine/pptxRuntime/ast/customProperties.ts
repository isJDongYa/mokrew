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
import type { PptxPropertyValue } from './customPropertyValue.js';

export const PPTX_CUSTOM_PROPERTIES_NODE = 'pptx:presentation:custom-properties';

export type PptxCustomProperty = Readonly<{
  name: string;
  propertyId: number;
  formatId: string;
  valueType: string;
  value: import('@mokrew/document/opc/ooxml/index').OoxmlCustomProperty['value'];
  typedValue?: PptxPropertyValue;
}>;
