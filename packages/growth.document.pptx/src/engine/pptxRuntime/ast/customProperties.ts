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
