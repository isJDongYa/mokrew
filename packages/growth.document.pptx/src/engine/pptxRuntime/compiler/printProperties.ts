// @ts-nocheck
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_PRINT_ATTRIBUTES } from '../ast/printProperties.js';
import { firstChildInNamespace, insertBeforeNamedChildren } from '../presentation/editorXmlSupport.js';
import { openPptxPresentationPropertiesPart } from '../presentation/presentationPropertiesPart.js';

export function writePptxPrintProperties(entries, values, fields) {
  const part = openPptxPresentationPropertiesPart(entries);
  const { settings, profile } = part;
  const namespace = profile.presentationml;
  let print = firstChildInNamespace(settings, 'prnPr', namespace);
  if (!print) {
    print = ooxmlElement(ooxmlName(settings.name.prefix, 'prnPr', namespace));
    insertBeforeNamedChildren(settings, print, ['showPr', 'clrMru', 'extLst']);
  }
  for (const field of fields) {
    const name = PPTX_PRINT_ATTRIBUTES[field];
    if (!name) throw new TypeError('Unknown PPTX print property: ' + field);
    const value = values[field];
    const token = typeof value === 'boolean' ? (value ? '1' : '0') : value;
    setOoxmlAttribute(print, ooxmlName('', name, ''), token);
  }
  part.write();
}
