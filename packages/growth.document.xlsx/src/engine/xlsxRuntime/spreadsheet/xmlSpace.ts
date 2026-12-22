import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

// Source declarations stay distinct from an inherited or absent value.
export function readXlsxXmlSpace(element:unknown, owner:string):'default'|'preserve'|undefined {
  const value=getOoxmlAttribute(element,OOXML_NAMESPACE.xml,'space');
  if(value!==undefined && value!=='default' && value!=='preserve')
    throw new Error('XLSX '+owner+' xml:space is invalid: '+value);
  return value;
}
