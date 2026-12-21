import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { wordShapeTextNode } from './shapeLabel.js';
import { wordPartNamespaces } from './wordMarkup.js';
import type { NativeElement as Element } from './wordNodes.js';
import type { DocxXmlPart } from './xmlPart.js';

type Decision = {selected:number|'fallback'|null; choices:readonly {requires:readonly {namespace:string}[]}[]};
const elements:(node:Element, uri?:string, local?:string)=>Element[] = childOoxmlElements;
function only(node:Element|undefined, uri:string, local?:string) {
  if (!node) return;
  const [item,extra] = elements(node);
  if (item && !extra && item.name.namespaceUri===uri && (!local || item.name.localName===local)) return item;
}

// Restrict the editable slot to a direct, single shape. Never descend into a
// nested choice or an opaque wrapper to find something that looks like a label.
function simpleLabel(choice:Element) {
  const drawing = elements(choice)[0];
  const w = drawing?.name.namespaceUri;
  if (w!==ns.wordprocessingml && w!==ns.strictWordprocessingml || !only(choice,w,'drawing')) return;
  const wp = w===ns.wordprocessingml ? ns.wordprocessingDrawing : ns.strictWordprocessingDrawing;
  const a = w===ns.wordprocessingml ? ns.drawingml : ns.strictDrawingml;
  const anchor = only(drawing,wp);
  if (!anchor || !['anchor','inline'].includes(anchor.name.localName)) return;
  const [graphic,extra] = elements(anchor,a,'graphic');
  const data = only(graphic,a,'graphicData');
  const shape = only(data,ns.wordprocessingShape,'wsp');
  if (extra || !shape || getOoxmlAttribute(data,'','uri')!==ns.wordprocessingShape) return;
  const [story,other] = elements(shape,ns.wordprocessingShape,'txbx');
  const paragraph = only(only(story,w,'txbxContent'),w,'p');
  const label = wordShapeTextNode(shape);
  if (other || !paragraph || !label || label.children.length!==1 || label.children[0]?.kind!=='text') return;
  return {paragraph,label};
}

// A mixed AlternateContent also protects the complete inactive branches. For
// a recognized active shape retain the entire wrapper, the label's formatting,
// unknown attributes, identity and relationships. Only its text, preservation
// of spaces and native text revision are managed by the label editor.
export function labelProjection(part:DocxXmlPart, protectedChoices:ReadonlySet<object>) {
  const projected = new WeakMap<object,object>();
  try {
    // Use the full reader profile. An earlier choice requiring an optional
    // codec makes selection uncertain, so leave the whole alternative pinned.
    processMarkupCompatibility(part.tree,wordPartNamespaces(),{validateOrder:true,
      onAlternate({selected,choices}:Decision, node:Element) {
        if (!protectedChoices.has(node)) return;
        projected.set(node,{...node,requirements:choices.map(choice=>choice.requires)});
        if (typeof selected!=='number') return;
        const required = choices[selected]?.requires;
        const choice = elements(node,ns.markupCompatibility,'Choice')[selected];
        if (!choice || required?.length!==1 || required[0]?.namespace!==ns.wordprocessingShape) return;
        const slot = simpleLabel(choice);
        if (!slot) return;
        const {label,paragraph} = slot;
        projected.set(label,{...label,children:[],attributes:label.attributes.filter(a=>
          a.name.namespaceUri!==ns.xml || a.name.localName!=='space' || a.value!=='preserve')});
        if (getOoxmlAttribute(paragraph,ns.word2010,'paraId')) {
          for (const a of paragraph.attributes) if (a.name.namespaceUri===ns.word2010 &&
            a.name.localName==='textId' && /^[0-9a-f]{8}$/iu.test(a.value)) projected.set(a,{...a,value:''});
        }
      },
    });
    return projected;
  } catch {
    // A malformed or unsupported part is still retained verbatim.
    return;
  }
}
