import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { editDocxSubtree, type DocxXmlPart } from '../ast/xmlPart.js';
import type { DocxReadAst } from '../ast/agentView.js';

type Node = {
  name?: { localName: string; namespaceUri: string };
  children?: Node[];
  attributes?: { name: NonNullable<Node['name']>; value: string }[];
};
const officeWord = 'http://schemas.microsoft.com/office/word';
const child = (node:Node, name:string, uri:string) =>
  node.children?.findIndex(item=>item.name?.namespaceUri===uri && item.name.localName===name) ?? -1;
const attribute = (node:Node, name:string) =>
  node.attributes?.find(a=>a.name.namespaceUri===node.name?.namespaceUri && a.name.localName===name);

// Locate the exact declaration. The effective settings projection can also
// have come from an alternate branch. Never rewrite all matching descendants.
export function layoutConversion(ast:DocxReadAst) {
  const settings = ast.word.settings as {partPath?:string;compatibilityMode?:string} | undefined;
  const mode = settings?.compatibilityMode;
  if (!mode || !/^1[1-4]$/u.test(mode)) return;
  const part = ast.xmlParts.find(p=>p.path===settings?.partPath);
  if (!part) return;
  const uri = ast.source.standard.profile==='strict' ? ns.strictWordprocessingml : ns.wordprocessingml;
  let parent:Node = part.tree;
  const path:number[]=[];
  for (const name of ['settings','compat']) {
    const i=child(parent,name,uri);
    if (i<0 || parent.children!.filter(n=>n.name?.namespaceUri===uri && n.name.localName===name).length!==1) return;
    parent=parent.children![i]!;
    path.push(i);
  }
  const candidates = (parent.children??[]).flatMap((node,i)=>node.name?.namespaceUri===uri &&
    node.name.localName==='compatSetting' && attribute(node,'name')?.value==='compatibilityMode' &&
    attribute(node,'uri')?.value===officeWord ? [i] : []);
  if (candidates.length!==1 || attribute(parent.children![candidates[0]!]!,'val')?.value!==mode) return;
  path.push(candidates[0]!);
  return {changes:[`settings.compatibilityMode:${mode}->15`], commit(): readonly DocxXmlPart[] {
    const next=editDocxSubtree(part,path,(draft:Node)=>{
      const value=attribute(draft,'val');
      if (value?.value!==mode) throw new Error('Word 兼容模式来源已改变');
      value.value='15';
    });
    return ast.xmlParts.map(item=>item===part ? next : item);
  }};
}
