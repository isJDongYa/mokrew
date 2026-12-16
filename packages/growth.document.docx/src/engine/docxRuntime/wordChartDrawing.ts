import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { NativeElement as Element } from './editor/native/wordNodes.js';

export const selectedChartRelationship = Symbol('selected DOCX chart relationship');
export const chartExNamespace='http://schemas.microsoft.com/office/drawing/2014/chartex';
const family=(chart:string) => chart===ns.strictChart
  ? {drawing:ns.strictDrawingml,relations:ns.strictRelationshipAttributes,shapes:'http://purl.oclc.org/ooxml/drawingml/chartDrawing'}
  : {drawing:ns.drawingml,relations:ns.relationshipAttributes,shapes:ns.chartDrawing};
const elements=(node?:Element) => node?.children.filter((child):child is Element=>child.kind==='element') ?? [];
function one(node:Element|undefined,namespace:string,tag:string) {
  const found=elements(node).filter(c=>c.name.namespaceUri===namespace && c.name.localName===tag);
  return found.length===1 ? found[0] : undefined;
}
const attr=(n:Element|undefined,a:string):string|undefined=>getOoxmlAttribute(n,'',a);
const local=(node?:Element)=>node?.name.localName;

// Distinguish c:chart under a:graphicData from the unrelated CT_Chart in
// the destination part. ChartEx has its own existing reader and writer.
export function wordChartReferenceIssue(placement:Element,ref:Element,type?:string) {
  const chart=ref.name.namespaceUri;
  if (chart===chartExNamespace) {
    const source=placement?.name.namespaceUri;
    if (source!==ns.wordprocessingDrawing && source!==ns.strictWordprocessingDrawing) return 'chart-host';
    const {drawing,relations}=family(source===ns.strictWordprocessingDrawing ? ns.strictChart : ns.chart);
    const data=one(one(placement,drawing,'graphic'),drawing,'graphicData');
    if (!data || one(data,chart,'chart')!==ref || attr(data,'uri')!==chart) return 'chart-host';
    if (!getOoxmlAttribute(ref,relations,'id') || elements(ref).length) return 'chart-reference';
    if (type && type!=='http://schemas.microsoft.com/office/2014/relationships/chartEx') return 'chart-relationship-type';
    return;
  }
  if (chart!==ns.chart && chart!==ns.strictChart) return 'chart-namespace';
  const {drawing,relations}=family(chart);
  const data=one(one(placement,drawing,'graphic'),drawing,'graphicData');
  if (!data || one(data,chart,'chart')!==ref || attr(data,'uri')!==chart) return 'chart-host';
  if (!getOoxmlAttribute(ref,relations,'id') || elements(ref).length) return 'chart-reference';
  if (type && type!==relations+'/chart') return 'chart-relationship-type';
}

export function chartDrawingLink(root:Element) {
  const chart=root.name.namespaceUri;
  const nodes=elements(root).filter(n=>local(n)==='userShapes' && n.name.namespaceUri===chart);
  if (!nodes.length) return;
  const {relations}=family(chart);
  const id=nodes.length===1 && !elements(nodes[0]).length && getOoxmlAttribute(nodes[0],relations,'id');
  return {id:typeof id==='string'?id:'',type:relations+'/chartUserShapes'};
}
const objects=new Map([['sp','nvSpPr'],['pic','nvPicPr'],['cxnSp','nvCxnSpPr'],['grpSp','nvGrpSpPr'],['graphicFrame','nvGraphicFramePr']]);
function point(marker:Element|undefined,namespace:string) {
  const value=(key:string) => {
    const children=one(marker,namespace,key)?.children;
    const first=children?.[0];
    const lexical=first?.kind==='text' && children?.length===1 ? first.value.trim() : '';
    return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(lexical) ? Number(lexical) : NaN;
  };
  const x=value('x'),y=value('y');
  if (x>=0 && x<=1 && y>=0 && y<=1) return {x,y};
}

function parts(root:Element,namespace:string) {
  if (root?.name.namespaceUri!==namespace || local(root)!=='userShapes') throw new Error('Wrong DOCX chart drawing root');
  if (getOoxmlAttribute(root,family(namespace).relations,"id")!==undefined) throw new Error("Invalid chart drawing root reference");
  const stride=family(namespace).shapes;
  return elements(root).map(anchor=>{
    if (anchor.name.namespaceUri!==stride || !['relSizeAnchor','absSizeAnchor'].includes(anchor.name.localName))
      throw new Error('Unknown DOCX chart drawing anchor');
    const from=point(one(anchor,stride,'from'),stride);
    const to=point(one(anchor,stride,'to'),stride);
    const ext=one(anchor,stride,'ext');
    const width=Number(attr(ext,'cx')),height=Number(attr(ext,'cy'));
    const relative=local(anchor)==='relSizeAnchor';
    const members=elements(anchor).filter(n=>n.name.namespaceUri===stride && objects.has(n.name.localName));
    const member=members[0],kind=local(member);
    const descriptor=kind ? one(one(member,stride,objects.get(kind)!),stride,'cNvPr') : undefined;
    const id=attr(descriptor,'id'),name=attr(descriptor,'name');
    if (!from || (relative ? !to : !(width>0 && height>0)) || !descriptor || !id || name===undefined || members.length!==1)
      throw new Error('Invalid DOCX chart drawing member');
    const info={id,name,kind,from,...(relative ? {to} : {extentEmu:{width,height}})};
    return {info,descriptor,anchor};
  });
}

export function chartDrawingMembers(root:Element,namespace:string) {
  return parts(root,namespace).map(m=>m.info);
}

type Change={id:string;expectedName:string;name?:string;position?:{x:number;y:number}};
export function editChartDrawing(root:Element,namespace:string,change:Change) {
  const matches=parts(root,namespace).filter(m=>m.info.id===change?.id);
  const match=matches[0];
  if (!match || matches.length!==1 || match.info.name!==change.expectedName)
    throw new Error('A unique current chart drawing member is required');
  const {info,descriptor,anchor}=match;
  if (change.name===undefined && !change.position) throw new Error('Specify a chart member name or position');
  if (change.name!==undefined && (typeof change.name!=='string' || !change.name.trim() || change.name.length>255 ||
      /[\u0000-\u001f\ufffe\uffff]/u.test(change.name))) throw new TypeError('Invalid chart drawing name');
  if (change.position) {
    const {x,y}=change.position;
    const markers=[{tag:'from',x,y}];
    if ('to' in info && info.to) markers.push({tag:'to',x:x+(info.to.x-info.from.x),y:y+(info.to.y-info.from.y)});
    if (!markers.every(m=>[m.x,m.y].every(p=>Number.isFinite(p) && p>=0 && p<=1)))
      throw new RangeError('Chart drawing must remain inside the chart');
    const stride=family(namespace).shapes;
    for(const {tag,x,y} of markers) {
      const marker=one(anchor,stride,tag);
      for(const [key,value] of [['x',x],['y',y]] as const) {
        const target=one(marker,stride,key)!;
        target.children=[{kind:'text',value:String(value)}];
      }
    }
  }
  if(change.name!==undefined) setOoxmlAttribute(descriptor,ooxmlName('','name',''),change.name);
}
