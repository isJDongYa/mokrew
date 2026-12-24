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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlElementSource, OoxmlXmlElement as Node } from '@mokrew/document/opc/ooxml/index';
import {posix} from 'node:path';
import {sheetAxes,sheetDrawingBox,type SheetLayout} from '@mokrew/document/sheet-layout';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {childOoxmlElements,findOoxmlElements,getOoxmlAttribute,ooxmlName,setOoxmlAttribute,visitOoxmlElements} from '@mokrew/document/opc/ooxml/xmlAst';
import {updateOoxmlRelationships} from '@mokrew/document/opc/ooxml/relationships';
import {updateOoxmlContentTypes} from '@mokrew/document/opc/ooxml/contentTypes';
import {inspectXlsxPartTree,readXlsxPackageGraph,readXlsxPartTree,writeXlsxPartTree,xlsxPartDrafts} from '../opc/partTrees.js';
import {cameraChoice,readWorksheetCamera} from './cameraDrawing.js';

type Entries=Map<string,Uint8Array>;
type Edge={id:string;type:string;resolvedTarget:string;targetMode:string};
type Links={sourcePart:string;relationships:readonly Edge[]};
type Marker={column?:number;row?:number;columnOffset?:number;rowOffset?:number};
type Model={layout:Omit<SheetLayout,'rows'|'columns'> & {rows:Map<number,NonNullable<SheetLayout['rows']>[number]>};columnRanges:SheetLayout['columns']};
const excel='urn:schemas-microsoft-com:office:excel';
const children=(node:OoxmlElementSource,uri?:string,name?:string)=>childOoxmlElements(node,uri,name);
const attr=(node:Node,name:string,uri='')=>getOoxmlAttribute(node,uri,name);
const assign=(node:Node,name:string,value:string)=>setOoxmlAttribute(node,ooxmlName('',name,''),value);
function invalid():never{throw new Error('照相机的图形、兼容对象或图片关系不唯一，无法安全更改。')}
function one<T>(items:T[]):T {return items.length===1?itemAt(items, 0):invalid()}
const child=(node:Node,uri:string,name:string)=>one(children(node,uri,name));
function text(node:Node){
    const item=one(node.children);
    if(item.kind!=='text'&&item.kind!=='cdata')invalid();
    return item;
}

// The DrawingML cNvPr id and the VML shape id belong to separate ID
// spaces. Only cameraTool/@spid binds the two, within one owning sheet.
export function cameraPair(entries:Entries,part:string,root:Node,id:number){
    const xdr=root.name.namespaceUri;
    const owner=one(children(root).filter(node=>(findOoxmlElements(node,xdr,'cNvPr'))
        .some((n:Node)=>Number(attr(n,'id'))===id)));
    const selected=cameraChoice(root,owner,true);
    if(!selected || xdr!==ns.spreadsheetDrawing)invalid();
    const anchor=selected.anchor;
    const picture=child(anchor,xdr,'pic');
    const camera=readWorksheetCamera(picture);
    const spid=camera?.legacyShapeId;
    if(!camera||!/^_x0000_s\d+$/u.test(spid??''))invalid();
    const all=findOoxmlElements(root,ns.drawing2010,'cameraTool');
    one(all.filter(n=>attr(n,'spid')===spid));
    const sets=readXlsxPackageGraph(entries).relationshipSets as readonly Links[];
    const links=(path:string)=>sets.find(s=>s.sourcePart===path)?.relationships??[];
    const incoming=(path:string)=>one(sets.flatMap(set=>set.relationships.filter(r=>r.targetMode==='Internal'&&r.resolvedTarget===path)
        .map(rel=>({from:set.sourcePart,rel}))));
    const drawing=incoming(part);
    const sheetPart=drawing.from,worksheet=readXlsxPartTree(entries,sheetPart);
    const sheet=one(children(worksheet,ns.spreadsheetml,'worksheet'));
    const r=ns.relationshipAttributes;
    if(drawing.rel.type!==r+'/drawing'||attr(child(sheet,ns.spreadsheetml,'drawing'),'id',r)!==drawing.rel.id)invalid();
    const legacy=child(sheet,ns.spreadsheetml,'legacyDrawing');
    const link=one(links(sheetPart).filter(edge=>edge.id===attr(legacy,'id',r)&&edge.type===r+'/vmlDrawing'&&edge.targetMode==='Internal'));
    const vml=link.resolvedTarget;
    if(incoming(vml).from!==sheetPart)invalid();
    const document=readXlsxPartTree(entries,vml);
    const xml=one(children(document,'','xml'));
    const shape=one((findOoxmlElements(xml,ns.vml,'shape')).filter(n=>attr(n,'id')===spid||attr(n,'spid',ns.officeVml)===spid));
    if(!xml.children.includes(shape))invalid();
    const client=child(shape,excel,'ClientData');
    const formula=text(child(client,excel,'FmlaPict'));
    if(attr(client,'ObjectType')!=='Pict'||formula.value.replace(/^=/u,'')!==camera.source)invalid();
    const image=child(shape,ns.vml,'imagedata');
    const rid=one([attr(image,'relid',ns.officeVml),attr(image,'id',r)].filter((s):s is string=>!!s));
    const embed=attr(child(child(picture,xdr,'blipFill'),ns.drawingml,'blip'),'embed',r);
    const target=(path:string,id:string|undefined)=>one(links(path).filter(edge=>edge.id===id&&edge.type===r+'/image'&&edge.targetMode==='Internal')).resolvedTarget;
    if(target(vml,rid)!==target(part,embed)||!entries.has(target(vml,rid)))invalid();
    return {owner,parent:selected.choice,anchor,picture,camera,formula,client,shape,xml,vml,document,rid,links,
        worksheet,sheet,sheetPart,legacy,link,part};
}
type Pair=ReturnType<typeof cameraPair>;

// Release the legacy edge first. Normal DrawingML deletion then releases
// the media only once the last package-wide reference has disappeared.
export function removeCameraPair(entries:Entries,pair:Pair){
    const {xml,shape,vml,document,rid,sheet,sheetPart,worksheet,link,legacy,links}=pair;
    xml.children.splice(xml.children.indexOf(shape),1);
    let shared=false;
    visitOoxmlElements(xml,(node:Node)=>{
        if(node.attributes.some(a=>a.value===rid&&(a.name.namespaceUri===ns.officeVml||
            a.name.namespaceUri===ns.relationshipAttributes)))shared=true;
    });
    if(!shared)updateOoxmlRelationships(entries,vml,{removeIds:[rid]},xlsxPartDrafts(entries));
    const remaining=children(xml).some(n=>!(n.name.namespaceUri===ns.vml&&n.name.localName==='shapetype'||
        n.name.namespaceUri===ns.officeVml&&n.name.localName==='shapelayout'));
    if(remaining||shared||links(vml).some(rel=>rel.id!==rid)){
        writeXlsxPartTree(entries,vml,document);
        return;
    }
    sheet.children.splice(sheet.children.indexOf(legacy),1);
    writeXlsxPartTree(entries,sheetPart,worksheet);
    updateOoxmlRelationships(entries,sheetPart,{removeIds:[link.id]},xlsxPartDrafts(entries));
    entries.delete(vml);
    entries.delete(posix.join(posix.dirname(vml),'_rels',posix.basename(vml)+'.rels'));
    updateOoxmlContentTypes(entries,{overrides:{[vml]:null},cleanupOrphans:true},xlsxPartDrafts(entries));
}

export function moveCameraPair(entries:Entries,pair:Pair,model:Model,anchor:Parameters<typeof sheetDrawingBox>[1]){
    const axes=sheetAxes({...model.layout,rows:[...model.layout.rows.values()],columns:model.columnRanges});
    const {start,width,height}=sheetDrawingBox(axes,anchor);
    if(!(width>0&&height>0))invalid();
    const point=(x:number,y:number)=>{
        const column=axes.columns.at(x),row=axes.rows.at(y);
        return {column,row,columnOffset:x-axes.columns.offset(column),rowOffset:y-axes.rows.offset(row)};
    };
    const from=anchor.from??point(start.x,start.y),to=anchor.to??point(start.x+width,start.y+height);
    // External writes these VML offsets as whole points, while the DrawingML
    // offsets and the picture transform are expressed in EMUs.
    const coords=(p:Marker)=>{
        if(p.column===undefined||p.row===undefined)invalid();
        return [p.column-1,Math.floor((p.columnOffset??0)*.75),p.row-1,Math.floor((p.rowOffset??0)*.75)];
    };
    text(child(pair.client,excel,'Anchor')).value=[...coords(from),...coords(to)].join(',');
    const sizes=new Map([['margin-left',start.x],['margin-top',start.y],['width',width],['height',height]]);
    const style=(attr(pair.shape,'style')??'').split(';').filter(item=>item&&!sizes.has(itemAt(item.split(':'), 0).trim().toLowerCase()));
    for(const [name,pixels] of sizes)style.push(name+':'+Number((pixels*.75).toFixed(3))+'pt');
    assign(pair.shape,'style',style.join(';')+';');
    const xfrm=child(child(pair.picture,ns.spreadsheetDrawing,'spPr'),ns.drawingml,'xfrm');
    const off=child(xfrm,ns.drawingml,'off'),extent=child(xfrm,ns.drawingml,'ext');
    const emu=(v:number)=>String(Math.round(v*9525));
    assign(off,'x',emu(start.x));assign(off,'y',emu(start.y));
    assign(extent,'cx',emu(width));assign(extent,'cy',emu(height));
    writeXlsxPartTree(entries,pair.vml,pair.document);
}

// Call before publishing a changed drawing tree. Use its previous source
// for the identity check, so an already inconsistent pair cannot be healed
// by overwriting a different picture's VML formula.
export function syncCameraReferences(entries:Entries,part:string,document:OoxmlElementSource){
    const root=children(document,ns.spreadsheetDrawing,'wsDr')[0];
    if(!root)return;
    for(const owner of children(root,ns.markupCompatibility,'AlternateContent')){
        const selected=cameraChoice(root,owner);
        if(!selected)continue;
        const picture=child(selected.anchor,ns.spreadsheetDrawing,'pic');
        const next=readWorksheetCamera(picture);
        if (!next) throw new Error('Missing XLSX worksheet camera');
        const id=Number(attr(child(child(picture,ns.spreadsheetDrawing,'nvPicPr'),ns.spreadsheetDrawing,'cNvPr'),'id'));
        const oldRoot=one(children(inspectXlsxPartTree(entries,part),ns.spreadsheetDrawing,'wsDr'));
        const pair=cameraPair(entries,part,oldRoot,id);
        if(pair.camera.source===next.source)continue;
        pair.formula.value=(pair.formula.value.startsWith('=')?'=':'')+next.source;
        writeXlsxPartTree(entries,pair.vml,pair.document);
    }
}
