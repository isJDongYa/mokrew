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
import {isPdfDict,isPdfName,isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {createPdfRenderDocument} from '../pdfEngine.js';
import type {createPdfDocumentAst} from './pdfDocumentAst.js';

type Ast=ReturnType<typeof createPdfDocumentAst>;
type Dict={entries:Record<string,unknown>};
type Options={signal?:Pick<AbortSignal,'throwIfAborted'>};
const catalogKeys=new Set(('Type Version Pages PageLabels Names Dests ViewerPreferences PageLayout PageMode Outlines Threads OpenAction AA URI AcroForm Metadata StructTreeRoot MarkInfo Lang SpiderInfo OutputIntents OCProperties Perms Legal Requirements Collection NeedsRendering DSS AF DPartRoot AssociatedFiles Extensions PieceInfo').split(' '));
const media=new Set(['Screen','Movie','Sound','RichMedia','3D']);
const marks=new Set(['PrinterMark','TrapNet','Projection','Watermark']);
const name=(v:unknown)=>isPdfName(v)?(v).value:undefined;

// This is a capability report for an unrelated text edit on an ordinary
// save. Destructive exports and re-encoding a payload have different rules.
// The native node remains the address of the owning dictionary even where
// the extension is a direct value with no object number of its own.
export function restrictedPdfObjects(ast:Ast,offset:number,limit:number,options:Options) {
  const items:unknown[]=[];
  const {structure}=createPdfRenderDocument(ast);
  const engineering=structure.profileDeclarations?.some(p=>
    p.family==='PDF/E'||p.label==='PDF/A-4e');
  const resolve=(v:unknown):Dict|undefined=>{
    const value=ast.model.resolve(v);
    return isPdfDict(value)?value:undefined;
  };
  let total=0;
  for(const node of ast.objectNodes.values()) {
    options.signal?.throwIfAborted();
    const value=isPdfStream(node.value)?node.value.dict:node.value;
    if(!isPdfDict(value))continue;
    const e=value.entries;
    const type=name(e.Type),sub=name(e.Subtype);
    function add(feature:string,path:string[],display:string,query:string,reason:string,target?:unknown) {
      const index=total++;
      if(index<offset||items.length>=limit)return;
      items.push({nodeId:node.meta.nodeId,ref:node.ref,path,
        ...(isPdfRef(target)?{target}:{}),feature,preserve:'native-on-unrelated-save',display,query,
        edit:'unsupported',reason});
    }
    if(e.XFA!==undefined || type==='Catalog' && isPdfDict(e.AcroForm) && e.AcroForm.entries.XFA!==undefined) {
      const direct=e.XFA===undefined;
      const xfa=structure.acroForm?.xfa;
      add('XFA',direct?['AcroForm','XFA']:['XFA'],xfa?.staticPages?.length?'static-fallback':'no-dynamic-layout',
        'packet-descriptors','不能执行或重新排版 XFA，静态兼容页仅代表已存在的页面',direct && isPdfDict(e.AcroForm)?e.AcroForm.entries.XFA:e.XFA);
    }
    if(sub && (media.has(sub)||marks.has(sub)) && (type==='Annot'||e.Rect!==undefined)) {
      const ap=resolve(e.AP)?.entries.N;
      const normal=ap && ast.model.resolve(ap);
      const display=isPdfStream(normal)||isPdfDict(normal)?'authored-appearance-only':'no-authored-appearance';
      add(sub,[],display,'annotation-dictionary',media.has(sub)
        ? '此处只报告页面静态外观与媒体描述，不播放、不修改嵌入载荷'
        : '只读取印刷标记、投影或水印的原生属性，不能重建专用参数');
    }
    if(type==='Catalog') {
      if(engineering && e.Metadata) add('engineering-profile',['Metadata'],'none','profile-declaration',
        '声明来自元数据，未验证工程合规性，也不能按工程标准编辑',e.Metadata);
      for(const key of Object.keys(e)) {
        if(!catalogKeys.has(key))add('private-dictionary',[key],'none','native-value','未知目录项仅保留原始结构和引用关系',e[key]);
      }
    }
    if(e.Extensions!==undefined) add('Extensions',['Extensions'],'none','native-value','扩展声明不能证明已实现扩展功能',e.Extensions);
    if(e.PieceInfo!==undefined) add('PieceInfo',['PieceInfo'],'none','native-value','原应用私有数据无对应编辑器',e.PieceInfo);
    if(e.VP!==undefined || type==='Viewport'||sub==='GEO'||e.GEO!==undefined) {
      const key=e.VP!==undefined?'VP':e.GEO!==undefined?'GEO':undefined;
      add('geospatial',key?[key]:[],'page-graphics-only','native-value','保留投影及测量参数，不执行测绘坐标修改',key?e[key]:undefined);
    }
    if(type==='3D'||type==='3DView'||type==='3DMeasure'||type==='RichMediaContent') {
      add(type,[],'none','native-value','资源本身没有独立页面外观，不能直接改写资源载荷');
    }
  }
  return {items,total,...(offset+items.length<total?{nextOffset:offset+items.length}:{})};
}
