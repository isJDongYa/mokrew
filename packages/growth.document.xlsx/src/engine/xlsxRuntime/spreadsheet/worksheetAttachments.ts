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
import {createHash} from 'node:crypto';
import {posix} from 'node:path';
import {OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/namespaces';
import {readXlsxPackageGraph} from '../opc/partTrees.js';
import {childOoxmlElements, getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {ooxmlContentTypeForPart} from '@mokrew/document/opc/ooxml/packageModel';
import {parseXlsxObjectAnchor, xlsxObjectFlag} from './objectAnchor.js';

type Element = {name:{namespaceUri:string;localName:string};children:{kind:string;value?:string}[]};
type Context = {worksheetPart:string;stableSheetId:string;spreadsheetNamespace:string;
    relationshipAttributeNamespace:string;documentRelationshipNamespace:string};
type Drawing = {kind:string;numericId:number;name?:string;resourcePartPath?:string;
    attachmentPartPath?:string;resourceDiagnostic?:unknown};
type Link = {id:string;type:string;targetMode:string;resolvedTarget:string};
type Issue = {code:string;message:string;shapeId?:number;relationshipId?:string};
type Entries = ReadonlyMap<string,Uint8Array>;
const attr = (el:Element|undefined,key:string,ns=''):string|undefined => getOoxmlAttribute(el,ns,key);

// P1 §15.2.10–11, §18.3.1.56/.59. Read only the owning relationship and its
// original bytes. Do not open embedded packages, resolve links or load OLE.
export function bindXlsxWorksheetAttachments<T extends Drawing>(entries:Entries, root:Element, context:Context, drawings:readonly T[]) {
    const {spreadsheetNamespace:ns,documentRelationshipNamespace:office,relationshipAttributeNamespace:r,worksheetPart} = context;
    const groups:Element[] = childOoxmlElements(root,ns,'oleObjects');
    if (!groups.length) return {drawings};
    const graph = readXlsxPackageGraph(entries);
    const outbound = new Map<string,readonly Link[]>(graph.relationshipSets.map((set:{sourcePart:string;relationships:readonly Link[]}) =>
        [set.sourcePart,set.relationships]));
    const links = new Map((outbound.get(worksheetPart)??[]).map(link=>[link.id,link]));
    const shapes = new Map(drawings.map(drawing=>[drawing.numericId,drawing]));
    const records:Element[] = groups.flatMap(group=>childOoxmlElements(group,ns,'oleObject'));
    const ids = new Set<number>(), duplicates = new Set<number>();
    for (const record of records) {
        const shape = Number(attr(record,'shapeId'));
        if (ids.has(shape)) duplicates.add(shape);
        ids.add(shape);
    }
    const issues:Issue[] = [];
    const digests = new Map<string,string>();
    function hash(path:string) {
        const bytes = entries.get(path);
        if (!bytes) return undefined;
        let digest = digests.get(path);
        if (!digest) {
            digest = createHash('sha256').update(bytes).digest('hex');
            digests.set(path,digest);
        }
        return digest;
    }
    if (groups.length!==1 || !records.length)
        issues.push({code:'XLSX_OLE_DECLARATION',message:'工作表嵌入对象集合为空或重复。'});
    const objects = records.map((record,index)=>{
        const raw = attr(record,'shapeId')?.trim()??'', shapeId = Number(raw);
        const relationshipId = attr(record,'id',r), relation = relationshipId ? links.get(relationshipId) : undefined;
        const link = attr(record,'link'), progId = attr(record,'progId');
        const kind = relation?.type===office+'/package' ? 'package' : 'oleObject';
        const drawing = shapes.get(shapeId);
        const initial = issues.length;
        const problem = (code:string,message:string,id=relationshipId) => {
            issues.push({code,message,...(Number.isSafeInteger(shapeId)&&{shapeId}),...(id&&{relationshipId:id})});
        };
        if (!/^\+?\d+$/u.test(raw) || shapeId>0xffffffff || duplicates.has(shapeId))
            problem('XLSX_OLE_DECLARATION','嵌入对象的 shapeId 缺失、重复或超出范围。');
        const props:Element[] = childOoxmlElements(record,ns,undefined);
        const objectPr = props[0];
        const dvAspect = attr(record,'dvAspect')??'DVASPECT_CONTENT';
        const oleUpdate = attr(record,'oleUpdate');
        if (!['DVASPECT_CONTENT','DVASPECT_ICON'].includes(dvAspect) ||
            (oleUpdate!==undefined && (!['OLEUPDATE_ALWAYS','OLEUPDATE_ONCALL'].includes(oleUpdate) || link===undefined)))
            problem('XLSX_OLE_DECLARATION','嵌入对象的显示方式或链接更新方式无效。');
        let anchor: ReturnType<typeof parseXlsxObjectAnchor> | undefined,autoLoad: boolean | undefined,properties: Readonly<{ [k: string]: boolean; }> | undefined;
        try {
            autoLoad = xlsxObjectFlag(record,'autoLoad');
            if (objectPr) {
                if (props.length!==1 || objectPr.name.localName!=='objectPr') throw new Error('Invalid XLSX objectPr');
                const defaults = {locked:true,defaultSize:true,print:true,disabled:false,uiObject:false,autoFill:true,autoLine:true,autoPict:true,dde:false};
                properties = Object.freeze(Object.fromEntries(Object.entries(defaults).map(([flag,value]) =>
                    [flag,xlsxObjectFlag(objectPr,flag,value)])));
                // Older producers sometimes qualify from/to as SpreadsheetML.
                // Normalize only the read projection, retaining the original tree.
                const host = childOoxmlElements(objectPr,ns,'anchor')[0];
                const legacy:Element[] = host ? childOoxmlElements(host,ns,undefined) : [];
                if (legacy.length===2 && legacy[0]?.name.localName==='from' && legacy[1]?.name.localName==='to') {
                    const namespaceUri = ns===OOXML_NAMESPACE.strictSpreadsheetml ?
                        OOXML_NAMESPACE.strictSpreadsheetDrawing : OOXML_NAMESPACE.spreadsheetDrawing;
                    const markers = legacy.map(n=>({...n,name:{...n.name,namespaceUri}}));
                    anchor = parseXlsxObjectAnchor({...objectPr,children:[{...host,children:markers} as typeof host & {kind:string;children:Element[]}]});
                    problem('XLSX_OLE_DECLARATION','对象锚点起止标记使用工作表命名空间，已按兼容布局读取。');
                } else anchor = parseXlsxObjectAnchor(objectPr);
            }
        } catch (error) {
            problem('XLSX_OLE_DECLARATION',String(error instanceof Error?error.message:error));
        }
        if (relation && relation.type!==office+'/'+kind)
            problem('XLSX_OLE_RELATIONSHIP','嵌入对象的关系类型不是 oleObject 或 package。');
        const external = relation?.targetMode==='External';
        const path = relation?.targetMode==='Internal' && relation.type===office+'/'+kind ? relation.resolvedTarget : undefined;
        const data = path ? entries.get(path) : undefined;
        if ((!relation && (relationshipId!==undefined || link===undefined)) || (path && !data))
            problem('XLSX_OLE_RESOURCE','找不到嵌入对象的关系或内部载荷。');
        if (path && outbound.get(path)?.some(edge=>edge.type.startsWith(office+'/') && edge.type!==office+'/hyperlink'))
            problem('XLSX_OLE_RELATIONSHIP','嵌入对象或嵌入包包含超出超链接范围的标准关系。');

        // Some producers put an image edge on objectPr. Preserve and expose
        // that preview independently of the optional object persistence edge.
        const propertyId = attr(objectPr,'id',r);
        const property = propertyId ? links.get(propertyId) : undefined;
        let preview = drawing?.resourcePartPath;
        if (propertyId!==undefined) {
            if (property?.type===office+'/image') {
                problem('XLSX_OLE_PREVIEW_EXTENSION','objectPr 的关系指向预览图，按已有兼容写法保留。',propertyId);
                if (property.targetMode==='Internal') preview = property.resolvedTarget;
            } else if (!property || property.type!==office+'/oleObject') {
                problem('XLSX_OLE_RELATIONSHIP','objectPr 的持久化关系缺失或类型不匹配。',propertyId);
            }
        }
        if (drawing?.resourceDiagnostic || (preview && (!entries.has(preview) ||
            !ooxmlContentTypeForPart(graph.contentTypes,preview)?.startsWith('image/'))))
            problem('XLSX_OLE_RESOURCE','嵌入对象的预览图不可用。',propertyId);
        const name = attr(objectPr,'altText') || drawing?.name || (path && posix.basename(path));
        const blocked = issues.slice(initial).some(item=>item.code!=='XLSX_OLE_PREVIEW_EXTENSION');
        return Object.freeze({
            id:context.stableSheetId+':embedded:'+(duplicates.has(shapeId)||!raw?'index-'+index:shapeId),
            kind,shapeId,relationshipId,progId,dvAspect,autoLoad,oleUpdate,external,
            ...(link!==undefined && {linked:true}),...(name&&{name}),...(blocked&&{unavailable:true}),
            ...(path && {partPath:path,contentType:ooxmlContentTypeForPart(graph.contentTypes,path),
                ...(data && {partBytes:data.byteLength,partSha256:hash(path)})}),
            ...(propertyId!==undefined&&{propertyRelationshipId:propertyId}),
            ...(preview&&{previewPartPath:preview,previewSha256:hash(preview)}),
            ...(anchor&&{anchor}),...(properties&&{properties}),
        });
    });
    const byShape = new Map(objects.map(obj=>[obj.shapeId,obj]));
    const bound = drawings.map(drawing=>{
        const attachment = byShape.get(drawing.numericId);
        return attachment && drawing.kind==='attachment' && drawing.attachmentPartPath===attachment.partPath
            ? Object.freeze({...drawing,attachment}) : drawing;
    });
    return {drawings:Object.freeze(bound),embeddedObjects:Object.freeze(objects),
        ...(issues.length&&{embeddedDiagnostics:Object.freeze(issues.map(item=>Object.freeze(item)))})};
}
