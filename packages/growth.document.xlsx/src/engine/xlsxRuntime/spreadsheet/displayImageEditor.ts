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
import { createHash } from 'node:crypto';
import { posix } from 'node:path';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName, parseOoxmlXml, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree, readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { allocateXlsxPartPath, allocateXlsxRelationshipId } from './metadataPackage.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { linkWorksheetImage, storeWorksheetImage } from './worksheetImageMedia.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { cellImageRelationship, cellImageMime, cellImageNamespace, displayImageNodes, type DisplayImageBinding } from '../compatibility/displayImages.js';
import type { XmlElement } from './xmlMappedFields.js';

type Entries = Map<string, Uint8Array>;
type Edit = { sheetId:string; cell:string; dataBase64:string; mimeType:string; alt?:string };
type Profile = { drawingml:string; relationshipAttributes:string; documentRelationships:string; spreadsheetml:string };
type Inspection = { profile:Profile; parts:{workbook:string}; displayImages?:{partPath?:string} };
type Sheet = { kind:string; partPath:string };
const attr = (node:XmlElement, key:string, value:string) => setOoxmlAttribute(node,ooxmlName('',key,''),value);
const linksFor = (entries:Entries, path:string) =>
    readXlsxPackageGraph(entries).relationshipSets.find(set=>set.sourcePart===path)?.relationships ?? [];

function ensureCatalog(entries:Entries, inspection:Inspection):string {
    if (inspection.displayImages) {
        if (!inspection.displayImages.partPath) throw new Error('Invalid cell image catalog');
        return inspection.displayImages.partPath;
    }
    const workbook = inspection.parts.workbook;
    const directory = posix.dirname(workbook);
    const path = allocateXlsxPartPath(entries,directory,'cellimages');
    const tree = parseOoxmlXml(`<etc:cellImages xmlns:etc="${cellImageNamespace}"/>`,path);
    writeXlsxPartTree(entries,path,tree);
    updateOoxmlContentTypes(entries,{overrides:{[path]:cellImageMime}},xlsxPartDrafts(entries));
    const id = allocateXlsxRelationshipId(linksFor(entries,workbook).map((r:{id:string})=>r.id),'rIdCellImages');
    updateOoxmlRelationships(entries,workbook,{upsert:[{
        id, type:cellImageRelationship, target:posix.relative(directory,path), targetMode:'Internal',
    }]},xlsxPartDrafts(entries));
    return path;
}

// Count formula references in the current XML AST, including other sheets.
// A duplicate reference needs a detached picture, even when the media only has one link.
function exclusive(entries:Entries, inspection:Inspection, sheets:readonly Sheet[], name:string) {
    const namespace = inspection.profile.spreadsheetml;
    const mentions = (node:XmlElement) => node.children.map(n=>n.kind==='element'?'':n.value).join('').includes(name);
    if ((findOoxmlElements(inspectXlsxPartTree(entries,inspection.parts.workbook),namespace,'definedName')).some(mentions)) return false;
    let count = 0;
    for (const sheet of sheets) {
        if (sheet.kind!=='worksheet') continue;
        const formulas = findOoxmlElements(inspectXlsxPartTree(entries,sheet.partPath),namespace,'f');
        for (const formula of formulas) if (mentions(formula) && ++count>1) return false;
    }
    return count===1;
}

// Keep extension markup and references owned by other drawings, rich values or cells.
function unlinkUnused(entries:Entries, root:XmlElement, inspection:Inspection, old:NonNullable<DisplayImageBinding['picture']>) {
    let used = false;
    visitOoxmlElements({children:[root]},(node:XmlElement)=>{
        if (node.attributes.some(a=>a.name.namespaceUri===inspection.profile.relationshipAttributes && a.value===old.relationshipId)) used=true;
    });
    if (used) return;
    updateOoxmlRelationships(entries,old.catalogPart,{removeIds:[old.relationshipId]},xlsxPartDrafts(entries));
    if (posix.dirname(old.partPath)!==posix.join(posix.dirname(inspection.parts.workbook),'media')) return;
    for (const set of readXlsxPackageGraph(entries).relationshipSets) for (const link of set.relationships)
        if (link.targetMode==='Internal' && link.resolvedTarget===old.partPath) return;
    entries.delete(old.partPath);
    updateOoxmlContentTypes(entries,{overrides:{[old.partPath]:null},cleanupOrphans:true},xlsxPartDrafts(entries));
}

function pictureTemplate(profile:Profile):XmlElement {
    const xdr = profile.drawingml===ns.strictDrawingml ? ns.strictSpreadsheetDrawing : ns.spreadsheetDrawing;
    const template = `<etc:cellImage xmlns:etc="${cellImageNamespace}" xmlns:xdr="${xdr}" xmlns:a="${profile.drawingml}" xmlns:r="${profile.relationshipAttributes}">
        <xdr:pic><xdr:nvPicPr><xdr:cNvPr/><xdr:cNvPicPr/></xdr:nvPicPr>
        <xdr:blipFill><a:blip r:embed=""/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
        <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
        </xdr:pic></etc:cellImage>`;
    return childOoxmlElements(parseOoxmlXml(template,'cellImage'),cellImageNamespace,'cellImage')[0] as XmlElement;
}

function imageSize(bytes:Uint8Array, type:string) {
    const data = Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
    if(type==='image/png' && data.length>=24) return [data.readUInt32BE(16),data.readUInt32BE(20)];
    if(type==='image/gif' && data.length>=10) return [data.readUInt16LE(6),data.readUInt16LE(8)];
    if(type==='image/jpeg') {
        for (let i=2; i+9<data.length && data[i]===0xff;) {
            const marker=itemAt(data, i+1);
            if(marker===0xff){i++;continue;}
            if(marker===0xda || marker===0xd9)break;
            const len=data.readUInt16BE(i+2);
            if(len<2 || i+2+len>data.length)break;
            if(marker>=0xc0 && marker<=0xcf && ![0xc4,0xc8,0xcc].includes(marker) && len>=7)
                return [data.readUInt16BE(i+7),data.readUInt16BE(i+5)];
            i+=2+len;
        }
    }
    return [];
}

export function writeDisplayImage(entries:Entries, edit:Edit, inspection:Inspection, sheets:readonly Sheet[], prior?:DisplayImageBinding) {
    if (prior?.issue) throw new Error('Cannot replace unresolved cell image: '+prior.issue);
    const old = prior?.derived ? undefined : prior?.picture;
    const reuse = old && exclusive(entries,inspection,sheets,old.imageId);
    const profile = inspection.profile;
    const path = ensureCatalog(entries,inspection);
    const tree = readXlsxPartTree(entries,path);
    const root:XmlElement = childOoxmlElements(tree,cellImageNamespace,'cellImages')[0] as XmlElement;
    const records:XmlElement[] = childOoxmlElements(root,cellImageNamespace,'cellImage');
    const nodes = records.map(record=>displayImageNodes(record,profile));
    const original = old && records[nodes.findIndex(node=>node.name===old.imageId)];
    if (old && !original) throw new Error('Missing cell image record');
    const record = original ? (reuse ? original : structuredClone(original)) : pictureTemplate(profile);
    const {info,blip} = displayImageNodes(record,profile);
    const embed = blip?.attributes.find(a=>a.name.namespaceUri===profile.relationshipAttributes && a.name.localName==='embed');
    if (!info || !embed) throw new Error('Invalid picture reference');
    const media = storeWorksheetImage(entries,inspection.parts.workbook,edit);
    const bytes = entries.get(media);
    if (!bytes) throw new Error('Missing XLSX image content');
    const [width,height] = imageSize(bytes,edit.mimeType);
    if (!width || !height) throw new Error('Invalid picture dimensions');
    let name = old?.imageId;
    if (!reuse) {
        const ids = new Set(nodes.map(node=>getOoxmlAttribute(node.info,'','id')));
        const names = new Set(nodes.map(node=>node.name));
        let id = 1;
        const digest = createHash('sha256').update(bytes).update(edit.sheetId+'!'+edit.cell);
        do {
            while (ids.has(String(id))) id++;
            name = 'ID_'+digest.copy().update(String(id)).digest('hex').slice(0,32).toUpperCase();
            if (!names.has(name)) break;
            id++;
        } while (true);
        attr(info,'id',String(id));
        attr(info,'name',name);
        const ext = root.children.findIndex(c=>c.kind==='element' && c.name.localName==='extLst');
        root.children.splice(ext<0?root.children.length:ext,0,record);
    }
    attr(info,'descr',edit.alt ?? old?.alt ?? '');
    embed.value = linkWorksheetImage(entries,path,media,profile);
    for (const transform of findOoxmlElements(record,profile.drawingml,'xfrm')) {
        const ext = childOoxmlElements(transform,profile.drawingml,'ext')[0];
        if (ext) { attr(ext,'cx',String(width*9525)); attr(ext,'cy',String(height*9525)); }
    }
    writeXlsxPartTree(entries,path,tree);
    if (old && reuse) unlinkUnused(entries,root,inspection,old);
    // Reusing the picture ID changes only the media. The existing formula and its dependencies stay intact.
    if (!reuse) {
        const text = `DISPIMG("${name}",${old ? prior?.mode : 1})`;
        applyXlsxWorksheetTypedCellEdit(entries,{sheetId:edit.sheetId,cell:edit.cell,
            content:{kind:'formulaString',value:'='+text},formula:{kind:'normal',text:'_xlfn.'+text}},undefined);
        invalidateXlsxCalculationChain(entries);
    }
}


// "Delete objects" clears the selected formula. A cell using the same image
// on a different sheet, or a floating picture, must keep its own binding.
export function clearDisplayImage(entries:Entries, sheetId:string, cell:string, inspection:Inspection, sheets:readonly Sheet[], prior?:DisplayImageBinding) {
    const old = prior?.picture;
    if (!old || prior?.derived) return false;
    if (exclusive(entries,inspection,sheets,old.imageId)) {
        const tree = readXlsxPartTree(entries,old.catalogPart);
        const root:XmlElement = childOoxmlElements(tree,cellImageNamespace,'cellImages')[0] as XmlElement;
        const record = (childOoxmlElements(root,cellImageNamespace,'cellImage'))
            .find((node:XmlElement)=>displayImageNodes(node,inspection.profile).name===old.imageId);
        if (!record) throw new Error('Missing cell image record');
        root.children.splice(root.children.indexOf(record),1);
        writeXlsxPartTree(entries,old.catalogPart,tree);
        unlinkUnused(entries,root,inspection,old);
    }
    applyXlsxWorksheetTypedCellEdit(entries,{sheetId,cell,content:{kind:'blank'}},undefined);
    invalidateXlsxCalculationChain(entries);
    return true;
}
