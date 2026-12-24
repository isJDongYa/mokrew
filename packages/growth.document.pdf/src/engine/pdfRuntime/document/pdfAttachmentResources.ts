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
import type { PdfAnnotationSnapshot, PdfEmbeddedFileSnapshot, PdfPreviewSnapshot } from '../pdfTypes.js';
import {randomUUID} from 'node:crypto';

export type AttachmentBinding=(resource:string)=>string;
type AttachmentIds={byResource:Map<string,string>; byToken:Map<string,string>};

// The Filespec ID identifies an edit target, which can occur in many
// documents. Only a binding issued from this particular AST can read bytes.
class PdfAttachmentResources {
    private readonly trees=new WeakMap<object,AttachmentIds>();

    bind(tree:object,resource:string):string {
        let ids=this.trees.get(tree);
        if (!ids) {
            ids={byResource:new Map<string, string>(),byToken:new Map<string, string>()};
            this.trees.set(tree,ids);
        }
        const existing=ids.byResource.get(resource);
        if (existing) return existing;
        const token='pdf-attachment:'+randomUUID();
        ids.byToken.set(token,resource);
        ids.byResource.set(resource,token);
        return token;
    }

    resolve(tree:object,token:string):string {
        const resource=this.trees.get(tree)?.byToken.get(token);
        if (!resource) throw new Error('PDF 附件引用已过期或来自其他文档，请重新读取附件。');
        return resource;
    }

    retire(tree:object) {
        this.trees.delete(tree);
    }

    captureRollback(tree:object) {
        const prior=this.trees.get(tree);
        return ()=>{ if (prior) this.trees.set(tree,prior); };
    }
}

export const attachmentResources=new PdfAttachmentResources();

export function bindPdfAttachment(value: PdfEmbeddedFileSnapshot, bind: AttachmentBinding): PdfEmbeddedFileSnapshot {
    const {resourceId, relatedFiles, macintosh}=value;
    return {
        ...value,
        ...(typeof resourceId==='string' ? {resourceId:bind(resourceId)} : {}),
        ...(relatedFiles ? {relatedFiles:relatedFiles.map(file=>({...file,resourceId:bind(file.resourceId)}))} : {}),
        ...(macintosh?.resourceForkId!==undefined
            ? {macintosh:{...macintosh,resourceForkId:bind(macintosh.resourceForkId)}} : {}),
    };
}

export function bindPdfFileAnnotation(value: PdfAnnotationSnapshot, bind: AttachmentBinding): PdfAnnotationSnapshot {
    const attachment=value.fileAttachment;
    if (!attachment) return value;
    return {...value,fileAttachment:{...attachment,resourceId:bind(attachment.resourceId)}};
}

export function bindPdfPreviewAttachments(snapshot: PdfPreviewSnapshot, bind: AttachmentBinding): PdfPreviewSnapshot {
    const annotations=(rows:PdfAnnotationSnapshot[])=>rows.map(item=>bindPdfFileAnnotation(item,bind));
    return {
        ...snapshot,
        attachments:snapshot.attachments.map(item=>bindPdfAttachment(item,bind)),
        ...(snapshot.annotationIndex ? {annotationIndex:annotations(snapshot.annotationIndex)} : {}),
        pages:snapshot.pages.map(page=>({...page,annotations:annotations(page.annotations)})),
    };
}
