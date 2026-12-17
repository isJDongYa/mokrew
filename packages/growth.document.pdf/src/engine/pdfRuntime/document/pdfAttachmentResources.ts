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
            ids={byResource:new Map(),byToken:new Map()};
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

type Row=Record<string,unknown>;
function bindId(value:Row,key:string,bind:AttachmentBinding):Row {
    const resource=value[key];
    return typeof resource==='string' ? {...value,[key]:bind(resource)} : value;
}

export function bindPdfAttachment(value:Row,bind:AttachmentBinding):Row {
    const result=bindId(value,'resourceId',bind);
    return {
        ...result,
        ...(Array.isArray(value.relatedFiles) ? {
            relatedFiles:value.relatedFiles.map(entry=>bindId(entry,'resourceId',bind)),
        } : {}),
        ...(value.macintosh ? {macintosh:bindId(value.macintosh as Row,'resourceForkId',bind)} : {}),
    };
}
export function bindPdfFileAnnotation(value:Row,bind:AttachmentBinding):Row {
    if (!value.fileAttachment) return value;
    return {...value,fileAttachment:bindPdfAttachment(value.fileAttachment as Row,bind)};
}

export function bindPdfPreviewAttachments<T extends Row>(snapshot:T,bind:AttachmentBinding):T {
    const annotations=(rows:Row[])=>rows.map(item=>bindPdfFileAnnotation(item,bind));
    return {
        ...snapshot,
        ...(Array.isArray(snapshot.attachments) ? {
            attachments:snapshot.attachments.map(item=>bindPdfAttachment(item,bind)),
        } : {}),
        ...(Array.isArray(snapshot.annotationIndex) ? {annotationIndex:annotations(snapshot.annotationIndex)} : {}),
        ...(Array.isArray(snapshot.pages) ? {
            pages:snapshot.pages.map(page=>Array.isArray(page.annotations)
                ? {...page,annotations:annotations(page.annotations)} : page),
        } : {}),
    };
}
