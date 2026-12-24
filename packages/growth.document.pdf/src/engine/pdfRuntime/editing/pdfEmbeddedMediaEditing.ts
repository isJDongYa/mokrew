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
import type { AnnotationBox } from './pdfAnnotationCommands.js';
import type { PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { ObjectWriter } from './pdfCatalogWriter.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import {pdfPlayableMediaType} from '../document/pdfSpecialAnnotationStructure.js';
import {decodePdfAttachmentBase64,validatePdfAttachmentFilename} from './pdfAttachmentEditing.js';
import {encodeFormValue} from './pdfTextAppearanceEditing.js';
import {pdfAnnotationTimestampEntries} from './pdfAnnotationReviewEditing.js';
import { pdfDict as dict, pdfName as name, pdfStream as stream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export type EmbeddedMedia = AnnotationBox & {
    pageNumber:number; filename:string; dataBase64:string;
    mediaKind:'audio'|'video'; mimeType?:string;
    createdAt?:string; modifiedAt?:string;
};
type MediaWriter = Pick<ObjectWriter,'nextRef'|'addObject'> & {
    command: EmbeddedMedia; annotationRef:PdfRefValue; pageRef:PdfRefValue | null;
};

function mediaData(command: EmbeddedMedia) {
    const bytes=decodePdfAttachmentBase64(command.dataBase64);
    const mimeType=pdfPlayableMediaType(bytes.subarray(0,96),command.mimeType);
    if (!['audio','video'].includes(command.mediaKind) || !mimeType?.startsWith(command.mediaKind+'/')) {
        throw new TypeError('所选文件不是支持的嵌入音频或视频。');
    }
    return {bytes,mimeType};
}

export function validatePdfEmbeddedMediaCommand(command: EmbeddedMedia) {
    validatePdfAttachmentFilename(command.filename);
    mediaData(command);
    const {x,y,width,height}=command;
    if (![x,y,width,height,x+width,y+height].every(Number.isFinite) || width<=0 || height<=0) {
        throw new RangeError('嵌入媒体需要有效的页面范围。');
    }
}

export function addPdfEmbeddedMediaAnnotation({command,annotationRef,pageRef,nextRef,addObject}: MediaWriter) {
    const {bytes,mimeType}=mediaData(command);
    const dataRef=nextRef();
    const fileRef=nextRef();
    const appearanceRef=nextRef();
    const filename=encodeFormValue(command.filename);
    addObject(dataRef,stream(bytes,{Type:name('EmbeddedFile'),Subtype:name(mimeType),Params:dict({Size:bytes.length})}));
    addObject(fileRef,dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:dataRef,UF:dataRef})}));
    const color=command.mediaKind==='audio' ? '0.16 0.36 0.38' : '0.12 0.26 0.43';
    const icon=command.mediaKind==='audio' ? '33 40 10 20 re f 43 40 m 60 29 l 60 71 l 43 60 l h f'
        : '40 28 m 40 72 l 70 50 l h f';
    addObject(appearanceRef,pdfAuthoredContentDraft(`${color} rg 0 0 100 100 re f 1 g ${icon}\n`,
        {Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,100,100],Resources:dict({})}));
    const clip=dict({Type:name('MediaClip'),S:name('MCD'),N:filename,D:fileRef,CT:mimeType});
    const rendition=dict({Type:name('Rendition'),S:name('MR'),N:filename,C:clip,P:dict({MH:dict({A:false,C:true})})});
    addObject(annotationRef,dict({Type:name('Annot'),Subtype:name('Screen'),P:pageRef,F:4,T:filename,Contents:filename,
        Rect:[command.x,command.y,command.x+command.width,command.y+command.height],AP:dict({N:appearanceRef}),
        A:dict({Type:name('Action'),S:name('Rendition'),OP:0,AN:annotationRef,R:rendition}),...pdfAnnotationTimestampEntries(command)}));
}
