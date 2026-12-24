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
import type { Entries, ObjectWriter } from './pdfCatalogWriter.js';
import type { PdfAnnotationInputs } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfValue, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { encodeFormValue as encodeTextValue } from './pdfTextAppearanceEditing.js';
import { pdfAnnotationTimestampEntries } from './pdfAnnotationReviewEditing.js';
import {
    createPdfFileAttachmentAppearanceStream,
    createPdfFileAttachmentFileSpec,
    pdfFileAttachmentAnnotationStyle,
    updatePdfFileAttachmentFileSpec,
} from './pdfFileAttachmentAnnotationEditing.js';

type AddAttachment = Pick<ObjectWriter,'nextRef'|'addObject'> & {
    command: PdfAnnotationInputs['pdf.addFileAttachmentAnnotation'];
    annotationRef: PdfRefValue;
    pageRef: PdfRefValue | null;
};
type UpdateAttachment = ObjectWriter & {
    command: PdfAnnotationInputs['pdf.updateFileAttachmentAnnotation'];
    objects: ReadonlyMap<string,{value:PdfValue}>;
    entries: Entries;
    annotationRef: PdfRefValue;
};

export function addPdfFileAttachmentAnnotation({ command, annotationRef, pageRef, nextRef, addObject }: AddAttachment) {
    const style = pdfFileAttachmentAnnotationStyle(command);
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfFileAttachmentAppearanceStream(style));
    const fileSpec = createPdfFileAttachmentFileSpec(command, { nextRef, addObject });
    addObject(annotationRef, dict({
        Type: name('Annot'), Subtype: name('FileAttachment'), Rect: style.rect,
        FS: fileSpec, Name: name(style.iconName),
        ...(command.text ? { Contents: encodeTextValue(command.text) } : {}),
        F: 4, P: pageRef, AP: dict({ N: appearanceRef }),
        ...pdfAnnotationTimestampEntries(command),
    }));
}

export function updatePdfFileAttachmentAnnotation({ model, objects, command, entries, annotationRef, nextRef, addObject }: UpdateAttachment) {
    const style = pdfFileAttachmentAnnotationStyle(command, entries);
    entries.Rect = style.rect;
    entries.Name = name(style.iconName);
    if (command.text === null) delete entries.Contents;
    else if (command.text !== undefined) entries.Contents = encodeTextValue(command.text);
    if ([command.filename, command.description, command.contentType, command.dataBase64].some(value => value !== undefined)) {
        entries.FS = updatePdfFileAttachmentFileSpec({
            model, objects, fileSpecValue: entries.FS, command, nextRef, addObject,
        });
    }
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfFileAttachmentAppearanceStream(style));
    setPdfNormalAppearance(model, entries, appearanceRef);
    addObject(annotationRef, dict(entries));
}

function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
