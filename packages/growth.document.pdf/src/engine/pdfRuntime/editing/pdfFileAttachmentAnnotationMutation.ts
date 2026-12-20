// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfFileAttachmentAnnotationMutation.mjs
import { setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { encodeFormValue as encodeTextValue } from './pdfTextAppearanceEditing.js';
import { pdfAnnotationTimestampEntries } from './pdfAnnotationReviewEditing.js';
import {
    createPdfFileAttachmentAppearanceStream,
    createPdfFileAttachmentFileSpec,
    pdfFileAttachmentAnnotationStyle,
    updatePdfFileAttachmentFileSpec,
} from './pdfFileAttachmentAnnotationEditing.js';

export function addPdfFileAttachmentAnnotation({ command, annotationRef, pageRef, nextRef, addObject }) {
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

export function updatePdfFileAttachmentAnnotation({ model, objects, command, entries, annotationRef, nextRef, addObject }) {
    const style = pdfFileAttachmentAnnotationStyle(command, entries);
    entries.Rect = style.rect;
    entries.Name = name(style.iconName);
    if (command.text === null) delete entries.Contents;
    else if (command.text !== undefined) entries.Contents = encodeTextValue(command.text);
    if (['filename', 'description', 'contentType', 'dataBase64'].some((field) => command[field] !== undefined)) {
        entries.FS = updatePdfFileAttachmentFileSpec({
            model, objects, fileSpecValue: entries.FS, command, nextRef, addObject,
        });
    }
    const appearanceRef = nextRef();
    addObject(appearanceRef, createPdfFileAttachmentAppearanceStream(style));
    setPdfNormalAppearance(model, entries, appearanceRef);
    addObject(annotationRef, dict(entries));
}

function name(value) { return { kind: 'name', value }; }
function dict(entries) { return { kind: 'dict', entries }; }
