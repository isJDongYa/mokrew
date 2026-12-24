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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import { controlWebExtension } from '../wordControlLinks.js';
import { wordBoolean, wordDecimal } from './wordSchemaValues.js';

const w14 = OOXML_NAMESPACE.word2010, w15 = OOXML_NAMESPACE.word2012;
type Node = OoxmlXmlElement | undefined;
export const officeChild = (node: Node, ns: string, name: string) =>
    node && childOoxmlElements(node, ns, name)[0];
const val = (node: Node, ns: string) => getOoxmlAttribute(node, ns, 'val');
const enabled = (value?: string) => value === undefined ? true : wordBoolean(value, OOXML_NAMESPACE.wordprocessingml);
function defined<T extends object>(entries: T): Partial<T> {
    for (const key in entries) if (entries[key] === undefined) delete entries[key];
    return entries;
}

// Children typed by a WML complex type use WML attributes, even though the
// extension element itself belongs to another namespace.
const formatLock = 'http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock';
export function controlFormattingPermission(properties: Node) {
    if (!properties) return;
    const namespace = properties.name.namespaceUri;
    const lock = officeChild(properties,namespace,'lock');
    if (!['contentLocked','sdtContentLocked'].includes(val(lock,namespace) ?? '')) return;
    return wordBoolean(getOoxmlAttribute(lock,formatLock,'formattingAllowed'),namespace);
}

// CT_SdtRepeatedSection uses w15 element names with WML CT_String and
// CT_OnOff attributes. Read the same qualified properties in the writer.
export function wordRepeatedSection(properties: Node) {
    const section = officeChild(properties, w15, 'repeatingSection');
    const locked = officeChild(section, w15, 'doNotAllowInsertDeleteSection');
    const namespace = properties?.name.namespaceUri ?? OOXML_NAMESPACE.wordprocessingml;
    return {
        ...defined({ title: val(officeChild(section, w15, 'sectionTitle'), namespace) }),
        allowInsertDelete: !locked || wordBoolean(val(locked, namespace), namespace) === false,
    };
}

export function wordControlFeatures(properties: Node, checkbox: Node) {
    if (!properties) return {};
    const appearance = val(officeChild(properties, w15, 'appearance'), w15);
    const symbol = (name: string) => {
        const state = officeChild(checkbox, w14, name);
        if (state) return defined({ code: val(state, w14), font: getOoxmlAttribute(state, w14, 'font') });
    };
    return defined({
        appearance: ['boundingBox', 'tags', 'hidden'].includes(appearance ?? '') ? appearance : undefined,
        controlColor: val(officeChild(properties, w15, 'color'), properties.name.namespaceUri),
        checkedState: symbol('checkedState'),
        uncheckedState: symbol('uncheckedState'),
        webExtension: controlWebExtension(properties),
        formattingAllowed: controlFormattingPermission(properties),
        entityPicker: officeChild(properties, w14, 'entityPicker') ? true : undefined,
    });
}

export function wordOpenType(node: Node) {
    const feature = (name: string) => officeChild(node, w14, name);
    const sets = feature('stylisticSets');
    const contextual = feature('cntxtAlts');
    // Preserve document order and disabled entries, not just the enabled set.
    const features = defined({
        ligatures: val(feature('ligatures'), w14),
        numForm: val(feature('numForm'), w14),
        numSpacing: val(feature('numSpacing'), w14),
        cntxtAlts: contextual && enabled(val(contextual, w14)),
        stylisticSets: sets && childOoxmlElements(sets, w14, 'styleSet').flatMap((element: Node) => {
            const id = wordDecimal(getOoxmlAttribute(element, w14, 'id'));
            const active = enabled(val(element, w14));
            return id && id >= 1 && id <= 20 && active !== undefined ? [{ id, enabled: active }] : [];
        }),
    });
    return Object.keys(features).length ? { openType: features } : {};
}

// MS-DOCX 2.5.1.2 uses the WordprocessingML CT_OnOff attribute on a w15 element.
export function chartTrackingRefBased(root: Node) {
    const field = officeChild(root, w15, 'chartTrackingRefBased');
    return root && field && enabled(val(field, root.name.namespaceUri));
}

type Compatibility = { uri: string; name: string; value: string };
export function wordOfficeSettings(root: Node, compatibility: Compatibility[]) {
    const properties: Record<string, unknown> = {};
    for (const [ns, key] of [[w14, 'docId2010'], [w15, 'docId2012']] as const) {
        const id = val(officeChild(root, ns, 'docId'), ns);
        if (id !== undefined) properties[key] = id;
    }
    const track = chartTrackingRefBased(root);
    if (track !== undefined) properties.chartTrackingRefBased = track;
    const dpi = wordDecimal(val(officeChild(root, w14, 'defaultImageDpi'), w14));
    if (dpi !== undefined) properties.defaultImageDpi = dpi;
    for (const name of ['conflictMode', 'discardImageEditingData']) {
        const field = officeChild(root, w14, name);
        const flag = field && enabled(val(field, w14));
        if (flag !== undefined) properties[name] = flag;
    }
    const flags = new Map(compatibility.filter(item => item.uri === 'http://schemas.microsoft.com/office/word')
        .map(({ name, value }) => [name, wordBoolean(value, OOXML_NAMESPACE.wordprocessingml)]));
    for (const flag of ['enableOpenTypeFeatures','overrideTableStyleFontSizeAndJustification',
        'differentiateMultirowTableHeaders','doNotFlipMirrorIndents','allowTextAfterFloatingTableBreak']) {
        const value = flags.get(flag);
        if (value !== undefined) properties[flag] = value;
    }
    // MS-DOCX 2.3.7–8. The missing legacy switch means move the line, unlike
    // an explicit false. Preserve both source switches in compatibility.
    if (flags.has('allowHyphenationAtTrackBottom') || flags.has('useWord2013TrackBottomHyphenation')) {
        properties.trackBottomHyphenation = flags.get('allowHyphenationAtTrackBottom') ? 'allow'
            : flags.get('useWord2013TrackBottomHyphenation') === false ? 'moveWord' : 'moveLine';
    }
    return Object.keys(properties).length ? { officeSettings: properties } : {};
}

export function drawingExtension(host: Node, uri: string, ns: string, name: string) {
    if (!host) return;
    const drawing = host.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml ||
        host.name.namespaceUri?.startsWith('http://purl.oclc.org/ooxml/') ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const list = officeChild(host, drawing, 'extLst');
    if (!list) return;
    const expected = uri.replace(/[{}]/gu,'').toUpperCase();
    for (const ext of childOoxmlElements(list,drawing,'ext')) {
        const id = getOoxmlAttribute(ext,'','uri')?.toUpperCase();
        if (id === expected || id === '{'+expected+'}') {
            const payload = officeChild(ext,ns,name);
            if (payload) return payload;
        }
    }
}

export function decorativeDrawing(properties: Node) {
    const mark = drawingExtension(properties, '{C183D7F6-B498-43B3-948B-1728B52AA6E4}',
        'http://schemas.microsoft.com/office/drawing/2017/decorative', 'decorative');
    const value = mark && wordBoolean(val(mark,''),mark.name.namespaceUri);
    return value !== undefined ? {decorative:value} : {};
}

export function pictureResolution(blip: Node, fill: Node, defaultDpi?: number) {
    const extension = drawingExtension(blip,'{28A0092B-C50C-407E-A947-70E740481C1C}',OOXML_NAMESPACE.drawing2010,'useLocalDpi');
    const dpi = wordDecimal(getOoxmlAttribute(fill,'','dpi'));
    const state = getOoxmlAttribute(blip,'','cstate');
    if (!extension && dpi === undefined && state === undefined) return {};
    const local = extension && wordBoolean(val(extension,'') ?? 'true',extension.name.namespaceUri);
    // The extension selects a compression preference. Never rewrite the
    // source resolution, or infer the authored frame size, from that choice.
    return {pictureResolution:defined({
        dpi, state, defaultDpi, useLocalDpi:local,
        compressionSource:local && state ? 'blip' : defaultDpi !== undefined ? 'document' : undefined,
    })};
}
