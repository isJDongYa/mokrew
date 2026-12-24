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
const pptxCapability = (id: string, layer: string, title: string, ...standardClauses: string[]) => Object.freeze({
    id,
    layer,
    title,
    standardClauses: Object.freeze(standardClauses),
});
export const PPTX_EDITOR_STANDARD_PROFILE = Object.freeze({
    ecma: Object.freeze({
        part1: 'ECMA-376-1:2016 (5th edition)',
        part2: 'ECMA-376-2:2021 (5th edition)',
        part3: 'ECMA-376-3:2015 (5th edition)',
        part4: 'ECMA-376-4:2016 (5th edition)',
    }),
    microsoft: Object.freeze({
        pptx: 'MS-PPTX 25.0 (2024-08-20)',
        ooxml: 'MS-OI29500 25.0 (2026-08-18)',
        drawing: 'MS-ODRAWXML 34.0 (2026-02-17)',
    }),
    policy: 'schema-driven-no-silent-loss',
    capabilities: Object.freeze([
        pptxCapability('opc.parts-content-types', 'package', 'Parts and content types', 'ECMA-376-2 §6.2', 'ECMA-376-2 §7.3.7'),
        pptxCapability('opc.relationships', 'package', 'Package and part relationships', 'ECMA-376-2 §6.5'),
        pptxCapability('opc.properties-signatures', 'package', 'Core properties, thumbnails, and digital signatures', 'ECMA-376-2 §8-10'),
        pptxCapability('xml.mce', 'xml', 'Markup compatibility processing', 'ECMA-376-3 §7-9'),
        pptxCapability('presentation.root-slides', 'semantic-ast', 'Presentation and ordered slide graph', 'ECMA-376-1 §19.2-19.3'),
        pptxCapability('presentation.masters-layouts', 'semantic-ast', 'Masters, layouts, themes, and placeholders', 'ECMA-376-1 §19.3'),
        pptxCapability('presentation.shapes-text', 'semantic-ast', 'Shape trees and rich text', 'ECMA-376-1 §19-20'),
        pptxCapability('presentation.media-charts', 'semantic-ast', 'Images, media, tables, charts, and diagrams', 'ECMA-376-1 §20-21', 'MS-ODRAWXML'),
        pptxCapability('presentation.notes-comments', 'semantic-ast', 'Speaker notes and comments', 'ECMA-376-1 §19', 'MS-PPTX'),
        pptxCapability('presentation.transitions-timing', 'playback', 'Transitions, animations, and timing trees', 'ECMA-376-1 §19.5', 'MS-PPTX'),
        pptxCapability('presentation.microsoft-extensions', 'semantic-ast', 'Published PowerPoint and DrawingML extensions', 'MS-PPTX', 'MS-ODRAWXML', 'MS-OI29500'),
        pptxCapability('editing.transactions', 'editing', 'Transactional slide and shape editing', 'mokrew document transaction contract'),
        pptxCapability('editing.roundtrip-validation', 'editing', 'Validated PresentationML serialization', 'ECMA-376-1-4'),
        pptxCapability('ui.ribbon-canvas', 'ui', 'Ribbon, thumbnails, canvas, notes, and property panels', 'mokrew interaction specification'),
        pptxCapability('security.inert-active-content', 'security', 'Inert macros, external links, OLE, controls, and media', 'MS-PPTX', 'mokrew active-content policy'),
        pptxCapability('verification.real-presentations', 'verification', 'Real-presentation round trip and interoperability', 'mokrew Office validation matrix'),
    ]),
});
