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
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../../document-check.mjs';
import { decks, session } from './deck.mjs';
import { archiveModes, writeCopy } from './native-edits.mjs';

const { output, read: sample, build } = decks('compatibility');
const { createPptxDocumentSession } = await session();
const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { PPTX_EDITABLE_ANIMATIONS } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/editorConstants.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const { OOXML_NAMESPACE: ns, SUPPORTED_PPTX_NAMESPACES } = await installed('document/dist/opc/ooxml/namespaces.js');
const { parseOoxmlXml, findOoxmlElements, getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { parseOoxmlPackageModel } = await installed('document/dist/opc/ooxml/packageModel.js');
const { processMarkupCompatibility } = await installed('document/dist/opc/ooxml/mce.js');

const part = 'ppt/slides/slide1.xml';
const base = new Set([...SUPPORTED_PPTX_NAMESPACES].filter(uri => uri !== ns.powerpoint2010));
const attr = (node, key) => getOoxmlAttribute(node, '', key);
const slide = session => session.ast().presentation.slides[0];
const openSample = name => createPptxDocumentSession(name, sample(name));
const open = path => createPptxDocumentSession(path, readFileSync(path));
const checked = async session => {
  const report = await session.validateSchema({ part });
  assert.equal(report.checkedParts, 1);
  assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
};
const project = (session, supported) => processMarkupCompatibility(
  parseOoxmlXml(session.readPart(part).toString(), part), supported, { validateOrder: true, ignorePreservation: true });

async function roundTrip(session, label, verify) {
  for (const archiveMode of archiveModes) {
    const path = join(output, label + '-' + archiveMode + '.pptx');
    const bytes=writeCopy(session,path,archiveMode);
    const cold=createPptxDocumentSession(path,bytes);
    try {
      await checked(cold);
      await verify(cold);
    } finally { cold.close() }
  }
}

export {
  output, sample, build, createPptxDocumentSession, validatePptxSchema, PPTX_EDITABLE_ANIMATIONS,
  readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText, ns, SUPPORTED_PPTX_NAMESPACES,
  parseOoxmlXml, findOoxmlElements, getOoxmlAttribute, parseOoxmlPackageModel, processMarkupCompatibility,
  part, base, attr, slide, openSample, open, checked, project, roundTrip,
};
