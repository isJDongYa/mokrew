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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import { compile, engine, parse, sample, sha } from './runtime.mjs';

const { pdfDocumentPartIndex } = await engine('document/pdfDocumentPartStructure');
const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');

export const uri = 'https://example.invalid/harbour-booklet';
const declaration = '<?xml version="1.0" encoding="UTF-8"?>';
export const records = [
  { filename: 'harbour-structure.xsd', type: 'application/xml', relation: 'Schema', contents: [
    declaration, '<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="' + uri + '">',
    '  <xs:element name="BookletHeading" type="xs:string"/>', '</xs:schema>',
  ].join('\n') },
  { filename: 'harbour-en.pls', type: 'application/pls+xml', relation: 'Supplement', contents: [
    declaration, '<lexicon xmlns="http://www.w3.org/2005/01/pronunciation-lexicon" version="1.0" alphabet="ipa" xml:lang="en">',
    '  <lexeme><grapheme>Quayside</grapheme><phoneme>ˈkiːsaɪd</phoneme></lexeme>', '</lexicon>',
  ].join('\n') },
];

function stock(model, put) {
  const node = pdfDocumentPartIndex(model).nodes.find(item => item.metadata?.CIP4_Root?.CIP4_Metadata);
  const job = ref(...node.ref.split(':').map(Number));
  const entries = model.resolve(job).entries;
  const dpm = entries.DPM.entries, jobData = dpm.CIP4_Root.entries;
  const media = jobData.CIP4_IntentSummary.entries.CIP4_MediaIntent[0];
  put(media, d({ ...model.resolve(media).entries, CIP4_BackCoating: n('Matte'), CIP4_ISOPaperSubstrate: n('PS1'),
    CIP4_LABColorValue: [96, .5, -2.5] }));
  const metadata = jobData.CIP4_Metadata.entries, author = metadata.CIP4_Author.entries;
  const CIP4_Author = d({ ...author, CIP4_Address: d({ ...author.CIP4_Address.entries, CIP4_PostBox: '214' }),
    CIP4_Company: d({ ...author.CIP4_Company.entries, CIP4_DescriptiveName: 'Booklet prepress department' }) });
  const CIP4_Root = d({ ...jobData,
    CIP4_Production: d({ Type: n('CIP4_Production'), CIP4_Resource: [d({ Mokrew_CoverFinish: 'matte back for booklet covers' })] }),
    CIP4_Metadata: d({ ...metadata, CIP4_Author }),
  });
  put(job, d({ ...entries, DPM: d({ ...dpm, CIP4_Root }) }));
  return node.ref;
}

export function taggedBooklet(manifest) {
  const input = sample('arlington-cip4-contact-roles/pdf20-harbour-cip4-contact-roles.pdf');
  assert.equal(sha(input), manifest.donor);
  const ast = parse(input), { model } = ast, objects = [];
  let number = model.trailer.entries.Size;
  const reserve = () => ref(number++);
  const put = (ref, value) => { objects.push({ ref, value }); return ref };
  const add = value => put(reserve(), value);
  const stream = (bytes, fields = {}) => add(pdfStream(Buffer.from(bytes), fields));
  const key = pointer => pointer.objectNumber + ':' + pointer.generationNumber;
  const [Schema, lexicon] = records.map(({ filename, type, relation, contents }) => {
    const payload = stream(contents, { Type: n('EmbeddedFile'), Subtype: n(type),
      Params: d({ Size: Buffer.byteLength(contents), ModDate: 'D:20261203102500Z' }) });
    return add(d({ Type: n('Filespec'), F: filename, UF: filename, EF: d({ F: payload, UF: payload }), AFRelationship: n(relation) }));
  });
  const NS = add(d({ Type: n('Namespace'), NS: uri, Schema, RoleMapNS: d({ BookletHeading: n('H1') }) }));
  const root = reserve(), document = reserve(), Nums = [], redactions = [];
  const element = (role, parent, fields) => d({ Type: n('StructElem'), S: n(role), P: parent, ...fields });
  const artifact = line => '/Artifact BMC\n' + line + '\nEMC';

  function proposal(P, i) {
    const form = text => stream(text, { Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, 140, 23], Resources: d({}) });
    const N = form('1 .35 .16 RG 1 w 0.5 0.5 139 22 re S\n');
    const paint = i === 0 ? { RO: form('.35 .06 .45 rg 0 0 140 23 re f 1 1 1 rg 10 9 120 5 re f\n') }
      : { OverlayText: 'PUBLIC COPY', DA: '/F1 10 Tf 1 1 1 rg', Q: 2, IC: [.1, .15, .2] };
    const Contents = 'Remove the internal ' + (i === 0 ? 'inventory' : 'dispatch') + ' code';
    const pointer = add(d({ Type: n('Annot'), Subtype: n('Redact'), Rect: [42, 62, 182, 85], P, Contents,
      F: 4, AP: d({ N }), ...paint }));
    redactions.push(key(pointer));
    return pointer;
  }

  const kids = model.getPages().map(({ pageRef }, i) => {
    const fields = model.resolve(pageRef).entries;
    const section = reserve(), items = [];
    const text = decode(model.objects, model.resolve(fields.Contents)).toString('latin1');
    const lines = text.split('\n').map(line => {
      if (!/\bBT\b.+\bET\b/u.test(line)) return artifact(line);
      const K = items.length, heading = i === 0 && K === 1;
      const role = heading ? 'BookletHeading' : 'P';
      items.push(add(element(role, section, { Pg: pageRef, K, ...(heading && { NS, T: 'Harbour walking booklet' }) })));
      return '/' + role + ' <</MCID ' + K + '>> BDC\n' + line + '\nEMC';
    });
    put(section, element('Sect', document, { K: items }));
    Nums.push(i, items);
    const additions = i < 2 ? { Annots: [proposal(pageRef, i)] } : {};
    if (i < 2) lines.push(artifact('0 g BT /F1 10 Tf 52 70 Td (INTERNAL CODE) Tj ET'));
    put(pageRef, d({ ...fields, ...additions, StructParents: i, Tabs: n('S'), Contents: stream(Buffer.from(lines.join('\n'), 'latin1')) }));
    return section;
  });
  put(document, element('Document', root, { K: kids }));
  put(root, d({ Type: n('StructTreeRoot'), K: document, Namespaces: [NS], AF: [Schema, lexicon],
    PronunciationLexicon: [lexicon], ParentTreeNextKey: kids.length, ParentTree: add(d({ Nums })) }));
  put(model.trailer.entries.Root, d({ ...model.catalog.entries, StructTreeRoot: root, MarkInfo: d({ Marked: true }), Lang: 'en' }));
  assert.equal(stock(model, put), manifest.jobRef);
  assert.deepEqual([key(root), key(Schema), key(lexicon), redactions],
    [manifest.structure, manifest.schema, manifest.lexicon, manifest.redactions]);
  const bytes = compile(mutate(ast, { objects }));
  assert.deepEqual(bytes.subarray(0, input.length), input);
  return bytes;
}
