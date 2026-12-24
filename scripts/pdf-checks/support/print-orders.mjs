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
import { createHash } from 'node:crypto';
import { dict as d, modelFile, name as n } from './model-file.mjs';
import { artwork } from './print-artwork.mjs';
import { engine } from './runtime.mjs';

const { buildPdfEncodingMaps } = await engine('font/pdfEncodingMaps');
const { pdfGlyphWidth } = await engine('font/pdfFontMetrics');
const date = 'D:20261203102500Z';
const cip = (type, values) => d({ Type: n('CIP4_' + type),
  ...Object.fromEntries(Object.entries(values).map(([k, v]) => ['CIP4_' + k, v])) });
const metadata = values => d({ CIP4_Root: cip('Root', values) });
const sheet = [420, 595];

function contact(role, FirstName, FamilyName, company, unit) {
  const business = n('Business');
  return cip('Contact', {
    DescriptiveName: unit + ' contact', ContactTypes: [n(role)],
    Company: cip('Company', { OrganizationName: company, OrganizationalUnit: unit }),
    Person: cip('Person', { FirstName, FamilyName, FullName: FirstName + ' ' + FamilyName, JobTitle: unit }),
    Address: cip('Address', { AddressUsage: business, AddressLines: ['14 Example Quay', unit], CivicNumber: '14',
      City: 'Port Sample', Country: 'United States', CountryCode: n('US'), PostalCode: '00000', Region: 'Example state',
      Street: '14 Example Quay', StreetName: 'Example Quay' }),
    ComChannel: [cip('ComChannel', { ChannelType: n('Email'), ChannelUsage: [business],
      DescriptiveName: unit + ' desk', Locator: role.toLowerCase() + '@example.invalid' })],
  });
}

function font(add, displayName, Flags, FontBBox, Ascent, Descent, CapHeight, StemV) {
  const face = { Type: n('Font'), Subtype: n('Type1'), BaseFont: n(displayName), Encoding: n('WinAnsiEncoding') };
  const FontDescriptor = add(d({ Type: n('FontDescriptor'), FontName: face.BaseFont, Flags, FontBBox,
    ItalicAngle: 0, Ascent, Descent, CapHeight, StemV }));
  const { glyphNames } = buildPdfEncodingMaps(new Map(), d(face));
  const metrics = { displayName, subtype: 'Type1', encodingGlyphNames: glyphNames,
    firstChar: 32, widths: [], cidWidths: new Map(), defaultWidth: 0 };
  const Widths = Array.from({ length: 95 }, (_, i) => pdfGlyphWidth(metrics, i + 32, String.fromCharCode(i + 32)));
  return add(d({ ...face, FirstChar: 32, LastChar: 126, Widths, FontDescriptor }));
}

function intents(add, book, parts) {
  const summary = {};
  function intent(type, fields) {
    const pointer = add(cip(type, fields));
    (summary[type] ??= []).push(pointer);
    return pointer;
  }
  const { assembly, groups, pageTitles, product } = book;
  const layout = dimensions => intent('LayoutIntent', {
    Sides: n(assembly || pageTitles.length === 1 ? 'OneSided' : 'TwoSidedHeadToHead'),
    FinishedDimensions: [...dimensions, .5], SpreadType: n('SinglePage'),
  });
  const base = assembly ? undefined : layout(sheet);
  const weights = [...new Set(groups.map(group => group.weight))].sort((a, b) => a - b);
  const media = weights.map((Weight, i) => intent('MediaIntent', {
    Coating: n(i ? 'None' : 'Matte'), MediaColor: n('White'),
    ...(!i && { MediaQuality: 'Woodfree', MediaTypeDetails: n('Paper'), MediaColorDetails: 'Neutral white' }), Weight,
  }));
  const sheets = groups.map(({ dimensions, weight }) => cip('Intent', {
    LayoutIntent: dimensions ? layout(dimensions) : base, MediaIntent: media[weights.indexOf(weight)],
  }));
  const productIntents = {
    ProductType: n(product),
    ProductionIntent: intent('ProductionIntent', { PrintPreference: n('HighestQuality'), PrintProcess: [n('OffsetLithography')] }),
  };
  if (assembly) {
    productIntents.AssemblingIntent = intent('AssemblingIntent', {
      Container: parts[0], [assembly]: [cip(assembly, { Child: parts[1] })],
    });
  } else if (pageTitles.length === 1) {
    productIntents.HoleMakingIntent = intent('HoleMakingIntent', {
      HolePattern: [cip('HolePattern', { HoleReferenceEdge: n('Left'), Pattern: n('R2-generic') })],
    });
  } else {
    const binding = product === 'Booklet' ? 'SaddleStitch' : 'SideStitch', operation = binding + 'ing';
    productIntents.BindingIntent = intent('BindingIntent', {
      BindingSide: n('Left'), BindingType: n(binding), [operation]: cip(operation, { StitchNumber: 2 }),
    });
    if (product === 'Booklet') {
      productIntents.FoldingIntent = intent('FoldingIntent', { FoldCatalog: n('F4-1'), Orientation: n('Rotate0') });
      productIntents.ColorIntent = intent('ColorIntent', { Coatings: [n('Matte')] });
    }
  }
  return { IntentSummary: cip('Intent', summary), Intent: cip('Intent', productIntents), sheets };
}

export function printOrder(book, URL, printer = 'mokrew') {
  const { add, replace, stream, finish } = modelFile();
  const id = book.filename.slice(0, -4);
  const catalog = add(), Pages = add(), DPartRoot = add(), job = add(), record = add();
  const Kids = book.pageTitles.map(() => add()), parts = book.groups.map(() => add());
  const Resources = d({ Font: d({
    F1: font(add, 'Helvetica', 32, [-166, -225, 1000, 931], 718, -207, 718, 88),
    F2: font(add, 'Courier-Bold', 33, [-113, -250, 749, 801], 629, -157, 562, 106),
  }) });
  const { IntentSummary, Intent, sheets } = intents(add, book, parts);
  const part = (Parent, fields, values) => d({ Type: n('DPart'), Parent, ...fields, DPM: metadata(values) });
  replace(job, part(DPartRoot, { DParts: [[record]] }, {
    Metadata: cip('Metadata', { Conformance: ['CIP4_IntentBase_2.0'], Creator: printer + ' synthetic prepress specimens',
      ModificationDate: date, JobID: n(id), ProjectID: n('HarbourSeries'),
      Author: contact('Author', 'Morgan', 'Example', 'Example Harbour Press', 'Production') }), IntentSummary,
  }));
  replace(record, part(job, { DParts: [parts] }, {
    DescriptiveName: book.title, ...(!book.assembly && { ExternalID: n(id) }),
    Recipient: cip('Recipient', { ExternalID: n(book.recipient),
      Contact: contact('Recipient', 'Robin', 'Sample', 'Sample Harbour Library', 'Receiving') }),
    Production: cip('Production', { CopyCount: book.copies, DescriptiveName: 'Print and finish the proofed product' }), Intent,
  }));
  for (const [i, { from, to, dimensions = sheet }] of book.groups.entries()) {
    const DPart = parts[i], MediaBox = [0, 0, ...dimensions];
    replace(DPart, part(record, { Start: Kids[from - 1], End: Kids[to - 1] }, {
      Intent: sheets[i], ...(book.assembly && !i && { ExternalID: n(id + '-container-static') }),
    }));
    for (let p = from - 1; p < to; p++) {
      const Contents = stream(artwork(book, id, p, dimensions, printer));
      replace(Kids[p], d({ Type: n('Page'), Parent: Pages, MediaBox, TrimBox: MediaBox, DPart, Contents, Resources }));
    }
  }
  replace(DPartRoot, d({ Type: n('DPartRoot'), DPartRootNode: job, RecordLevel: 1 }));
  replace(Pages, d({ Type: n('Pages'), Count: Kids.length, Kids }));
  const GTSm = d({ Type: n('DeveloperExtensions'), BaseVersion: n('1.7'), ExtensionLevel: 1, URL });
  replace(catalog, d({ Type: n('Catalog'), Pages, DPartRoot, Extensions: d({ GTSm }) }));
  const info = add(d({ Title: book.title, CreationDate: date }));
  return finish(catalog, info, { kind: 'hex-bytes', data: createHash('sha256').update(id).digest().subarray(0, 16) });
}
