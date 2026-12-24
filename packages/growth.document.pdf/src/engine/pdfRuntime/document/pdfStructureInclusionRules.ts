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
// Functional nesting checks for ISO 32000-2 Annex L and ISO/TS 32005.
// Interoperability references and errata are recorded in the rights register.
// Derive child sets by content model. The validator treats Part, Div and
// NonStruct as transparent and checks ruby and table sequences separately.
interface PdfStructureInclusionRow {
  allowed?: string;
  once?: string;
  required?: string;
  grouped?: string;
  special?: string;
  sequence?: string;
}

const rows: Record<string,PdfStructureInclusionRow> = {};
function roles(base:string, add='', remove='') {
  const values=new Set((base+' '+add).trim().split(/\s+/u));
  for (const role of remove.split(' ')) values.delete(role);
  return [...values].sort().join(' ');
}
function allow(parents:string, allowed:string, once?:string, grouped?:string) {
  for (const parent of parents.split(' ')) rows[parent]={allowed,...(once && {once}),...(grouped && {grouped})};
}

const neutral='Artifact NonStruct Private';
const text=roles(neutral,'Annot Em Form Link Quote Reference Span Strong Sub');
const inline=roles(text,'BibEntry Code FENote Figure Formula Lbl Note Ruby Warichu content-item');
const article=roles(neutral,'Annot Aside BlockQuote Code Div DocumentFragment FENote Figure Form Formula Hn Index L Lbl Link Note P Part Sect TOC Table Title');
const flow=roles(inline,'Art Aside BlockQuote Div Hn Index L P Part Sect Table','Lbl');
const labeled=roles(flow,'Lbl');
const outer='Aside BlockQuote Caption DocumentFragment Form H Hn L P Part Table Title';
const citation=roles(neutral,'Annot Div Em FENote Figure Lbl Link Note P Part Reference Span Strong content-item');
const withHeading='Caption H';

rows.StructTreeRoot={required:'Document'};
allow('Document DocumentFragment',roles(article,'Art Document','Lbl'),'H');
allow('Sect',roles(article,'Art Caption'),'H');
allow('Art',article,withHeading);
allow('Aside BlockQuote',roles(article,'Art Document Reference content-item','Aside Title'),withHeading);
allow('Caption',labeled,'H','DocumentFragment');
allow('Title',roles(inline,'Aside Div L P Part Table','Sub'),'Caption');
allow('H Hn',inline,'Sect');
allow('P',roles(inline,'L Table'));
allow('Em Quote Span Strong',inline);
allow('Sub',roles(inline,'L','Sub'));
allow('Lbl',roles(inline,'','Lbl'));
allow('Annot',roles(inline,'Art Div Sect','Form Reference'),undefined,roles(outer,'Reference'));
allow('Link',roles(inline,'Art Div Sect','Form Link'),undefined,outer);
allow('BibEntry',citation);
allow('Reference',roles(citation,'BibEntry','Div P Part Reference'));
allow('Index',roles(citation,'Formula H Hn L Sect Table','Em Lbl Link Span Strong content-item'),'Caption');
allow('Code Note',roles(labeled,'','Hn'),'Caption','DocumentFragment');
allow('FENote',roles(labeled,'','Hn'),undefined,'Caption DocumentFragment');
allow('Figure',roles(labeled,'','Sub'),withHeading,'Sub');
allow('Formula',roles(labeled,'','Art Sect'),withHeading);
allow('Form',roles(neutral,'BibEntry Div FENote Lbl Note content-item'),'Caption','Code Figure Formula L Part Reference Table');

allow('L',roles(neutral,'L LI'),'Caption');
allow('LI',roles(neutral,'Div LBody Lbl content-item'));
allow('LBody',flow,withHeading);
allow('TOC',roles(neutral,'Part TOC TOCI'),'Caption');
allow('TOCI',roles(neutral,'Div Lbl P Reference TOC'));
allow('Table',roles(neutral,'TBody TR'),'Caption TFoot THead');
allow('TBody TFoot THead',roles(neutral,'TR'));
allow('TR',roles(neutral,'TD TH'));
allow('TD TH',roles(labeled,'','Aside BlockQuote Part Sub'),'H');

const phonetic=roles(neutral,'content-item','Artifact');
rows.Ruby={allowed:phonetic,sequence:'RB RP RT'};
rows.Warichu={allowed:phonetic,sequence:'WP WT'};
for (const role of ['RB','RP','RT','WP','WT']) {
  rows[role]={allowed:role==='WP' ? roles(text,'Figure') : text,special:'content-item'};
}
rows.Part={special:roles(article,'Art BibEntry Caption Document H Reference Sub TOCI')};
const any=roles(Object.keys(rows).join(' '),'Artifact Div NonStruct Private content-item','StructTreeRoot');
rows.Div={special:roles(any,'','content-item')};
rows.NonStruct={special:any};
allow('Artifact',roles(any,'',withHeading),withHeading);
allow('Private',any);

export const pdfStructureInclusionRules: Readonly<Record<string,PdfStructureInclusionRow>> = rows;
