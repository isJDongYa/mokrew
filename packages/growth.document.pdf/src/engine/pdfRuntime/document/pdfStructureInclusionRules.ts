// ISO 32000-2:2020 Annex L.2 and ISO/TS 32005:2023 Table 5, including July 2024 errata.
// https://pdf-issues.pdfa.org/32000-2-2020/clauseAnnexL.html
// https://pdf-issues.pdfa.org/32005-2023/clause07.html
// Table entries follow the PDF Association's Tagging PDF School structure relationship data.
// https://taggedpdfschool.pdfa.org/api/db/json/structureRelationships
interface PdfStructureInclusionRow {
  allowed?: string;
  once?: string;
  required?: string;
  grouped?: string;
  special?: string;
  sequence?: string;
}

export const pdfStructureInclusionRules: Readonly<Record<string, PdfStructureInclusionRow>> = {
  StructTreeRoot: {
    required: 'Document',
  },
  Annot: {
    allowed: 'Annot Art Artifact BibEntry Code Div Em FENote Figure Formula Lbl Link NonStruct Note Private Quote Ruby Sect Span Strong Sub Warichu content-item',
    grouped: 'Aside BlockQuote Caption DocumentFragment Form H Hn L P Part Reference Table Title',
  },
  Art: {
    allowed: 'Annot Artifact Aside BlockQuote Code Div DocumentFragment FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Sect TOC Table Title',
    once: 'Caption H',
  },
  Artifact: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Document DocumentFragment Em FENote Figure Form Formula Hn Index L LBody LI Lbl Link NonStruct Note P Part Private Quote RB RP RT Reference Ruby Sect Span Strong Sub TBody TD TFoot TH THead TOC TOCI TR Table Title WP WT Warichu content-item',
    once: 'Caption H',
  },
  Aside: {
    allowed: 'Annot Art Artifact BlockQuote Code Div Document DocumentFragment FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Reference Sect TOC Table content-item',
    once: 'Caption H',
  },
  BibEntry: {
    allowed: 'Annot Artifact Div Em FENote Figure Lbl Link NonStruct Note P Part Private Reference Span Strong content-item',
  },
  BlockQuote: {
    allowed: 'Annot Art Artifact BlockQuote Code Div Document DocumentFragment FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Reference Sect TOC Table content-item',
    once: 'Caption H',
  },
  Caption: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Sub Table Warichu content-item',
    once: 'H',
    grouped: 'DocumentFragment',
  },
  Code: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Sub Table Warichu content-item',
    once: 'Caption',
    grouped: 'DocumentFragment',
  },
  Div: {
    special: 'Annot Art Artifact Aside BibEntry BlockQuote Caption Code Div Document DocumentFragment Em FENote Figure Form Formula H Hn Index L LBody LI Lbl Link NonStruct Note P Part Private Quote RB RP RT Reference Ruby Sect Span Strong Sub TBody TD TFoot TH THead TOC TOCI TR Table Title WP WT Warichu',
  },
  Document: {
    allowed: 'Annot Art Artifact Aside BlockQuote Code Div Document DocumentFragment FENote Figure Form Formula Hn Index L Link NonStruct Note P Part Private Sect TOC Table Title',
    once: 'H',
  },
  DocumentFragment: {
    allowed: 'Annot Art Artifact Aside BlockQuote Code Div Document DocumentFragment FENote Figure Form Formula Hn Index L Link NonStruct Note P Part Private Sect TOC Table Title',
    once: 'H',
  },
  Em: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
  },
  FENote: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Sub Table Warichu content-item',
    grouped: 'Caption DocumentFragment',
  },
  Figure: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Table Warichu content-item',
    once: 'Caption H',
    grouped: 'Sub',
  },
  Form: {
    allowed: 'Artifact BibEntry Div FENote Lbl NonStruct Note Private content-item',
    once: 'Caption',
    grouped: 'Code Figure Formula L Part Reference Table',
  },
  Formula: {
    allowed: 'Annot Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Span Strong Sub Table Warichu content-item',
    once: 'Caption H',
  },
  H: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
    once: 'Sect',
  },
  Hn: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
    once: 'Sect',
  },
  Index: {
    allowed: 'Annot Artifact Div FENote Figure Formula H Hn L NonStruct Note P Part Private Reference Sect Table',
    once: 'Caption',
  },
  L: {
    allowed: 'Artifact L LI NonStruct Private',
    once: 'Caption',
  },
  Lbl: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
  },
  LBody: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Hn Index L Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Sub Table Warichu content-item',
    once: 'Caption H',
  },
  LI: {
    allowed: 'Artifact Div LBody Lbl NonStruct Private content-item',
  },
  Link: {
    allowed: 'Annot Art Artifact BibEntry Code Div Em FENote Figure Formula Lbl NonStruct Note Private Quote Reference Ruby Sect Span Strong Sub Warichu content-item',
    grouped: 'Aside BlockQuote Caption DocumentFragment Form H Hn L P Part Table Title',
  },
  NonStruct: {
    special: 'Annot Art Artifact Aside BibEntry BlockQuote Caption Code Div Document DocumentFragment Em FENote Figure Form Formula H Hn Index L LBody LI Lbl Link NonStruct Note P Part Private Quote RB RP RT Reference Ruby Sect Span Strong Sub TBody TD TFoot TH THead TOC TOCI TR Table Title WP WT Warichu content-item',
  },
  Note: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Code Div Em FENote Figure Form Formula Index L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Sect Span Strong Sub Table Warichu content-item',
    once: 'Caption',
    grouped: 'DocumentFragment',
  },
  P: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula L Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Table Warichu content-item',
  },
  Part: {
    special: 'Annot Art Artifact Aside BibEntry BlockQuote Caption Code Div Document DocumentFragment FENote Figure Form Formula H Hn Index L Lbl Link NonStruct Note P Part Private Reference Sect Sub TOC TOCI Table Title',
  },
  Private: {
    allowed: 'Annot Art Artifact Aside BibEntry BlockQuote Caption Code Div Document DocumentFragment Em FENote Figure Form Formula H Hn Index L LBody LI Lbl Link NonStruct Note P Part Private Quote RB RP RT Reference Ruby Sect Span Strong Sub TBody TD TFoot TH THead TOC TOCI TR Table Title WP WT Warichu content-item',
  },
  Quote: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
  },
  RB: {
    allowed: 'Annot Artifact Em Form Link NonStruct Private Quote Reference Span Strong Sub',
    special: 'content-item',
  },
  Reference: {
    allowed: 'Annot Artifact BibEntry Em FENote Figure Lbl Link NonStruct Note Private Span Strong content-item',
  },
  RP: {
    allowed: 'Annot Artifact Em Form Link NonStruct Private Quote Reference Span Strong Sub',
    special: 'content-item',
  },
  RT: {
    allowed: 'Annot Artifact Em Form Link NonStruct Private Quote Reference Span Strong Sub',
    special: 'content-item',
  },
  Ruby: {
    allowed: 'NonStruct Private content-item',
    sequence: 'RB RP RT',
  },
  Sect: {
    allowed: 'Annot Art Artifact Aside BlockQuote Caption Code Div DocumentFragment FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Part Private Sect TOC Table Title',
    once: 'H',
  },
  Span: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
  },
  Strong: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Sub Warichu content-item',
  },
  Sub: {
    allowed: 'Annot Artifact BibEntry Code Em FENote Figure Form Formula L Lbl Link NonStruct Note Private Quote Reference Ruby Span Strong Warichu content-item',
  },
  Table: {
    allowed: 'Artifact NonStruct Private TBody TR',
    once: 'Caption TFoot THead',
  },
  TBody: {
    allowed: 'Artifact NonStruct Private TR',
  },
  TD: {
    allowed: 'Annot Art Artifact BibEntry Code Div Em FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Private Quote Reference Ruby Sect Span Strong Table Warichu content-item',
    once: 'H',
  },
  TFoot: {
    allowed: 'Artifact NonStruct Private TR',
  },
  TH: {
    allowed: 'Annot Art Artifact BibEntry Code Div Em FENote Figure Form Formula Hn Index L Lbl Link NonStruct Note P Private Quote Reference Ruby Sect Span Strong Table Warichu content-item',
    once: 'H',
  },
  THead: {
    allowed: 'Artifact NonStruct Private TR',
  },
  Title: {
    allowed: 'Annot Artifact Aside BibEntry Code Div Em FENote Figure Form Formula L Lbl Link NonStruct Note P Part Private Quote Reference Ruby Span Strong Table Warichu content-item',
    once: 'Caption',
  },
  TOC: {
    allowed: 'Artifact NonStruct Part Private TOC TOCI',
    once: 'Caption',
  },
  TOCI: {
    allowed: 'Artifact Div Lbl NonStruct P Private Reference TOC',
  },
  TR: {
    allowed: 'Artifact NonStruct Private TD TH',
  },
  Warichu: {
    allowed: 'NonStruct Private content-item',
    sequence: 'WP WT',
  },
  WP: {
    allowed: 'Annot Artifact Em Figure Form Link NonStruct Private Quote Reference Span Strong Sub',
    special: 'content-item',
  },
  WT: {
    allowed: 'Annot Artifact Em Form Link NonStruct Private Quote Reference Span Strong Sub',
    special: 'content-item',
  },
};
