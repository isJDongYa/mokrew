export type WordConformance = 'strict' | 'transitional';

export type WordConversionIssue = {
  part: string;
  reason: 'legacy-markup' | 'relationship' | 'signature' | 'macro' | 'invalid-part' | 'target-schema' | 'source-schema' | 'identity';
  detail: string;
  line?: number;
};

export type WordConversion = {
  source: WordConformance;
  target: WordConformance;
  ready: boolean;
  parts?: { part:string; contentType?:string; disposition:'preserve'|'convert'|'blocked'; normalizedValues:number }[];
  changes: { part: string; namespaces: number; relationships: number; onOff: number }[];
  issues: WordConversionIssue[];
  issueCount: number;
};

export type WordSourceAttribute = {
  origin?: 'ast';
  element: string;
  attribute: string;
  authoredName: string;
  elementPath: string;
  occurrence: number;
  line: number;
  column: number;
  position: number;
  preview: string;
  quote: string;
  length: number;
};

export type WordSourcePart = { path: string; contentType?: string };

export type WordSourceAttributes =
  | { kind: 'parts'; parts: WordSourcePart[]; mainPart: string; working: boolean }
  | { kind: 'attributes'; part: WordSourcePart; version: string; rows: WordSourceAttribute[]; total: number; offset: number; pageSize: number; working: boolean }
  | { kind: 'value'; text: string; offset: number; nextOffset?: number; length: number };
