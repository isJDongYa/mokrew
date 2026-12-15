export type PptxModel3dSource = Readonly<{
  relationshipId: string;
  relationshipType?: string;
  targetMode?: string;
  target?: string;
  partPath?: string;
  contentType?: string;
  byteLength?: number;
  resourceId?: string;
  validRelationship: boolean;
}>;

type SourceChoices = Readonly<{ embedded?: PptxModel3dSource; linked?: PptxModel3dSource }>;

export type PptxModel3d = Readonly<{
  drawingId?: string;
  pairedDrawing?: boolean;
  display?: Readonly<{
    camera?: Readonly<Record<string, unknown>>;
    transform?: Readonly<Record<string, unknown>>;
    viewport?: Readonly<Record<string, unknown>>;
    lighting?: readonly Readonly<Record<string, unknown>>[];
  }>;
  primaryDrawingId?: string;
  relationshipId?: string;
  relationshipType?: string;
  targetMode?: string;
  partPath?: string;
  contentType?: string;
  byteLength?: number;
  externalTarget?: string;
  resourceId?: string;
  sources: SourceChoices;
  attribution?: PptxModel3dSource;
  raster?: Readonly<{
    relationshipId?: string;
    partPath?: string;
    mimeType?: string;
    renderer?: string;
    rendererVersion?: string;
    resourceId?: string;
    sources: SourceChoices;
  }>;
}>;
