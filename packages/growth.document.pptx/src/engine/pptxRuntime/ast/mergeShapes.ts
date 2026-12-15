import type { GeometryDefinition } from '@mokrew/document/drawing/shape-geometry';

export type PptxShapeMergeOperation = 'union' | 'intersect' | 'subtract' | 'combine' | 'fragment';
export type PptxShapeMergeCommand = Readonly<{
  kind: 'presentation.mergeShapes';
  slideId: string;
  shapeIds: readonly string[];
  operation: PptxShapeMergeOperation;
}>;
export type PptxShapeMergeBounds = Readonly<{ x: number; y: number; width: number; height: number }>;
export type PptxShapeMergeWrite = Readonly<{
  kind: 'mergeShapeGeometry';
  slideId: string;
  shapeId: string;
  sourceIds: readonly string[];
  bounds: PptxShapeMergeBounds;
  geometry: GeometryDefinition;
}>;
