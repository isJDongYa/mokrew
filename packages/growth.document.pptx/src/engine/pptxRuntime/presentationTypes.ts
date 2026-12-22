import type { DrawingTransform } from '@mokrew/pptx-shared/drawing-frame';
import type { PptxPlaceholder } from './ast/placeholder.js';

export interface PresentationNamespaces {
  readonly conformance: 'strict' | 'transitional';
  readonly drawingml: string;
  readonly presentationml: string;
  readonly relationshipAttributes: string;
  readonly documentRelationships: string;
  readonly chart: string;
}

type ThemeNames = Readonly<Record<string, string>>;

export interface PresentationTheme {
  name?: string;
  partPath?: string;
  overridePartPath?: string;
  colorSchemeName?: string;
  fontSchemeName?: string;
  formatSchemeName?: string;
  fonts?: ThemeNames;
  colors?: Readonly<Record<string, string | undefined>>;
  colorMap?: ThemeNames;
  placeholderColor?: { index?: number; color?: string; transparency?: number };
  family?: { name?: string; id?: string; variantId?: string };
  colorVariants?: readonly { name: string; colors: ThemeNames; colorMap: ThemeNames }[];
  supplementalFonts?: { major: ThemeNames; minor: ThemeNames };
  effectStyles?: readonly {
    index: number;
    effects?: unknown;
    effectDag?: boolean;
    scene3d?: boolean;
    shape3d?: boolean;
    appearance3d?: { scene?: unknown; format?: unknown };
  }[];
}

// Internal editing helpers also accept the payload after dispatch has consumed the command kind.
export interface PresentationEdit {
  readonly kind?: string;
  [field: string]: any;
}

// Shape trees are projected slide content. Identifiers stay stable across edits and groups.
export interface PresentationDrawing extends DrawingTransform {
  readonly id: string;
  readonly type: string;
  readonly children?: readonly PresentationDrawing[];
  readonly placeholder?: PptxPlaceholder;
  readonly transformExplicit?: boolean;
  readonly textBody?: { properties?: { overflow?: string; fontScale?: number; lineSpaceReduction?: number }; text?: string; paragraphs?: readonly unknown[] };
  readonly meta?: Record<string, unknown>;
  readonly [property: string]: any;
}

export interface PresentationSlide {
  id: string;
  partPath: string;
  [property: string]: any;
}

export interface PresentationSnapshot {
  presentation: Record<string, any>;
  [property: string]: any;
}
