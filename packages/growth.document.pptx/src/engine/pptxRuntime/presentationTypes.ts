import type { ResourceSnapshot } from './ast/resourceBytes.js';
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
  readonly textBody?: { properties?: { overflow?: string; fontScale?: number; lineSpaceReduction?: number }; text?: string; paragraphs?: readonly Record<string, any>[] };
  readonly meta?: Record<string, unknown>;
  readonly [property: string]: any;
}

export interface PresentationSlide {
  readonly elements: readonly PresentationDrawing[];
  readonly name?: string;
  readonly title?: string;
  id: string;
  partPath: string;
  [property: string]: any;
}

export interface PresentationSnapshot extends ResourceSnapshot {
  readonly kind: 'pptx.presentation-ast';
  readonly retiredIdentities: import('./ast/nodeIdentity.js').PptxRetiredIdentities;
  readonly dirtyFields: Record<string, any>;
  readonly dirtyNodeIds: readonly string[];
  readonly source: any;
  readonly meta: any;
  readonly resourcePaths: readonly string[];
  presentation: Record<string, any> & {
    slides: readonly PresentationSlide[];
    partPath: string;
    package: any;
    meta: any;
    tableStyles: any;
    themes: readonly any[];
    masters: readonly any[];
    layouts: readonly any[];
    notesMasters: readonly any[];
    handoutMasters: readonly any[];
    slideSize: any;
    notesSize: any;
    conformance: 'transitional' | 'strict';
  };
  [property: string]: any;
}
