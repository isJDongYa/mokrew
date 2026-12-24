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
import type { OfficeWordInfrastructureElement } from '@mokrew/document/opc/ooxml/index';
import type { WordTableBorderEdit } from '../wordTypes.js';

type GlyphEffect = boolean | {
    distance: number; alpha: number; extent: number;
  } | {
    color: string; radius: number; alpha: number;
  } | {
    color: string; direction: number; distance: number; blur: number; alpha: number;
  };

export type RunProperties = {
  verticalAlign?: string; glyphOutline?: string | {
    width: number; transparency: number; angle?: number; endColor?: string; color: string;
  } | {
    width: number; color: string;
  }; glyphDepth?: boolean; glyphReflection?: GlyphEffect; glyphGlow?: GlyphEffect; glyphShadow?: GlyphEffect; openType?: Partial<{
    ligatures: string | undefined; numForm: string | undefined; numSpacing: string | undefined;
    cntxtAlts: boolean | undefined; stylisticSets: {
      id: number; enabled: boolean;
    }[] | undefined;
  }>; glyphFill?: string | {
    transparency: number; angle?: number; endColor?: string; color: string;
  }; border?: {
    color?: string; space?: number; width?: number; style: string;
  }; shading?: {
    themeFillShade?: string; themeFillTint?: string; themeFill?: string; fill?: string; color?: string;
    pattern?: string;
  }; highlightName?: string; highlight?: string | null; themeShade?: string; themeTint?: string;
  themeColor?: string; color?: string; position?: number; scaling?: number; fitWidth?: number;
  fitGroup?: string; characterSpacing?: number; kerning?: number; complexScriptFontSize?: number;
  fontSize?: number; eastAsianLayout?: {
    verticalCompress?: boolean; vertical?: boolean; combineBrackets?: string; combine?: boolean;
    id?: number;
  }; snapToGrid?: boolean; complexScript?: boolean; rightToLeft?: boolean; bidiLanguage?: string;
  eastAsiaLanguage?: string; language?: string; complexScriptFont?: string; eastAsiaFont?: string;
  highAnsiFont?: string; asciiFont?: string; fontHint?: string; fontReferences?: {
    [k: string]: string;
  }; fontFamily?: string; noProof?: boolean; webHidden?: boolean; hidden?: boolean; imprint?: boolean;
  emboss?: boolean; shadow?: boolean; outline?: boolean; capitalization?: string; emphasis?: string;
  doubleStrike?: boolean; strike?: boolean; underline?: boolean; underlineStyle?: string; underlineColor?: string;
  complexItalic?: boolean; complexBold?: boolean; italic?: boolean; bold?: boolean;
};

export type ParagraphProperties = {
  tabStops?: {
    leader?: string; position: number; alignment: string;
  }[] | undefined; mirrorIndents?: boolean; adjustRightIndent?: boolean; snapToGrid?: boolean;
  autoSpaceEastAsianNumber?: boolean; autoSpaceEastAsianLatin?: boolean; topLinePunctuation?: boolean;
  overflowPunctuation?: boolean; wordWrap?: boolean; kinsoku?: boolean; textAlignment?: string;
  collapsed?: boolean; dropCap?: {
    variant: string | undefined; lines: number; spacing: number;
  }; textDirection?: string; bidi?: boolean; suppressAutoHyphens?: boolean; pageBreakBefore?: boolean;
  suppressLineNumbers?: boolean; widowControl?: boolean; keepLines?: boolean; keepWithNext?: boolean;
  hangingIndent?: number; firstLineIndent?: number; endIndent?: number; startIndent?: number;
  rightIndent?: number; leftIndent?: number; spaceAfter?: number; spaceBefore?: number; hangingChars?: number;
  firstLineChars?: number; endChars?: number; startChars?: number; rightChars?: number; leftChars?: number;
  spaceAfterLines?: number; spaceBeforeLines?: number; contextualSpacing?: boolean; spaceAfterAuto?: boolean;
  spaceBeforeAuto?: boolean; lineRule?: string; lineSpacing?: number; shading?: {
    themeFillShade?: string; themeFillTint?: string; themeFill?: string; fill?: string; color?: string;
    pattern?: string;
  }; borders?: Record<string, WordTableBorderEdit>; alignment?: string; numberingLevel?: number;
  numberingId?: string; styleId?: string;
};

export type TableProperties = {
  cellMargins?: Record<string, number>; borderDeclarations?: OfficeWordInfrastructureElement;
  look?: {
    firstRow: boolean; lastRow: boolean; firstColumn: boolean; lastColumn: boolean; horizontalBanding: boolean;
    verticalBanding: boolean;
  }; lookDeclaration?: {
    valid: boolean; switches: Record<string, {
      authored?: string; mask?: boolean; named?: boolean; source: string; conflict: boolean;
    }>; value?: string;
  }; columnBandSize?: number; rowBandSize?: number; borders?: Record<string, WordTableBorderEdit>;
  shading?: {
    themeFillShade?: string; themeFillTint?: string; themeFill?: string; fill?: string; color?: string;
    pattern?: string;
  }; cellSpacing?: number; indent?: number; layout?: string; alignment?: string; width?: {
    type: string;
  } | {
    type: string; value: number;
  }; bidiVisual?: boolean;
};

export type RowProperties = {
  conditionalRegion?: {
    flags: {
      [k: string]: boolean;
    }; mask?: string;
  }; cantSplit?: boolean; repeatHeader?: boolean; heightRule?: string; height?: number;
};

export type CellProperties = {
  conditionalRegion?: {
    flags: {
      [k: string]: boolean;
    }; mask?: string;
  }; fitText?: boolean; margins?: Record<string, number>; borders?: Record<string, WordTableBorderEdit>;
  shading?: {
    themeFillShade?: string; themeFillTint?: string; themeFill?: string; fill?: string; color?: string;
    pattern?: string;
  }; textDirection?: string; verticalAlign?: string; width?: {
    type: string;
  } | {
    type: string; value: number;
  };
};

export type WordPageLayout = {
  lineNumbering?: {
    restart: string; distance?: number; start?: number; countBy?: number;
  }; pageBorders?: {
    display: string; offsetFrom: string; zOrder: string; edges: {
      [k: string]: {
        frame?: boolean; shadow?: boolean; sizeValue?: number; size?: number; space?: number;
        resolvedColor?: string; color?: string; style: string;
      };
    };
  }; grid?: {
    manuscript?: {
      rows: number; columns: number; color: string | undefined; previousOrientation: string | undefined;
      previousDirection: string | undefined;
    }; characterSpace?: number; linePitch?: number; type: string;
  }; textDirection?: string; verticalAlignment?: string; pageChapterSeparator?: string; pageChapterStyle?: number;
  pageNumberFormat?: string; pageNumberStart?: number; headerDistance: number; footerDistance: number;
  columns: {
    equalWidth?: boolean; items?: {
      spacing?: number; width?: number;
    }[] | undefined; count: number | undefined; spacing: number; separator: boolean;
  }; sectionStart: string; rightToLeftGutter?: boolean; bidi?: boolean; width: number; height: number;
  orientation: string; margins: {
    top: number; right: number; bottom: number; left: number;
  }; gutter: number; footnoteColumns?: number;
};
