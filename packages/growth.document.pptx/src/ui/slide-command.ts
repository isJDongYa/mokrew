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
import type { PresentationEdit } from '../engine/pptxRuntime/presentationTypes.js';
import type { readChartAppearance, readChartSource, readShapeGeometry, readIconPaint } from '../engine/pptxRuntime/editor/commandInputs.js';
import type { PictureFillAsset } from '../engine/pptxRuntime/ast/pictureFills.js';
import type { PptxSlideGuide } from '../engine/pptxRuntime/presentation/slideGuides.js';

// Browser commands precede engine normalization. For example a chart being
// inserted has no series IDs yet, and an unlocked guide can carry false.
type Keys<T> = T extends object ? keyof T : never;
type InputValue<T, K> = T extends object ? K extends keyof T ? Required<T>[K] : never : never;
type AdditionalFields<T> = { [K in Exclude<Keys<T>, keyof PresentationEdit>]?: InputValue<T, K> };
type Chart = ReturnType<typeof readChartAppearance | typeof readChartSource>;
type Geometry = ReturnType<typeof readShapeGeometry>;
export type SlideGuide = Omit<PptxSlideGuide, 'locked'> & { locked?: boolean };
export type CharacterReplacement = NonNullable<PresentationEdit['replacements']>[number];
type Paint = { color: string; transparency?: number; scheme?: string };
type Tile = { scaleX: number; scaleY: number; offsetX: number; offsetY: number; alignment: string; flip: string };
type Picture = PictureFillAsset & { mode: 'stretch' | 'tile' };
type Background = { kind?: 'solid'; color: string } | { kind: 'gradient'; angle: number; stops: readonly (Paint & {position: number})[] }
  | { kind: 'pattern'; preset: string; foreground: Paint; background: Paint } | { mode: 'tile'; tile: Tile } | Picture;
type Line = NonNullable<PresentationEdit['line']>;
type Tip = Partial<NonNullable<Line['tailEnd']>>;
type ShapeLine = Omit<Line, 'headEnd' | 'tailEnd'> & { headEnd?: Tip; tailEnd?: Tip };
type DrawingAction = Omit<NonNullable<PresentationEdit['action']>, 'tooltip' | 'soundResourceId'>
  & { tooltip?: string | null; soundResourceId?: string | null };
type IconPaint = ReturnType<typeof readIconPaint>;
type Input = Omit<AdditionalFields<Chart | Geometry | IconPaint>, 'chartType'> & {
  chartType?: InputValue<Chart, 'chartType'> | 'surface' | 'doughnut';
  bounds?: NonNullable<PresentationEdit['bounds']> | {
    minimum?:number | null; maximum?:number | null; majorUnit?:number | null; minorUnit?:number | null;
  };
  targets?: NonNullable<PresentationEdit['targets']> | IconPaint['targets'];
  bounceEnd?: number | null;
  presetBounceEnd?: number | null;
  tile?: NonNullable<PresentationEdit['tile']> | boolean;
  paragraphBuild?: string | null;
  paragraphStart?: number | null;
  paragraphEnd?: number | null;
  textIntervalMs?: number | null;
  presenterPreference?: boolean;
  sectionId?: string | null;
  color?: string | null;
  date?: string | null;
  footer?: string | null;
  showBrowseStatus?: boolean | null;
  showMediaControls?: boolean | null;
  laserColor?: string | null;
  guides?: readonly SlideGuide[];
  expectedLinks?: readonly (string | null)[];
  border?: { target: string; line: ShapeLine | null };
  fill?: NonNullable<PresentationEdit['fill']> | Paint | Background | { scheme: string } | {kind:'none'} | (Picture & {kind?: 'image'}) | { crop: PresentationEdit['crop']; transparency: number } | null;
  line?: ShapeLine | null;
  background?: NonNullable<PresentationEdit['background']> | Background | null;
  action?: DrawingAction | InputValue<Geometry | Chart, 'action'> | null;
  path?: NonNullable<PresentationEdit['path']> | number;
  series?: readonly {
    name: string;
    categories?: readonly string[];
    values: readonly (number | null)[];
    xValues?: readonly (number | null)[];
    bubbleSizes?: readonly (number | null)[];
  }[];
  values?: NonNullable<PresentationEdit['values']> | Readonly<Record<string, number>>;
  brightness?: number;
  contrast?: number;
  sourceOpacity?: number;
  mapping?: 'grayscale' | 'monochrome' | 'none';
  commands?: readonly SlideCommand[];
};
export type SlideCommand = Omit<PresentationEdit, keyof Input> & Input;
export type SlidePatch = Omit<SlideCommand, 'kind'>;
