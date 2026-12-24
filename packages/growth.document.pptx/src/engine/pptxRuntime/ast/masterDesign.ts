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
export const PPTX_DESIGN_MASTER_ID_MIN = 0x80000000;
export const PPTX_DESIGN_MASTER_ID_MAX = 0xffffffff;
export const PPTX_LAYOUT_PLACEHOLDER_TYPES = new Set([
  'title', 'body', 'ctrTitle', 'subTitle', 'dt', 'sldNum', 'ftr', 'hdr', 'obj', 'chart', 'tbl',
  'clipArt', 'dgm', 'media', 'sldImg', 'pic',
]);
export const PPTX_DESIGN_FONT_FIELDS = [
  'majorLatin', 'majorEastAsian', 'majorComplexScript', 'minorLatin', 'minorEastAsian', 'minorComplexScript',
] as const;
export const PPTX_DESIGN_FONT_TOKENS = Object.freeze({
  '+mj-lt': 'majorLatin', '+mj-ea': 'majorEastAsian', '+mj-cs': 'majorComplexScript',
  '+mn-lt': 'minorLatin', '+mn-ea': 'minorEastAsian', '+mn-cs': 'minorComplexScript',
});
export const PPTX_DEFAULT_DESIGN_COLOR_MAP = Object.freeze({
  bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2', accent1: 'accent1', accent2: 'accent2', accent3: 'accent3',
  accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hlink: 'hlink', folHlink: 'folHlink',
});
export const PPTX_DEFAULT_DESIGN_COLORS = Object.freeze({
  dk1: '000000', lt1: 'FFFFFF', dk2: '203040', lt2: 'E8EFF5',
  accent1: '156082', accent2: 'E97132', accent3: '196B24', accent4: '0F9ED5', accent5: 'A02B93', accent6: '4EA72E',
  hlink: '0563C1', folHlink: '954F72',
});
export const pptxMasterDesignCommands = new Set([
  'presentation.addSlideMaster', 'presentation.duplicateSlideMaster', 'presentation.renameSlideMaster',
  'presentation.deleteSlideMaster', 'presentation.setSlideMasterPreserve',
  'presentation.addSlideLayout', 'presentation.moveSlideLayout', 'presentation.renameSlideLayout',
  'presentation.deleteSlideLayout', 'presentation.addLayoutPlaceholder', 'presentation.setLayoutPlaceholder',
  'presentation.setSlideMasterFonts', 'presentation.resetSlidePlaceholders',
]);

export type PptxDesignBounds = Readonly<{ x: number; y: number; width: number; height: number }>;
export type PptxDesignFonts = Partial<Record<typeof PPTX_DESIGN_FONT_FIELDS[number], string>>;
export type PptxDesignMasterCommand = Readonly<{
  kind: 'presentation.addSlideMaster' | 'presentation.duplicateSlideMaster'; masterPartPath?: string; name: string; sampleLanguage?: 'zh' | 'en';
}> | Readonly<{ kind: 'presentation.renameSlideMaster'; masterPartPath: string; name: string }>
  | Readonly<{ kind: 'presentation.deleteSlideMaster'; masterPartPath: string }>
  | Readonly<{ kind: 'presentation.setSlideMasterPreserve'; masterPartPath: string; preserve: boolean }>
  | Readonly<{ kind: 'presentation.setSlideMasterFonts'; masterPartPath: string; name?: string; fonts?: PptxDesignFonts }>
  | Readonly<{ kind: 'presentation.addSlideLayout'; masterPartPath: string; name: string }>
  | Readonly<{ kind: 'presentation.moveSlideLayout'; layoutPartPath: string; position: number }>
  | Readonly<{ kind: 'presentation.renameSlideLayout'; layoutPartPath: string; name: string }>
  | Readonly<{ kind: 'presentation.deleteSlideLayout'; layoutPartPath: string }>
  | Readonly<{ kind: 'presentation.addLayoutPlaceholder'; layoutPartPath: string; type: string; bounds: PptxDesignBounds; vertical?: boolean }>
  | Readonly<{ kind: 'presentation.setLayoutPlaceholder'; layoutPartPath: string; shapeId: string; type?: string; bounds?: PptxDesignBounds }>;
export type PptxDesignPartRelation = Readonly<{ owner: string; destination: string; id: string }>;
