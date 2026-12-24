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
import { effectivePptxRun } from '../ast/textCascade.js';
import type { PageFonts } from '../render/pageFonts.js';
import type { FitProfile } from './profiles.js';

import type { PresentationDrawing, PresentationTheme } from '../presentationTypes.js';
import type { PresentationBodyProperties } from '../presentation/drawingModel.js';
type Body = NonNullable<PresentationDrawing['textBody']>;
type Method = 'joint-reflow' | 'measured-steps' | 'authored';
type Measurement = { scale:number; reduction:number };
type Candidate = readonly [scale:number, reduction?:number];
const measuredRegularFace = 'c886ca3172d8ce9189976992d145ec090500a4ff516ecb9d4df56b1a78336247';

function measuredRuns(body: Body, theme: PresentationTheme, faces: PageFonts) {
  return body.paragraphs?.every(paragraph => !paragraph.bullet && !paragraph.lineSpacing &&
    !paragraph.rightToLeft && paragraph.runs?.every(run => {
      const style = effectivePptxRun(paragraph,run,theme.fonts).values;
      return !run.math && !run.fieldId && /^[0-9]+$/u.test(run.text) &&
        style.fontFamily === 'Courier New' && style.fontSize === 24 && !style.bold && !style.italic &&
        !style.spacing && !style.baseline;
    })) && !faces.resolve('Courier New','regular') && faces.has('Courier New') &&
    faces.system('Courier New','regular')?.digest === measuredRegularFace;
}

// In a normal document only an authored pair can request a measurement.
// The current content, resolved face and frame must reproduce it.
export function fitMeasurement(page: { fitProfile?:FitProfile; theme:PresentationTheme; typefaces:PageFonts },
  body: Body, properties: PresentationBodyProperties, plain: boolean, columns: number): Method | undefined {
  const { fitProfile, theme, typefaces } = page;
  const shrink = properties.overflow === 'text-autofit';
  if (fitProfile === 'local-steps') return shrink ? 'measured-steps' : undefined;
  if (!plain || fitProfile === 'measure-and-reflow') return;
  if (!fitProfile) {
    if (shrink && columns === 1 && ((properties.fontScale ?? 100) < 100 || (properties.lineSpaceReduction ?? 0) > 0) &&
        measuredRuns(body,theme,typefaces)) return 'authored';
  } else if ((shrink || fitProfile === 'joint-reflow') && measuredRuns(body,theme,typefaces)) return fitProfile;
  return undefined;
}

// Both measured families use the engine's ordinary full line reflow at
// each candidate. Steps preserve authored leading. Joint trials choose it.
const steps: readonly Candidate[] = [[1],[.9],[.8],[.7],[.6],[.5],[.4],[.3],[.25]];
const jointSteps: readonly Candidate[] = [
  [1,0], [1,10], [.925,0], [.925,10],
  ...Array.from({length:10},(_,i):Candidate=>[(92500-i*7500)/100000,20]),
];

export function measuredFit<T extends Measurement>(method: Method, properties: PresentationBodyProperties,
  measure: (scale:number, reduction:number|undefined, joint:boolean) => T, fits: (layout:T) => boolean) {
  const joint = method !== 'measured-steps';
  const probes: {scale:number; reduction?:number; fits:boolean}[] = [];
  for (const [scale,reduction] of joint ? jointSteps : steps) {
    const layout = measure(scale,reduction,joint);
    const ok = fits(layout);
    probes.push(reduction === undefined ? {scale,fits:ok} : {scale,reduction,fits:ok});
    if (!ok && scale > .25) continue;
    if (method === 'authored' && (!ok || scale * 100 !== (properties.fontScale ?? 100) ||
        layout.reduction !== (properties.lineSpaceReduction ?? 0))) return;
    return {layout,scale,probes,exhausted:!ok,method:joint ? 'joint-reflow' : 'measured-steps'};
  }
  return undefined;
}

// This profile snaps the measured monospaced advance to eighths of a point.
// The last line retains one quarter of the leading removed between lines.
// A growing shape reserves a slightly larger line box than its text occupies.
export function jointAdvance(width:number) {
  return Math.round(width*8)/8;
}
export function jointLineHeight(size:number, reduction:number, last=false) {
  return size*1.2*(1-reduction*(last ? .75 : 1)/100);
}
export function jointGrowthHeight(size:number, count:number) {
  return count*Math.round(size*1.21171875*12700)/12700;
}
