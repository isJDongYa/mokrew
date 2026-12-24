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
import { isList } from '@mokrew/contracts/field-values';
import { posix } from 'node:path';

export function allocateViewPropertiesPath(presentation:string, paths:Iterable<string, void, void>) {
  const used=new Set([...paths].map(path=>path.toLowerCase()));
  for(let index=1; ; index++) {
    const candidate=posix.join(posix.dirname(presentation),'viewProps'+(index===1?'':index)+'.xml');
    if(!used.has(candidate.toLowerCase())) return candidate;
  }
}

// A normal-view splitter measures the left or top area as a percentage
// of the available work area. Hidden panes keep their last restored size.
type Fraction = Readonly<{ numerator: number; denominator: number }>;
type Position = Readonly<{ percentage: number; autoAdjust: boolean }>;
type State = 'minimized' | 'restored' | 'maximized';
type PlainView = Readonly<{
  left?: Position;
  top?: Position;
  horizontalSplitter: string;
  verticalSplitter: string;
  showOutlineIcons: boolean;
  snapVerticalSplitter: boolean;
  preferSingleView: boolean;
}>;
type View = {
  normalView?: PlainView;
  slideViewport?: Readonly<{ variableScale: boolean; scale?: Readonly<{ x: Fraction; y: Fraction }>;
    origin?: Readonly<{ x: number; y: number }> }>;
};
type Splitters = Partial<{ left: number; top: number; horizontalSplitter: State; verticalSplitter: State }>;

function position(value: number | undefined, old: Position | undefined, fallback: number) {
  if (value === undefined) return old ?? Object.freeze({ percentage: fallback, autoAdjust: true });
  if (!Number.isFinite(value) || value < 0 || value > 100 || Math.round(value * 100) / 100 !== value) {
    throw new RangeError('PPTX pane size must be a percentage between 0 and 100 with at most two decimals');
  }
  return Object.freeze({ percentage: value, autoAdjust: old?.autoAdjust ?? true });
}

function bar(value: State | undefined, old?: string) {
  if (value === undefined) return old ?? 'restored';
  if (value !== 'minimized' && value !== 'restored' && value !== 'maximized') {
    throw new TypeError('Invalid PPTX splitter state');
  }
  return value;
}

export function currentPptxView(previous: View, input: { zoomPercent?: number; paneLayout?: Splitters }) {
  const { zoomPercent, paneLayout } = input;
  const next: View = {};
  if (zoomPercent !== undefined) {
    if (!Number.isInteger(zoomPercent) || zoomPercent < 10 || zoomPercent > 400) {
      throw new RangeError('PPTX zoom must be an integer from 10 to 400');
    }
    const factor = Object.freeze({ numerator: zoomPercent, denominator: 100 });
    next.slideViewport = Object.freeze({ variableScale: false, scale: Object.freeze({ x: factor, y: factor }),
      origin: previous.slideViewport?.origin ?? Object.freeze({ x: 0, y: 0 }) });
  }
  if (paneLayout !== undefined) {
    const allowed = ['left','top','horizontalSplitter','verticalSplitter'];
    if (!paneLayout || typeof paneLayout !== 'object' || isList(paneLayout)
      || !Object.keys(paneLayout).length || Object.keys(paneLayout).some(key => !allowed.includes(key))) {
      throw new TypeError('Invalid PPTX pane layout');
    }
    const old = previous.normalView;
    next.normalView = Object.freeze({
      horizontalSplitter: bar(paneLayout.horizontalSplitter, old?.horizontalSplitter),
      verticalSplitter: bar(paneLayout.verticalSplitter, old?.verticalSplitter),
      showOutlineIcons: old?.showOutlineIcons ?? true,
      snapVerticalSplitter: old?.snapVerticalSplitter ?? false,
      preferSingleView: old?.preferSingleView ?? false,
      left: position(paneLayout.left, old?.left, 20),
      top: position(paneLayout.top, old?.top, 85),
    });
  }
  return next;
}
