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
import { itemAt } from '@mokrew/contracts/field-values';
type Point = readonly [number, number];
type Space = Readonly<{ x: number; y: number; width: number; height: number }>;

const parameterCount: Readonly<Record<string, number>> = { m: 2, l: 2, c: 6, t: 2, r: 2, v: 6,
  ae: 6, al: 6, at: 8, ar: 8, wa: 8, wr: 8, qx: 2, qy: 2, qb: 2, x: 0, e: 0, nf: 0, ns: 0 };
const commandPattern = /(ae|al|at|ar|wa|wr|qx|qy|qb|nf|ns|[mlcxetrv])([\d,.+\-\s]*)/giu;
const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u;
const circle = 2 * Math.PI;
const floor = (value: number) => Number(value.toFixed(8));
const point = (x: number, y: number): Point => [x, y];

export function readVmlClipPaths(value: string, space: Space): string[] | undefined {
  if (!(space.width > 0 && space.height > 0) || value.length > 48_000) return;
  const source = value.trim();
  const tokens = [...source.matchAll(commandPattern)];
  if (!tokens.length || tokens.map(token => token[0]).join('') !== source) return;
  let cursor = point(0, 0), origin = cursor;
  let path: string[] = [];
  let fill = true;
  const paths: string[] = [];
  const text = ([x, y]: Point) => `${floor((x - space.x) / space.width)} ${floor((y - space.y) / space.height)}`;
  const finish = () => {
    if (fill && path.some(part => /^[LCAQ] /u.test(part))) paths.push(path.join(' '));
    path = [];
    fill = true;
  };
  const go = (mode: 'M' | 'L', at: Point) => {
    if (!path.length || mode === 'M') { origin = at; mode = 'M'; }
    path.push(mode + ' ' + text(at));
    cursor = at;
  };
  const arc = (center: Point, rx: number, ry: number, start: number, sweep: number, append: boolean) => {
    if (!(rx > 0 && ry > 0) || !sweep) return;
    const onEllipse = (theta: number) => point(center[0] + rx * Math.cos(theta), center[1] + ry * Math.sin(theta));
    go(append ? 'L' : 'M', onEllipse(start));
    const sections = Math.ceil(Math.abs(sweep) / Math.PI);
    for (let i = 1; i <= sections; i++) {
      cursor = onEllipse(start + sweep * i / sections);
      path.push(`A ${floor(rx / space.width)} ${floor(ry / space.height)} 0 0 ${sweep > 0 ? 1 : 0} ${text(cursor)}`);
    }
  };
  for (const token of tokens) {
    const cmd = itemAt(token, 1).toLowerCase();
    const group = itemAt(token, 2).trim();
    const literals = group ? group.split(',').flatMap(slot => slot.trim() ? slot.trim().split(/\s+/u) : ['0']) : [];
    if (literals.some(item => !numeric.test(item) || Math.abs(Number(item)) > 2_147_483_647)) return;
    const values = literals.map(Number);
    const count = parameterCount[cmd];
    if (!count) {
      if (values.length) return;
      if (cmd === 'x' && path.length) { path.push('Z'); cursor = origin; }
      if (cmd === 'e') finish();
      if (cmd === 'nf') fill = false;
      continue;
    }
    if (values.length < count || values.length % count) return;
    if (cmd === 'qb') {
      const points: Point[] = [];
      for (let i = 0; i < values.length; i += 2) points.push(point(itemAt(values, i), itemAt(values, i + 1)));
      if (points.length < 2) return;
      if (!path.length) go('M', itemAt(points, points.length - 1));
      for (let i = 0; i < points.length - 1; i++) {
        const a = itemAt(points, i), b = itemAt(points, i + 1);
        cursor = i === points.length - 2 ? b : point((a[0] + b[0]) / 2, (a[1] + b[1]) / 2);
        path.push(`Q ${text(a)} ${text(cursor)}`);
      }
      continue;
    }
    for (let i = 0; i < values.length; i += count) {
      const [a = 0, b = 0, c = 0, d = 0, e = 0, f = 0, g = 0, h = 0] = values.slice(i, i + count);
      const locate = (x: number, y: number) => ['t', 'r', 'v'].includes(cmd) ? point(cursor[0] + x, cursor[1] + y) : point(x, y);
      if (['m', 't', 'l', 'r'].includes(cmd)) {
        go((cmd === 'm' || cmd === 't') && i === 0 ? 'M' : 'L', locate(a, b));
      } else if (cmd === 'c' || cmd === 'v') {
        const [first, second, end] = [locate(a,b), locate(c,d), locate(e,f)];
        if (!path.length) go('M', cursor);
        path.push(`C ${text(first)} ${text(second)} ${text(end)}`);
        cursor = end;
      } else if (cmd === 'qx' || cmd === 'qy') {
        const end = point(a,b), dx = a - cursor[0], dy = b - cursor[1];
        if (!(Math.abs(dx) && Math.abs(dy))) { go('L', end); continue; }
        if (!path.length) go('M', cursor);
        path.push(`A ${floor(Math.abs(dx) / space.width)} ${floor(Math.abs(dy) / space.height)} 0 0 ${(cmd === 'qx') === (dx * dy > 0) ? 1 : 0} ${text(end)}`);
        cursor = end;
      } else if (cmd === 'ae' || cmd === 'al') {
        const unit = Math.PI / (180 * 65536);
        arc(point(a, b), Math.abs(c), Math.abs(d), -e * unit, Math.max(-circle, Math.min(circle, -f * unit)), cmd === 'ae');
      } else {
        const center = point((a + c) / 2, (b + d) / 2), rx = Math.abs(c - a) / 2, ry = Math.abs(d - b) / 2;
        const theta = (x: number, y: number) => Math.atan2((y - center[1]) * rx, (x - center[0]) * ry);
        const start = theta(e,f), end = theta(g,h);
        const clockwise = cmd === 'wa' || cmd === 'wr';
        const length = ((clockwise ? end - start : start - end) + circle) % circle;
        arc(center, rx, ry, start, (length || circle) * (clockwise ? 1 : -1), cmd === 'at' || cmd === 'wa');
      }
    }
  }
  finish();
  return paths.length ? paths : undefined;
}
