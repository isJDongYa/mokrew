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
import type { MediaDecoder } from './media-decoder.js';

type AudioChannel =
  | { rms: number; frequencies: ReturnType<typeof spectrum> }
  | { min: number; max: number; rms: number }
  | { peak: number; peakSample: number; jump: number; jumpSample: number; rms: number; clipped: number };
type AudioRow =
  | { start: number; end: number; channels: AudioChannel[] }
  | { sample: number; ordinal: number; values: number[] };

// All positions are decoded sample frames, never interleaved sample offsets.
export async function audioAnalysis(decoder: MediaDecoder, args: string[], channels: number, start: number, rate: number,
  mode: string, window?: number, chosen?: number[]) {
  const stride = 8 * channels;
  const rows: AudioRow[] = [];
  const span = window ?? (mode === 'spectrum' ? 2048 : mode === 'waveform' ? Math.ceil(rate / 10) : Infinity);
  if (mode === 'spectrum' && span > 65536) throw new Error('频谱窗口不能超过 65536 个采样帧');
  function metrics() {
    const pcm: number[] = [];
    return { min: Infinity, max: -Infinity, power: 0, peak: -1, peakSample: 0, jump: 0, jumpSample: 0, clipped: 0, pcm };
  }
  const previous = new Float64Array(channels);
  let stats = Array.from({ length: channels }, metrics);
  let position = start;
  const flush = (end: number) => {
    if (end <= position || mode === 'samples') return;
    if (rows.length * channels >= 20000) throw new Error('窗口过多，请增大 window 或缩小范围');
    const result = stats.map(({ min, max, power, peak, peakSample, jump, jumpSample, clipped, pcm }) => {
      const rms = Math.sqrt(power / (end - position));
      if (mode === 'spectrum') return { rms, frequencies: spectrum(i => itemAt(pcm, i), pcm.length, rate) };
      return mode === 'waveform' ? { min, max, rms } : { peak, peakSample, jump, jumpSample, rms, clipped };
    });
    rows.push({ start: position, end, channels: result });
    stats = Array.from({ length: channels }, metrics);
    position = end;
  };
  const length = await decoder.records(args, stride, (raw, offset) => {
    const limit = start + offset + raw.length / stride;
    if (mode === 'samples') {
      for (let i = start + offset; i < limit;) {
        const sample = chosen ? chosen[rows.length] : i;
        if (sample === undefined || sample >= limit) break;
        if (rows.length * channels >= 100000) throw new Error('精确数值过多，请分段读取或使用 waveform');
        const at = (sample - start - offset) * stride;
        rows.push({ sample, ordinal: sample + 1, values: Array.from({ length: channels }, (_, c) => raw.readDoubleLE(at + c * 8)) });
        i = sample + 1;
      }
      return;
    }
    let at = 0;
    for (let sample = start + offset; sample < limit; sample++) {
      for (let c = 0; c < channels; c++, at += 8) {
        const x = raw.readDoubleLE(at), s = itemAt(stats, c);
        s.min = Math.min(s.min, x);
        s.max = Math.max(s.max, x);
        s.power += x * x;
        if (Math.abs(x) >= 1) s.clipped++;
        if (Math.abs(x) > s.peak) { s.peak = Math.abs(x); s.peakSample = sample }
        const diff = sample === start ? 0 : Math.abs(x - itemAt(previous, c));
        if (diff > s.jump) { s.jump = diff; s.jumpSample = sample }
        if (mode === 'spectrum') s.pcm.push(x);
        previous[c] = x;
      }
      if (sample + 1 === position + span) flush(sample + 1);
    }
  });
  flush(start + length);
  return { length, rows };
}

// Hann-windowed radix-2 FFT. Keep the strongest local peaks, including their actual bin frequencies.
function spectrum(value: (i: number) => number, length: number, rate: number) {
  if (length > 65536) throw new Error('频谱窗口不能超过 65536 个采样帧');
  const n = Math.max(4, 2 ** Math.ceil(Math.log2(length)));
  const re = new Float64Array(n), im = new Float64Array(n);
  for (let i = 0, j = 0; i < length; i++) {
    re[j] = value(i) * (0.5 - 0.5 * Math.cos(2 * Math.PI * i / length));
    let bit = n / 2;
    while (j & bit) { j ^= bit; bit >>= 1 }
    j |= bit;
  }
  for (let width = 2; width <= n; width *= 2) {
    for (let k = 0; k < width / 2; k++) {
      const a = -2 * Math.PI * k / width;
      const cos = Math.cos(a), sin = Math.sin(a);
      for (let i = k; i < n; i += width) {
        const j = i + width / 2;
        const x = cos * itemAt(re, j) - sin * itemAt(im, j), y = sin * itemAt(re, j) + cos * itemAt(im, j);
        re[j] = itemAt(re, i) - x;
        im[j] = itemAt(im, i) - y;
        re[i] = itemAt(re, i) + x;
        im[i] = itemAt(im, i) + y;
      }
    }
  }
  const bins = Array.from({ length: n / 2 + 1 }, (_, i) => ({ hz: i * rate / n, amplitude: Math.hypot(itemAt(re, i), itemAt(im, i)) * 4 / length }));
  return bins.filter((b, i) => i && b.amplitude > itemAt(bins, i - 1).amplitude && b.amplitude >= (bins[i + 1]?.amplitude ?? 0))
    .sort((a, b) => b.amplitude - a.amplitude).slice(0, 8);
}

export async function frameAnalysis(decoder: MediaDecoder, args: string[], start: number, end: number, timestamp: (index: number) => number) {
  const pixels = 64 * 36;
  const prior = Buffer.alloc(pixels);
  type Row = { frame: number; ordinal: number; pts: number; brightness: number; change: number; difference: number };
  const rows: Row[] | undefined = end - start <= 20000 ? [] : undefined;
  const largestChanges: Row[] = [];
  let last = 0;
  const scanned = await decoder.records(args, pixels, (raw, offset) => {
    for (let at = 0; at < raw.length; at += pixels) {
      const frame = start + offset + at / pixels;
      let sum = 0, difference = 0;
      for (let i = 0; i < pixels; i++) {
        const value = itemAt(raw, at + i);
        sum += value;
        difference += Math.abs(value - itemAt(prior, i));
        prior[i] = value;
      }
      const brightness = sum / pixels;
      const row = { frame, ordinal: frame + 1, pts: timestamp(frame), brightness,
        change: frame === start ? 0 : brightness - last, difference: frame === start ? 0 : difference / pixels };
      rows?.push(row);
      if (largestChanges.length < 16 || row.difference > itemAt(largestChanges, largestChanges.length - 1).difference) {
        largestChanges.push(row);
        largestChanges.sort((a, b) => b.difference - a.difference);
        if (largestChanges.length > 16) largestChanges.pop();
      }
      last = brightness;
    }
  });
  if (scanned !== end - start) throw new Error('帧数与显示时间索引不一致，无法确认分析覆盖范围');
  return { scanned, grid: '64×36', largestChanges, rows,
    detail: rows ? undefined : '已扫描全部所选帧。按不超过 20000 帧的区间调用可获取逐帧数据。' };
}
