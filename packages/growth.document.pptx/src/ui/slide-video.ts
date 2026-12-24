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
import { pptxInsertAudioPauses, pptxVideoTime, type PptxPause } from '@mokrew/pptx-shared/pptx-timeline';
import { element } from '@mokrew/workbench/ui/elements';

type Packet = { start: number; key: boolean; track: 1 | 2; data: Uint8Array<ArrayBuffer> };
export type AudioCue = { start: number; stop: number; trim: number; endTrim: number; volume: number;
  fadeIn?:number; fadeOut?:number; loop: boolean; load: () => Promise<ArrayBuffer> };
export type VideoPage = { pauses?: readonly PptxPause[]; duration: number; transition: string; direction: string; transitionMs: number;
  open: () => Promise<{ draw: (ms: number) => Promise<Blob>; close: () => void }> };
const rate = 48000;

function packet(chunk: EncodedAudioChunk | EncodedVideoChunk, track: 1 | 2): Packet {
  const data = new Uint8Array(chunk.byteLength);
  chunk.copyTo(data);
  return { data, track, start: Math.max(0, Math.round(chunk.timestamp / 1000)), key: chunk.type === 'key' };
}

// Offline mixing never plays audio through the user's speakers. Trim end is
// an offset from the end of the source, not an absolute playback timestamp.
async function narration(cues: AudioCue[], duration: number, signal: AbortSignal, pages: VideoPage[]) {
  if (!cues.length) return;
  const config: AudioEncoderConfig = { codec: 'opus', sampleRate: rate, numberOfChannels: 1, bitrate: 96000 };
  if (typeof AudioEncoder === 'undefined' || !(await AudioEncoder.isConfigSupported(config)).supported)
    throw new Error('本机不支持 Opus 音频编码。');
  const mix = new OfflineAudioContext(1, Math.ceil(duration * rate / 1000), rate);
  for (const cue of cues) {
    signal.throwIfAborted();
    const data = await cue.load();
    signal.throwIfAborted();
    const buffer = await mix.decodeAudioData(data);
    const start = cue.trim / 1000, end = buffer.duration - cue.endTrim / 1000;
    const available = Math.min(duration, cue.stop) - cue.start;
    if (end <= start || available <= 0) throw new RangeError('音频裁剪或播放区间为空。');
    const source = mix.createBufferSource(), gain = mix.createGain();
    gain.gain.value = cue.volume;
    if (cue.fadeIn || cue.fadeOut) {
      const first = Math.round(start*buffer.sampleRate), last = Math.round(end*buffer.sampleRate);
      const rise = (cue.fadeIn ?? 0)*buffer.sampleRate/1000, fall = (cue.fadeOut ?? 0)*buffer.sampleRate/1000;
      for(let channel=0;channel<buffer.numberOfChannels;channel++){
        const data=buffer.getChannelData(channel);
        for(let i=first;i<Math.min(first+rise,last);i++)data[i]=itemAt(data, i)*(i-first)/rise;
        for(let i=last-1;i>=Math.max(first,last-fall);i--)data[i]=itemAt(data, i)*(last-i)/fall;
      }
    }
    source.buffer = buffer;
    source.loop = cue.loop;
    source.loopStart = start;
    source.loopEnd = end;
    source.connect(gain).connect(mix.destination);
    source.start(cue.start / 1000, start, Math.min(available / 1000, cue.loop ? Infinity : end - start));
  }
  const samples = (await mix.startRendering()).getChannelData(0);
  pptxInsertAudioPauses(samples, rate / 1000, pages);
  const packets: Packet[] = [];
  let failure: DOMException | undefined;
  const encoder = new AudioEncoder({ output: chunk => packets.push(packet(chunk, 2)), error: error => { failure = error } });
  try {
    encoder.configure(config);
    for (let pos = 0; pos < samples.length; pos += 960) {
      signal.throwIfAborted();
      if (failure) throw failure;
      const block = new Float32Array(960);
      block.set(samples.subarray(pos, pos + 960));
      const frame = new AudioData({ data: block, format: 'f32-planar', sampleRate: rate, numberOfChannels: 1,
        numberOfFrames: 960, timestamp: Math.round(pos * 1e6 / rate) });
      try { encoder.encode(frame) } finally { frame.close() }
      // Flushing midstream terminates an Opus segment and inserts a padded
      // packet. Wait for backpressure without ending the codec timeline.
      while (encoder.encodeQueueSize > 32) {
        signal.throwIfAborted();
        if (failure) throw failure;
        await new Promise<void>(resolve => setTimeout(resolve, 0));
      }
    }
    await encoder.flush();
    if (failure) throw failure;
    if (!packets.length || packets.some((p, i) => i && p.start <= itemAt(packets, i - 1).start))
      throw new Error('音轨缺失或时间戳重复。');
    return packets;
  } finally { if (encoder.state !== 'closed') encoder.close() }
}

function paint(ctx: CanvasRenderingContext2D, image: ImageBitmap, previous: HTMLCanvasElement | undefined, page: VideoPage, ms: number) {
  const { width, height } = ctx.canvas;
  const factor = Math.min(width / image.width, height / image.height);
  const w = image.width * factor, h = image.height * factor;
  const p = page.transitionMs ? Math.min(1, ms / page.transitionMs) : 1;
  const incoming = (x = 0, y = 0) => ctx.drawImage(image, x + (width - w) / 2, y + (height - h) / 2, w, h);
  ctx.save();
  ctx.fillStyle = 'black';
  ctx.fillRect(0, 0, width, height);
  if (p === 1 || !page.transitionMs) incoming();
  else if (page.transition === 'fade' || page.transition === 'cut') {
    const black = page.transition === 'cut';
    if (previous) {
      ctx.globalAlpha = black ? Math.max(0, 1 - 2 * p) : 1;
      ctx.drawImage(previous, 0, 0);
    }
    ctx.globalAlpha = black ? Math.max(0, 2 * p - 1) : p;
    incoming();
  } else {
    const x = page.direction.includes('r') ? -width : page.direction.includes('l') ? width : 0;
    const y = page.direction.includes('d') ? -height : page.direction.includes('u') ? height : 0;
    if (page.transition === 'pull') {
      incoming();
      if (previous) ctx.drawImage(previous, -x * p, -y * p);
    } else {
      const progress = page.transition === 'push' ? p : 0;
      if (previous) ctx.drawImage(previous, -x * progress, -y * progress);
      if (page.transition === 'wipe') {
        ctx.beginPath();
        ctx.rect(x > 0 ? width * (1 - p) : 0, y > 0 ? height * (1 - p) : 0, x ? width * p : width, y ? height * p : height);
        ctx.clip();
        incoming();
      } else incoming(x * (1 - p), y * (1 - p));
    }
  }
  ctx.restore();
}

export async function exportSlideVideo(pages: VideoPage[], aspect: number, signal: AbortSignal, fps: number, cues: AudioCue[]): Promise<Blob> {
  if (!pages.length || typeof VideoEncoder === 'undefined') throw new Error('Local video encoding is unavailable');
  if (![15, 24, 30].includes(fps) || !Number.isFinite(aspect) || aspect <= 0) throw new RangeError('无效的视频尺寸或帧率。');
  const duration = pages.reduce((sum, page) => sum + page.duration, 0);
  if (!Number.isSafeInteger(duration) || duration > 30 * 60 * 1000 || pages.some(p => !Number.isSafeInteger(p.duration) || p.duration * fps < 1000))
    throw new RangeError('每页至少保留一个完整视频帧，整段视频最长 30 分钟。');
  const width = Math.max(2, Math.round(Math.min(1920, 1080 * aspect) / 2) * 2);
  const height = Math.max(2, Math.round(Math.min(1080, 1920 / aspect) / 2) * 2);
  const settings: VideoEncoderConfig = { codec: 'vp8', width, height, bitrate: 3_500_000, framerate: fps,
    hardwareAcceleration: 'prefer-software', latencyMode: 'quality' };
  if (!(await VideoEncoder.isConfigSupported(settings)).supported) throw new Error('Local VP8 video encoding is unavailable');
  signal.throwIfAborted();
  const audio = await narration(cues, duration, signal, pages);
  const canvas = element('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('视频画布不可用。');
  const frames: Packet[] = [];
  let failure: DOMException | undefined;
  const encoder = new VideoEncoder({ output: chunk => frames.push(packet(chunk, 1)), error: error => { failure = error } });
  const abort = () => { if (encoder.state !== 'closed') encoder.close() };
  signal.addEventListener('abort', abort, { once: true });
  let time = 0, index = 0;
  let previous: HTMLCanvasElement | undefined;
  try {
    encoder.configure(settings);
    for (const page of pages) {
      signal.throwIfAborted();
      const scene = await page.open();
      let last: Blob | undefined, image: ImageBitmap | undefined;
      try {
        let first = true;
        // The frame index spans the entire show. Per-page rounding would
        // accumulate drift relative to the independently encoded audio.
        for (; index * 1000 < (time + page.duration) * fps; index++) {
          signal.throwIfAborted();
          if (failure) throw failure;
          const elapsed = pptxVideoTime(index * 1000 / fps - time, page.pauses ?? []);
          const blob = await scene.draw(elapsed);
          if (!image || blob !== last) {
            image?.close();
            image = await createImageBitmap(blob);
            last = blob;
          }
          paint(ctx, image, previous, page, elapsed);
          const timestamp = Math.round(index * 1e6 / fps);
          const frame = new VideoFrame(canvas, { timestamp, duration: Math.min(duration * 1000, Math.round((index + 1) * 1e6 / fps)) - timestamp });
          try { encoder.encode(frame, { keyFrame: first || index % (fps * 2) === 0 }) } finally { frame.close() }
          if (encoder.encodeQueueSize > 8) await encoder.flush();
          first = false;
        }
        previous ??= element('canvas');
        previous.width = width;
        previous.height = height;
        const prior = previous.getContext('2d');
        if (!prior) throw new Error('视频画布不可用。');
        prior.drawImage(canvas, 0, 0);
        time += page.duration;
      } finally { image?.close(); scene.close() }
    }
    await encoder.flush();
    signal.throwIfAborted();
    if (failure) throw failure;
    if (frames.length !== index) throw new Error('One or more frames could not be encoded');
    return writeSlideWebM(frames, audio, width, height, duration, fps);
  } finally { signal.removeEventListener('abort', abort); abort() }
}

function writeSlideWebM(frames: Packet[], audio: Packet[] | undefined, width: number, height: number, duration: number, fps: number) {
  const header = node(0x1a45dfa3, integer(0x4286, 1), integer(0x42f7, 1), integer(0x42f2, 4), integer(0x42f3, 8),
    label(0x4282, 'webm'), integer(0x4287, 4), integer(0x4285, 2));
  const float = (id: number, number: number) => {
    const value = new Uint8Array(8);
    new DataView(value.buffer).setFloat64(0, number);
    return node(id, value);
  };
  const information = node(0x1549a966, integer(0x2ad7b1, 1_000_000), float(0x4489, duration), label(0x4d80, 'mokrew'), label(0x5741, 'mokrew'));
  const video = node(0xae, integer(0xd7, 1), integer(0x73c5, 1), integer(0x83, 1), integer(0x9c, 0),
    label(0x86, 'V_VP8'), integer(0x23e383, Math.round(1e9 / fps)), node(0xe0, integer(0xb0, width), integer(0xba, height)));
  const opus = node(0xae, integer(0xd7, 2), integer(0x73c5, 2), integer(0x83, 2), label(0x86, 'A_OPUS'),
    node(0x63a2, new TextEncoder().encode('OpusHead'), Uint8Array.of(1, 1, 0x38, 1, 0x80, 0xbb, 0, 0, 0, 0, 0)),
    integer(0x56aa, 6500000), integer(0x56bb, 80000000), node(0xe1, float(0xb5, rate), integer(0x9f, 1)));
  const tracks = node(0x1654ae6b, video, ...(audio ? [opus] : []));
  // Opus has a 312-sample pre-skip at 48 kHz. Discard the padded end
  // of the last 20 ms packet to keep the decoded track sample-accurate.
  const extraSamples = (audio?.length ?? 0) * 960 - 312 - duration * 48;
  const packets = [...frames, ...(audio ?? [])].sort((a, b) => a.start - b.start);
  let position = information.length + tracks.length;
  const entries: Bytes[] = [];
  const clusters = packets.map(frame => {
    if (frame.track === 1 && frame.key) entries.push(node(0xbb, integer(0xb3, frame.start), node(0xb7, integer(0xf7, 1), integer(0xf1, position))));
    const tail = frame === audio?.at(-1) && extraSamples > 0;
    const payload = tail
      ? node(0xa0, node(0xa1, Uint8Array.of(0x82, 0, 0, 0), frame.data),
        node(0x75a2, natural(Math.round(extraSamples * 1e9 / rate), 8)))
      : node(0xa3, Uint8Array.of(0x80 | frame.track, 0, 0, frame.key ? 0x80 : 0), frame.data);
    const block = node(0x1f43b675, integer(0xe7, frame.start), payload);
    position += block.length;
    return block;
  });
  const cues = node(0x1c53bb6b, ...entries);
  return new Blob([header, natural(0x18538067), variableLength(position + cues.length), information, tracks, ...clusters, cues],
    { type: 'video/webm' });
}

type Bytes = Uint8Array<ArrayBuffer>;
const label = (id: number, value: string) => node(id, new TextEncoder().encode(value));
const integer = (id: number, value: number) => node(id, natural(value));

function node(id: number, ...children: Bytes[]): Bytes {
  const length = children.reduce((total, data) => total + data.length, 0);
  const code = natural(id), size = variableLength(length);
  const data = new Uint8Array(code.length + size.length + length);
  data.set(code);
  data.set(size, code.length);
  let offset = code.length + size.length;
  for (const child of children) { data.set(child, offset); offset += child.length }
  return data;
}

function natural(value: number, explicitSize = 0): Bytes {
  if (!Number.isSafeInteger(value) || value < 0) throw new RangeError('Invalid WebM integer');
  let remaining = BigInt(value);
  const bytes: number[] = [];
  do { bytes.unshift(Number(remaining & 255n)); remaining >>= 8n } while (remaining);
  while (bytes.length < explicitSize) bytes.unshift(0);
  return Uint8Array.from(bytes);
}

function variableLength(value: number): Bytes {
  let bytes = 1;
  while (value >= 2 ** (7 * bytes) - 1) bytes++;
  return natural(value + 2 ** (7 * bytes), bytes);
}
