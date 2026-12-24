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
import { evictOldest, itemAt, isList } from '@mokrew/contracts/field-values';
import { basename } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { fileKind } from '@mokrew/contracts/file-format';
import { pcmWave } from '@mokrew/contracts/mime';
import { string, type ToolResult } from '@mokrew/contracts/schema';
import { tool } from '@mokrew/contracts/tool';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { audioAnalysis, frameAnalysis } from './media-analysis.js';
import { frameEnd, MediaDecoder, splitPng, type Frame } from './media-decoder.js';

type Args = Record<string, unknown>;
const text = { type: 'string' }, index = { type: 'integer', minimum: 0 }, list = { type: 'array', items: index };
const source = { path: text, resource: text, track: index };
const time = { type: ['number', 'string'] };
const range = { ...source, start: time, end: time, duration: time, every: time };
const units: Record<string, number> = { ms: .001, s: 1, min: 60, h: 3600 };
const usage = '指定 path 或 resource。轨道按同类从 0 编号。区间 [start,end) 或 start+duration，默认秒，也可用 HH:MM:SS.sss。';
function integer(value: unknown, min = 0, max = Number.MAX_SAFE_INTEGER) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < min || value > max) throw new Error('索引、数量或范围无效');
  return value;
}
function positions(input: unknown, max: number) {
  if (!isList(input) || !input.length || input.length > max) throw new Error(`请选择 1 至 ${max} 个位置`);
  return [...new Set(input.map(i => integer(i)))].sort((a, b) => a - b);
}
function bounds(args: Args, precise: string) {
  const unit = String(args.unit ?? 's');
  const convert = (value: unknown) => {
    if (unit === precise) return integer(value);
    if (typeof value === 'string' && /^\d+:[0-5]\d:[0-5]\d(?:\.\d+)?$/u.test(value)) {
      return value.split(':').reduce((s, v) => s * 60 + Number(v), 0);
    }
    const factor = units[unit];
    if (typeof value !== 'number' || value < 0 || !factor || !Number.isFinite(value * factor)) throw new Error('媒体时间或单位无效');
    return value * factor;
  };
  if (args.duration !== undefined && args.end !== undefined) throw new Error('end 和 duration 只能选择一项');
  const start = convert(args.start ?? 0);
  const end = args.end !== undefined ? convert(args.end) : args.duration !== undefined ? start + convert(args.duration) : undefined;
  const every = args.every === undefined ? undefined : convert(args.every);
  if ((end !== undefined && end <= start) || every === 0) throw new Error('读取范围或间隔为空');
  return { start, end, every, exact: unit === precise };
}
function selected(args: Args, kind: 'frame' | 'sample', max: number) {
  const many = args[kind + 's'], single = args[kind];
  if (many === undefined && single === undefined) return;
  if ((many !== undefined && single !== undefined) || ['start', 'end', 'duration', 'every', 'at'].some(key => args[key] !== undefined)) {
    throw new Error('离散索引与区间参数不能同时使用');
  }
  return positions(many ?? [single], max);
}
function result(text: string, value: Record<string, unknown>, resources?: string[]): ToolResult {
  return { ok: true, text, value, ...(resources !== undefined && { resources }) };
}
function atTime(frames: Frame[], time: number) {
  let lo = 0, hi = frames.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (itemAt(frames, mid).pts <= time + 1e-9) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}
const ceilSample = (seconds: number, rate: number) => integer(Math.ceil(seconds * rate - 1e-7));

export function installMediaTools(tools: Pick<ToolKit, 'register' | 'scope' | 'plan' | 'path'>, files: Pick<FileEnvironment, 'statSync' | 'readFileSync'>,
  resources: Pick<Resources, 'get' | 'describe' | 'create'>, processes: Pick<ProcessEnvironment, 'openPipe'>, directory: string) {
  const cache = new Map<string, Frame[]>();
  const register = (name: string, description: string, properties: Args) => {
    tools.register(tool(name, description, properties, [], (args, context) => {
      const scope = tools.scope(context);
      if ((args.path === undefined) === (args.resource === undefined)) throw new Error('请指定 path 或 resource 之一');
      const asset = args.resource === undefined ? undefined : resources.get(string(args.resource, '资源 ID'), scope);
      const path = asset ? resources.describe(asset.id).path : tools.path(context, args.path, { mode: 'read' });
      const track = integer(args.track ?? 0);
      return tools.plan(context, true, async () => {
        const stat = files.statSync(path);
        if (!stat.isFile()) throw new Error('请选择本地媒体文件');
        const decoder = new MediaDecoder(processes, directory, path, context.signal);
        if (name === 'image_view') {
          const width = args.width === undefined ? undefined : integer(args.width, 1, 8192);
          if (asset && !asset.mime.startsWith('image/')) throw new Error('请选择图片资源');
          if (asset && !width) return result(asset.name, { mime: asset.mime }, [asset.id]);
          if (!width && stat.size > 64 * 1024 * 1024) throw new Error('原图过大，请通过 width 选择预览宽度');
          if (width && !asset) {
            const kind = fileKind(path, Buffer.alloc(0));
            if (kind.kind !== 'image') throw new Error('请指定图片文件');
          }
          const bytes = width ? await decoder.decode(['-map', '0:v:0', '-frames:v', '1', '-vf', 'scale=' + width + ':-1',
            '-c:v', 'png', '-f', 'image2pipe']) : files.readFileSync(path);
          const kind = fileKind(width ? '' : path, bytes.subarray(0, 8192));
          if (kind.kind !== 'image' || !bytes.length) throw new Error('请选择图片文件');
          const label = asset?.name ?? basename(path);
          const preview = resources.create(width ? label + '.png' : label, bytes, scope, kind.mime, undefined, { mediaOrigin: 'observation' });
          return { ok: true, text: asset?.name ?? path, value: { path: asset ? undefined : path, mime: kind.mime, width }, resources: [preview.id],
            ...(!asset && { views: [{ type: 'file', resource: path, name: label }] }) };
        }
        const { streams, format } = await decoder.probe();
        const videos = streams.filter(s => s.codec_type === 'video');
        const audio = streams.filter(s => s.codec_type === 'audio');
        const filename = asset?.name ?? basename(path);
        const save = (suffix: string, bytes: Buffer, mime: string, duration?: number) => {
          context.signal.throwIfAborted();
          return resources.create(filename + suffix, bytes, scope, mime, undefined, { mediaOrigin: 'observation', ...(duration !== undefined && { duration }) }).id;
        };
        const indexFrames = async (videoTrack = track) => {
          const video = videos[videoTrack];
          if (!video || video.disposition?.attached_pic) throw new Error('未找到所选视频轨道');
          const key = JSON.stringify([path, stat.size, stat.mtimeMs, stat.ctimeMs, videoTrack]);
          let frames = cache.get(key);
          if (!frames) {
            frames = await decoder.index(videoTrack);
            if (cache.size >= 4) evictOldest(cache);
            if (frames.length <= 200000) cache.set(key, frames);
          }
          return frames;
        };
        if (name === 'media_inspect') {
          const frames = args.index === true ? await indexFrames() : undefined;
          const times = frames?.slice(1).map((f, i) => f.pts - itemAt(frames, i).pts);
          const variable = times?.some(t => Math.abs(t - itemAt(times, 0)) > .000002);
          return result(filename, { format: format.format_name, bytes: stat.size, duration: Number(format.duration) || undefined,
            startTime: Number(format.start_time ?? 0), tracks: streams.map(s => ({
              type: s.codec_type, track: (s.codec_type === 'audio' ? audio : videos).indexOf(s), codec: s.codec_name,
              startTime: Number(s.start_time ?? 0), duration: Number(s.duration) || undefined, timeBase: s.time_base,
              channels: s.channels, layout: s.channel_layout, sampleRate: Number(s.sample_rate) || undefined,
              width: s.width, height: s.height, averageRate: s.avg_frame_rate, declaredFrames: Number(s.nb_frames) || undefined,
              cover: !!s.disposition?.attached_pic,
            })), index: frames && { track, count: frames.length, variable, firstPts: itemAt(frames, 0).pts, lastPts: itemAt(frames, frames.length - 1).pts } });
        }
        if (name === 'audio_listen') {
          const stream = audio[track];
          const rate = Number(stream?.sample_rate), channels = Number(stream?.channels);
          if (!stream || !rate || !channels) throw new Error('未找到可解码的音轨');
          const channel = args.channel === undefined ? undefined : integer(args.channel, 0, channels - 1);
          const count = channel === undefined ? channels : 1;
          const chosen = selected(args, 'sample', 512);
          const mode = args.mode ?? (chosen ? 'samples' : 'native');
          if (!['samples', 'native', 'waveform', 'analysis', 'spectrum'].includes(String(mode)) ||
            (chosen && mode !== 'samples')) throw new Error('单个或离散采样请使用 samples 模式');
          const b = bounds(args, 'sample');
          const sample = (n: number) => b.exact ? integer(n) : ceilSample(n, rate);
          let start = chosen?.[0] ?? sample(b.start);
          let end = chosen ? itemAt(chosen, chosen.length - 1) + 1 : b.end === undefined ? undefined : sample(b.end);
          if (args.videoFrame !== undefined) {
            if (chosen || args.start !== undefined || b.end !== undefined || b.every) throw new Error('对应视频帧与其他采样区间不能同时指定');
            const frames = await indexFrames(integer(args.videoTrack ?? 0));
            const frame = integer(args.videoFrame, 0, frames.length - 1);
            const offset = Number(stream.start_time ?? 0);
            start = ceilSample(Math.max(0, itemAt(frames, frame).pts - offset), rate);
            end = ceilSample(Math.max(0, frameEnd(frames, frame) - offset), rate);
            if (end <= start) throw new Error('该显示帧没有对应的音轨采样');
          }
          const native = mode === 'native';
          if (b.every && mode === 'samples') throw new Error('离散采样请使用 samples 列表');
          if (args.segment !== undefined && (!native || !b.every)) throw new Error('segment 需要在 native 模式同时指定 every');
          const window = b.every ? integer(sample(b.every), 1) : args.window === undefined ? undefined : integer(args.window, 1);
          const trim = `atrim=start_sample=${start}` + (end === undefined ? '' : ':end_sample=' + end);
          const filter = trim + (channel === undefined ? '' : ',pan=mono|c0=c' + channel);
          const decode = ['-map', '0:a:' + track, '-af', filter, '-f', native ? 's16le' : 'f64le'];
          if (native && b.every && window) {
            if (args.segment === undefined) throw new Error('间隔试听请指定每段的长度 segment');
            const segment = integer(sample(bounds({ unit: args.unit, start: args.segment }, 'sample').start), 1, window);
            const stride = count * 2;
            const parts: Buffer[][] = [];
            let size = 0;
            const length = await decoder.records(decode, stride, (chunk, offset) => {
              const limit = offset + chunk.length / stride;
              for (let i = Math.floor(offset / window); i * window < limit; i++) {
                if (i >= 16) throw new Error('一次最多返回 16 段音频，请分段读取');
                const a = Math.max(offset, i * window);
                const z = Math.min(limit, i * window + segment);
                if (a >= z) continue;
                size += (z - a) * stride;
                if (size > 64 * 1024 * 1024) throw new Error('片段合计过大，请缩短区间');
                (parts[i] ??= []).push(Buffer.from(chunk.subarray((a - offset) * stride, (z - offset) * stride)));
              }
            });
            if (end !== undefined && start + length !== end) throw new Error('音频范围超出所选音轨');
            const segments = parts.map((part, i) => {
              const bytes = Buffer.concat(part), first = start + i * window, samples = bytes.length / stride;
              return { start: first, end: first + samples, sourceStart: Number(stream.start_time ?? 0) + first / rate,
                resource: save(`-${first}.wav`, pcmWave(bytes, rate, count), 'audio/wav', samples / rate) };
            });
            return result(filename + ' · ' + parts.length + ' 段试听', { track, rate, channel, segments }, segments.map(s => s.resource));
          }
          const analysis = native ? undefined : await audioAnalysis(decoder, decode, count, start, rate, String(mode), window, chosen);
          const decoded = analysis ?? { raw: await decoder.decode(decode) };
          const length = 'raw' in decoded ? decoded.raw.length / (count * 2) : decoded.length;
          if (!length || !Number.isInteger(length) || (end !== undefined && start + length !== end)) {
            throw new Error(`音频范围越界，可读区间 [${start},${start + length})`);
          }
          const duration = length / rate;
          const meta = { mode, track, channel, channels: count, rate, start, end: start + length, duration,
            sourceStart: Number(stream.start_time ?? 0) + start / rate, sourceEnd: Number(stream.start_time ?? 0) + (start + length) / rate,
            videoFrame: args.videoFrame };
          const label = `${filename} · 音轨 ${track} · [${start},${start + length}) @ ${rate} Hz`;
          if ('raw' in decoded) return result(label, meta, [save('.wav', pcmWave(decoded.raw, rate, count), 'audio/wav', duration)]);
          return result(label, { ...meta, data: decoded.rows });
        }
        const frames = await indexFrames();
        const origin = itemAt(frames, 0).pts;
        const last = frameEnd(frames, frames.length - 1);
        const b = bounds(args, 'frame');
        const chosen = selected(args, 'frame', 32);
        const mode = args.mode ?? (chosen || args.at !== undefined || b.every ? 'frames' : 'native');
        if (args.at !== undefined && (args.start !== undefined || b.end !== undefined || b.every || b.exact)) throw new Error('at 仅用于按时间读取单帧');
        const firstTime = args.at !== undefined ? bounds({ ...args, start: args.at }, 'frame').start : b.start;
        const from = chosen?.[0] ?? (b.exact ? integer(b.start) : atTime(frames, origin + firstTime));
        const end = chosen ? itemAt(chosen, chosen.length - 1) + 1 : args.at !== undefined ? from + 1 : b.end === undefined ? frames.length
          : b.exact ? integer(b.end) : atTime(frames, origin + b.end - 1e-8) + 1;
        if (from < 0 || from >= end || end > frames.length || (!b.exact && (origin + firstTime >= last && last > itemAt(frames, frames.length - 1).pts ||
          (b.end !== undefined && origin + b.end > last + .000001)))) throw new Error(`视频范围越界，共 ${frames.length} 帧`);
        const startTime = !b.exact && args.start !== undefined ? origin + b.start : itemAt(frames, from).pts;
        const endTime = !b.exact && b.end !== undefined ? origin + b.end : frameEnd(frames, end - 1);
        const meta = { mode, track, start: from, end, sourceStart: startTime, sourceEnd: endTime };
        const label = `${filename} · 视频轨 ${track} · [${from},${end})`;
        const map = ['-map', '0:v:' + track];
        const trim = `trim=start_frame=${from}:end_frame=${end}`;
        const width = args.width === undefined ? undefined : integer(args.width, 2, 8192);
        const scale = width ? `,scale=${width}:-2` : '';
        if (mode === 'frames') {
          const indices = chosen ?? [];
          if (!chosen) {
            if (b.every && !b.exact) {
              for (let t = startTime, n = 0; t < endTime; t = startTime + (++n) * b.every) {
                if (n >= 100000 || indices.length > 32) throw new Error('抽帧间隔过小，请分段读取');
                const i = atTime(frames, t);
                if (indices.at(-1) !== i) indices.push(i);
              }
            } else for (let i = from; i < end && indices.length <= 32; i += b.every ?? 1) indices.push(i);
          }
          if (!indices.length || indices.length > 32) throw new Error('请分批读取，每次最多 32 帧');
          const select = indices.map(i => `eq(n\\,${i})`).join('+');
          const raw = await decoder.decode([...map, '-vf', `select=${select}${scale}`, '-frames:v', String(indices.length),
            '-fps_mode', 'passthrough', '-c:v', 'png', '-f', 'image2pipe']);
          const images = splitPng(raw);
          if (images.length !== indices.length) throw new Error('解码帧数与索引不一致');
          const observed = indices.map((frame, i) => ({ frame, ordinal: frame + 1, pts: itemAt(frames, frame).pts,
            seconds: itemAt(frames, frame).pts - origin, endPts: frameEnd(frames, frame), resource: save(`-${frame + 1}.png`, itemAt(images, i), 'image/png') }));
          return result(label, { ...meta, frames: observed }, observed.map(f => f.resource));
        }
        if (chosen || b.every || args.at !== undefined) throw new Error('单帧、离散或间隔取帧请使用 frames 模式');
        if (mode === 'analysis') {
          const analysis = await frameAnalysis(decoder, [...map, '-vf', trim + ',scale=64:36,format=gray',
            '-fps_mode', 'passthrough', '-f', 'rawvideo'], from, end, i => itemAt(frames, i).pts);
          return { ...result(label, { ...meta, ...analysis }), summary: { ...meta, scanned: analysis.scanned, largestChanges: analysis.largestChanges } };
        }
        if (mode !== 'native' || endTime <= startTime) throw new Error('视频模式无效或显示时长未知');
        const duration = endTime - startTime;
        // Fragmented MP4 otherwise repeats the previous frame duration on the final VFR packet.
        const lastMicros = Math.max(1, Math.round((endTime - Math.max(startTime, itemAt(frames, end - 1).pts)) * 1e6));
        const firstMicros = Math.round((startTime - itemAt(frames, from).pts) * 1e6);
        const filters = [...map, '-vf', trim + ',settb=AVTB,setpts=max(0\\,PTS-STARTPTS-' + firstMicros + ')' +
          scale + ',pad=ceil(iw/2)*2:ceil(ih/2)*2', '-fps_mode', 'passthrough', '-c:v', 'libx264', '-preset', 'veryfast',
          '-bf', '0', '-enc_time_base', '1:1000000', '-video_track_timescale', '1000000', '-pix_fmt', 'yuv420p',
          '-bsf:v', `setts=duration=if(eq(N\\,${end - from - 1})\\,${lastMicros}\\,DURATION)`];
        const includeAudio = args.includeAudio === true;
        if (includeAudio) {
          const a = integer(args.audioTrack ?? 0);
          const stream = audio[a], rate = Number(stream?.sample_rate);
          if (!stream || !rate) throw new Error('未找到所选音轨，可关闭 includeAudio');
          const offset = Number(stream.start_time ?? 0);
          const first = ceilSample(Math.max(0, startTime - offset), rate);
          const until = ceilSample(Math.max(0, endTime - offset), rate);
          if (until <= first || (stream.duration && first / rate >= Number(stream.duration))) throw new Error('所选区间没有对应音频');
          filters.push('-map', '0:a:' + a, '-af', `atrim=start_sample=${first}:end_sample=${until},asetpts=PTS-STARTPTS+${Math.max(0, offset - startTime)}/TB`, '-c:a', 'aac');
        }
        const bytes = await decoder.decode([...filters, '-t', String(duration), '-movflags', 'frag_keyframe+delay_moov+default_base_moof', '-f', 'mp4']);
        return result(label, { ...meta, duration, includeAudio, audioTrack: includeAudio ? args.audioTrack ?? 0 : undefined },
          [save('.mp4', bytes, 'video/mp4', duration)]);
      });
    }, true));
  };
  register('image_view', '查看本地图片 path 或会话图片资源 ID resource。默认原图，width 指定预览宽度。', { path: text, resource: text, width: index });
  register('media_inspect', '探测 path 或 resource 的媒体信息，不发送媒体。index=true 建立指定视频轨的显示帧索引。', { ...source, index: { type: 'boolean' } });
  register('audio_listen', usage + '音轨起点为 0。videoFrame 取指定视频帧对应的声音。native 试听，sample/samples 精确读取 PCM，channel 从 0 编号。间隔试听用 every 和 segment，分析窗口用 window 采样数或 every 时间。',
    { ...range, unit: { type: 'string', enum: [...Object.keys(units), 'sample'] }, sample: index, samples: list, channel: index, window: index, segment: time, videoFrame: index, videoTrack: index,
      mode: { type: 'string', enum: ['native', 'samples', 'analysis', 'waveform', 'spectrum'] } });
  register('video_watch', usage + '以首个显示帧为 0。native 看视频，includeAudio 附带音轨。frame/frames 按显示序号从 0 取帧，at 按时间取帧，every 间隔抽帧。analysis 逐帧查亮度和帧差。',
    { ...range, unit: { type: 'string', enum: [...Object.keys(units), 'frame'] }, frame: index, frames: list, at: time, width: index,
      includeAudio: { type: 'boolean' }, audioTrack: index, mode: { type: 'string', enum: ['native', 'frames', 'analysis'] } });
}
