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
import { itemAt, finite, isList, isObject } from '@mokrew/contracts/field-values';
import { delimiter } from 'node:path';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';

type Pipe = Pick<ProcessEnvironment, 'openPipe'>;
interface Stream {
  codec_type: string; codec_name: string; sample_rate?: string; channels?: number; channel_layout?: string;
  width?: number; height?: number; time_base: string; start_time?: string; duration?: string;
  avg_frame_rate?: string; r_frame_rate?: string; nb_frames?: string; disposition?: { attached_pic?: number };
}
interface Probe { streams: Stream[]; format: { duration?: string; format_name: string; start_time?: string } }
function isStream(value:unknown):value is Stream {
  if(!isObject(value)||typeof value.codec_type!=='string'||typeof value.codec_name!=='string'
      ||typeof value.time_base!=='string')return false;
  for(const key of ['sample_rate','channel_layout','start_time','duration','avg_frame_rate','r_frame_rate','nb_frames'])
    if(value[key]!==undefined&&typeof value[key]!=='string')return false;
  for(const key of ['channels','width','height'])if(value[key]!==undefined&&!finite(value[key]))return false;
  const {disposition}=value;
  return disposition===undefined || isObject(disposition)
    && (disposition.attached_pic===undefined || finite(disposition.attached_pic));
}

function isFormat(value:unknown):value is Probe['format'] {
  return isObject(value) && typeof value.format_name==='string'
    && (value.duration===undefined || typeof value.duration==='string')
    && (value.start_time===undefined || typeof value.start_time==='string');
}

export interface Frame { pts: number; duration: number }
const formats = 'mov,mp4,m4a,3gp,3g2,mj2,matroska,webm,wav,mp3,flac,ogg,aac,aiff,avi,mpeg,mpegts,asf,flv,caf,ac3,opus,wavpack,png_pipe,jpeg_pipe,webp_pipe,gif';
const limit = 64 * 1024 * 1024;

export class MediaDecoder {
  constructor(private processes: Pipe, private directory: string, private path: string, private signal: AbortSignal) {}

  private async run(command: 'ffmpeg' | 'ffprobe', args: string[], maxBytes: number, consume?: (chunk: Buffer) => void) {
    const { signal } = this;
    signal.throwIfAborted();
    const executable = process.env['MOKREW_' + command.toUpperCase()] || command;
    const fallbacks = process.platform === 'win32' ? [] : ['/opt/homebrew/bin', '/usr/local/bin'];
    const env = { SystemRoot: process.env.SystemRoot, PATH: [process.env.PATH, ...fallbacks].filter(Boolean).join(delimiter) };
    const { child, close } = this.processes.openPipe(executable, ['-v', 'error', '-protocol_whitelist', 'file,pipe',
      '-format_whitelist', formats, ...args], this.directory, env);
    const chunks: Buffer[] = [];
    let size = 0, errors = '', stopped = '';
    function stop(message: string) { if (!stopped) { stopped = message; void close().catch(() => {}) } }
    const abort = () => stop('已取消媒体读取');
    const timer = setTimeout(() => stop('媒体解码超时，请缩小范围或检查源文件'), 120000);
    signal.addEventListener('abort', abort, { once: true });
    try {
      await new Promise<void>((resolve, reject) => {
        child.once('error', error => reject(new Error(`无法运行 ${command}，请在运行端安装 FFmpeg 和 ffprobe 或配置 MOKREW_${command.toUpperCase()}（${error.message}）`)));
        child.once('close', code => {
          if (stopped || code !== 0) reject(new Error(stopped || errors.trim() || '无法解码所选媒体'));
          else resolve();
        });
        child.stderr.on('data', (chunk: Buffer) => { if (errors.length < 1024) errors += chunk.toString() });
        child.stdout.on('data', (chunk: Buffer) => {
          size += chunk.length;
          if (size > maxBytes) stop('所选媒体解码后超过上限，请按更短的时间段或更少的帧分批读取');
          else if (!consume) chunks.push(chunk);
          else if (!stopped) {
            try { consume(chunk) } catch (error) { stop(error instanceof Error ? error.message : '媒体解码失败') }
          }
        });
        child.stdin.end();
      });
      return Buffer.concat(chunks);
    } finally {
      clearTimeout(timer);
      signal.removeEventListener('abort', abort);
    }
  }

  async probe(): Promise<Probe> {
    const raw = await this.run('ffprobe', ['-show_streams', '-show_format', '-of', 'json', '-i', this.path], 2 ** 20);
    const info:unknown=JSON.parse(raw.toString());
    if(!isObject(info)||!isFormat(info.format)||!isList(info.streams)||!info.streams.every(isStream))
      throw new Error('无法读取媒体格式或流信息');
    return {format:info.format,streams:info.streams};
  }
  async index(track: number): Promise<Frame[]> {
    // best_effort_timestamp follows presentation order, including reordered frames.
    const raw = await this.run('ffprobe', ['-select_streams', 'v:' + track, '-show_frames',
      '-show_entries', 'frame=best_effort_timestamp_time,duration_time,pkt_duration_time', '-of', 'compact=p=0', '-i', this.path], limit);
    const frames: Frame[] = [];
    for (const line of raw.toString().split('\n')) {
      const time = line.match(/best_effort_timestamp_time=([^|]+)/u);
      if (!time) continue;
      const pts = Number(time[1]);
      if (!Number.isFinite(pts) || (frames.length && pts < itemAt(frames, frames.length - 1).pts)) throw new Error('缺少可靠的帧显示时间戳');
      frames.push({ pts, duration: Number(line.match(/duration_time=([^|]+)/u)?.[1]) || 0 });
    }
    if (!frames.length) throw new Error('未找到可解码的视频帧');
    return frames;
  }
  decode(args: string[], maxBytes = limit, consume?: (chunk: Buffer) => void) {
    return this.run('ffmpeg', ['-nostdin', '-xerror', '-i', this.path, '-map_metadata', '-1', '-map_chapters', '-1', ...args, 'pipe:1'],
      maxBytes, consume);
  }
  async records(args: string[], stride: number, consume: (data: Buffer, offset: number) => void) {
    let left: Buffer = Buffer.alloc(0), offset = 0;
    await this.decode(args, Number.MAX_SAFE_INTEGER, chunk => {
      const bytes = left.length ? Buffer.concat([left, chunk]) : chunk;
      const count = Math.floor(bytes.length / stride);
      if (count) consume(bytes.subarray(0, count * stride), offset);
      offset += count;
      left = bytes.subarray(count * stride);
    });
    if (left.length || !offset) throw new Error('所选范围为空或媒体解码不完整');
    return offset;
  }
}

export function frameEnd(frames: Frame[], index: number) {
  const frame = itemAt(frames, index);
  return frames[index + 1]?.pts ?? (frame.pts + frame.duration);
}

export function splitPng(bytes: Buffer): Buffer[] {
  const images: Buffer[] = [];
  let offset = 0;
  while (offset < bytes.length) {
    const start = offset;
    offset += 8;
    for (;;) {
      if (offset + 12 > bytes.length) throw new Error('帧图像不完整');
      const end = bytes.toString('ascii', offset + 4, offset + 8) === 'IEND';
      offset += 12 + bytes.readUInt32BE(offset);
      if (offset > bytes.length) throw new Error('帧图像不完整');
      if (end) break;
    }
    images.push(bytes.subarray(start, offset));
  }
  return images;
}
