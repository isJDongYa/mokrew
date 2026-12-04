import { element } from './dom.js';

type Frame = { start: number; duration: number; data: Uint8Array<ArrayBuffer> };
type Page = { duration: number; draw: () => Promise<Blob> };

export async function exportSlideVideo(pages: readonly Page[], aspect: number, signal: AbortSignal): Promise<Blob> {
  if (!pages.length || typeof VideoEncoder === 'undefined') throw new Error('Local video encoding is unavailable');
  const width = Math.max(2, Math.round(Math.min(1920, 1080 * aspect) / 2) * 2);
  const height = Math.max(2, Math.round(Math.min(1080, 1920 / aspect) / 2) * 2);
  const settings: VideoEncoderConfig = { codec: 'vp8', width, height, bitrate: 3_500_000, framerate: 30,
    hardwareAcceleration: 'prefer-software', latencyMode: 'quality' };
  if (!(await VideoEncoder.isConfigSupported(settings)).supported) throw new Error('Local VP8 video encoding is unavailable');
  const canvas = element('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d')!;
  const frames: Frame[] = [];
  const durationByStart = new Map<number, number>();
  let errors: DOMException | undefined;
  const encoder = new VideoEncoder({
    output(chunk) {
      const data = new Uint8Array(chunk.byteLength);
      chunk.copyTo(data);
      frames.push({ start: chunk.timestamp / 1000, duration: durationByStart.get(chunk.timestamp)!, data });
    },
    error(error) { errors = error },
  });
  const abort = () => { if (encoder.state !== 'closed') encoder.close() };
  signal.addEventListener('abort', abort, { once: true });
  let duration = 0;
  try {
    signal.throwIfAborted();
    encoder.configure(settings);
    for (const page of pages) {
      signal.throwIfAborted();
      const image = await createImageBitmap(await page.draw());
      try {
        signal.throwIfAborted();
        if (errors) throw errors;
        const resize = Math.min(width / image.width, height / image.height);
        const imageWidth = image.width * resize, imageHeight = image.height * resize;
        context.fillStyle = 'black';
        context.fillRect(0, 0, width, height);
        context.drawImage(image, (width - imageWidth) / 2, (height - imageHeight) / 2, imageWidth, imageHeight);
        const timestamp = duration * 1000;
        durationByStart.set(timestamp, page.duration);
        const frame = new VideoFrame(canvas, { timestamp, duration: page.duration * 1000 });
        try { encoder.encode(frame, { keyFrame: true }) } finally { frame.close() }
        if (encoder.encodeQueueSize > 8) await encoder.flush();
        duration += page.duration;
      } finally { image.close() }
    }
    await encoder.flush();
    if (errors) throw errors;
    if (frames.length !== pages.length) throw new Error('One or more slides could not be encoded');
    return writeSlideWebM(frames.sort((left, right) => left.start - right.start), width, height, duration);
  } finally {
    signal.removeEventListener('abort', abort);
    abort();
  }
}

// Each slide is an independently seekable keyframe with a native millisecond duration.
function writeSlideWebM(frames: Frame[], width: number, height: number, duration: number): Blob {
  const header = node(0x1a45dfa3, integer(0x4286, 1), integer(0x42f7, 1), integer(0x42f2, 4), integer(0x42f3, 8),
    label(0x4282, 'webm'), integer(0x4287, 4), integer(0x4285, 2));
  const value = new Uint8Array(8);
  new DataView(value.buffer).setFloat64(0, duration);
  const information = node(0x1549a966, integer(0x2ad7b1, 1_000_000), node(0x4489, value), label(0x4d80, 'mokrew'), label(0x5741, 'mokrew'));
  const tracks = node(0x1654ae6b, node(0xae, integer(0xd7, 1), integer(0x73c5, 1), integer(0x83, 1),
    integer(0x9c, 0), label(0x86, 'V_VP8'), node(0xe0, integer(0xb0, width), integer(0xba, height))));
  const clusters = frames.map(frame => node(0x1f43b675, integer(0xe7, frame.start), node(0xa0,
    node(0xa1, Uint8Array.of(0x81, 0, 0, 0), frame.data), integer(0x9b, frame.duration))));
  let clusterPosition = information.length + tracks.length;
  const cues = node(0x1c53bb6b, ...frames.map((frame, index) => {
    const cue = node(0xbb, integer(0xb3, frame.start), node(0xb7, integer(0xf7, 1), integer(0xf1, clusterPosition)));
    clusterPosition += clusters[index]!.length;
    return cue;
  }));
  return new Blob([header, natural(0x18538067), variableLength(clusterPosition + cues.length), information, tracks, ...clusters, cues],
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
