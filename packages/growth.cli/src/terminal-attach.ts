import { once } from 'node:events';
import { StringDecoder } from 'node:string_decoder';
import { connectLocal, dataDirectory } from '@mokrew/tree/transport';

interface Frame { handle: string; data: string; offset: number; active: boolean; title?: string; }

export async function attachTerminal(ticket: string): Promise<void> {
  const input = process.stdin;
  const output = process.stdout;
  if (!ticket || !input.isTTY || !output.isTTY) throw new Error('请在交互式终端使用接入凭证');
  const connected = await connectLocal(dataDirectory(), 'cli');
  if (!connected) throw new Error('本机运行端未启动');
  const client = connected;
  const signal = new AbortController();
  const close = () => signal.abort();
  const wasRaw = input.isRaw;
  const wasPaused = input.isPaused();
  let offset = 0;
  let handle: string | undefined;
  let failure: unknown;
  let serial = Promise.resolve();
  let reading = false;
  let dirty = false;
  let raw = false;
  const decoder = new StringDecoder('utf8');
  function send(action: string, args: Record<string, unknown>): void {
    if (!handle || signal.signal.aborted) return;
    serial = serial.then(() => client.call('terminal.external.' + action, { handle, ...args }, signal.signal)).then(() => {}, failed);
  }
  function failed(error: unknown): void {
    if (!signal.signal.aborted) { failure = error; close() }
  }
  const resized = () => send('resize', { cols: output.columns || 80, rows: output.rows || 24 });
  const typed = (value: Buffer) => {
    if (value.length === 1 && value[0] === 29) close();
    else {
      const data = decoder.write(value);
      if (data) send('write', { input: data });
    }
  };
  const display = async (frame: Frame) => {
    if (frame.offset > offset && offset > 0) output.write('\x1bc');
    const text = frame.data.slice(Math.max(0, offset - frame.offset));
    offset = frame.offset + frame.data.length;
    if (text && !output.write(text)) await once(output, 'drain', { signal: signal.signal });
    if (!frame.active) close();
  };
  const update = () => {
    dirty = true;
    if (reading || signal.signal.aborted) return;
    reading = true;
    void (async () => {
      while (dirty && !signal.signal.aborted) {
        dirty = false;
        await display(await client.call<Frame>('terminal.external.read', { handle }, signal.signal));
      }
    })().catch(failed).finally(() => { reading = false; if (dirty && !signal.signal.aborted) update() });
  };
  try {
    const starting = await client.call<Frame>('terminal.external.attach', { ticket });
    handle = starting.handle;
    output.write('\x1b]0;' + (starting.title ?? 'Mokrew').replace(/[\x00-\x1f]/gu, '') + '\x07');
    input.setRawMode(true);
    raw = true;
    input.on('data', typed);
    input.on('end', close);
    input.on('error', failed);
    output.on('resize', resized);
    process.on('SIGTERM', close);
    process.on('SIGHUP', close);
    input.resume();
    await display(starting);
    resized();
    update();
    await client.subscribe(update, signal.signal).catch(failed);
    if (failure) throw failure;
  } finally {
    close();
    input.off('data', typed);
    input.off('end', close);
    input.off('error', failed);
    output.off('resize', resized);
    process.off('SIGTERM', close);
    process.off('SIGHUP', close);
    if (raw) input.setRawMode(wasRaw);
    if (wasPaused) input.pause();
    if (handle) await client.call('terminal.external.detach', { handle }, AbortSignal.timeout(1200)).catch(() => {});
    await client.close();
    output.write('\x1b[?1049l\x1b[?25h\x1b[0m');
  }
}
