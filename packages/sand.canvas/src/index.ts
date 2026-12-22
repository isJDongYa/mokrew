import type { SandContext } from '@mokrew/soil';
import type { CanvasEnvironment } from './canvas.js';

export function open({ shared }: SandContext): CanvasEnvironment {
  return Object.freeze({ context: shared(() => import('@napi-rs/canvas')) });
}
