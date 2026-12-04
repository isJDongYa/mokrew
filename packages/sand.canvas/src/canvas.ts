export const canvas = Object.freeze({
  context: () => import('@napi-rs/canvas'),
});
export type CanvasEnvironment = typeof canvas;
