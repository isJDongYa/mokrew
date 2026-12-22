export interface CanvasEnvironment {
  context(signal?: AbortSignal): Promise<typeof import('@napi-rs/canvas')>;
}
