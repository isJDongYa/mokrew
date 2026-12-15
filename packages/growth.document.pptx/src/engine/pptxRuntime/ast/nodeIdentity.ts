export const pptxIdentityExtension = '{AD3F1B77-4B8E-4380-A8D3-1A1C91765B30}';
export const pptxIdentityNamespace = 'urn:mokrew:pptx:node-identity:1';
export const PPTX_MAX_SLIDE_ID = 2_147_483_647;
export const PPTX_MAX_SHAPE_ID = 4_294_967_295;

export type PptxRetiredIdentities = Readonly<{
  slides: readonly string[];
  shapes: Readonly<Record<string, readonly string[]>>;
}>;
type Shape = {
  readonly id: string;
  readonly children?: readonly Shape[];
  readonly embeddedObject?: { readonly fallback?: Shape };
};
type Slide = { readonly id: string; readonly elements: readonly Shape[] };
type Snapshot = {
  readonly presentation: { readonly slides: readonly Slide[] };
  readonly retiredIdentities: PptxRetiredIdentities;
};

export function allocatePptxSlideShapeId(snapshot: Pick<Snapshot, 'retiredIdentities'> & {
  readonly authoredShapeIdsBySlide?: Readonly<Record<string, readonly string[]>>;
}, slide: Slide, preferred?: string): string {
  const reserved = new Set(['1', ...(snapshot.authoredShapeIdsBySlide?.[slide.id] ?? []),
    ...(snapshot.retiredIdentities.shapes[slide.id] ?? [])]);
  shapeIds(slide.elements, reserved);
  return allocatePptxNativeId(reserved, 1, PPTX_MAX_SHAPE_ID, preferred);
}

export function pptxNativeId(value: string, minimum: number, maximum: number): number | undefined {
  if (typeof value !== 'string' || !/^\d{1,10}$/u.test(value)) return;
  const number = Number(value);
  if (number >= minimum && number <= maximum) return number;
}

export function allocatePptxNativeId(usedIds: Iterable<string>, minimum: number, maximum: number, preferred?: string): string {
  let largest = minimum - 1;
  const used = new Set<number>();
  for (const id of usedIds) {
    const value = pptxNativeId(id, minimum, maximum);
    if (value === undefined) continue;
    used.add(value);
    largest = Math.max(largest, value);
  }
  if (preferred !== undefined) {
    const value = pptxNativeId(preferred, minimum, maximum);
    if (value === undefined) throw new RangeError(`PPTX node ID is outside the native range: ${preferred}`);
    if (used.has(value)) throw new Error(`PPTX node ID already exists or was retired: ${preferred}`);
    return String(value);
  }
  for (let offset = 0; offset <= used.size; offset += 1) {
    const candidate = minimum + ((largest + 1 - minimum + offset) % (maximum - minimum + 1));
    if (!used.has(candidate)) return String(candidate);
  }
  throw new Error('PPTX native node IDs are exhausted');
}

function shapeIds(elements: readonly Shape[], ids = new Set<string>()): ReadonlySet<string> {
  for (const element of elements) {
    if (pptxNativeId(element.id, 1, PPTX_MAX_SHAPE_ID) !== undefined) ids.add(element.id);
    if (element.children) shapeIds(element.children, ids);
    if (element.embeddedObject?.fallback) shapeIds([element.embeddedObject.fallback], ids);
  }
  return ids;
}

function collectRetired(existing: readonly string[], previous: readonly string[], active: ReadonlySet<string>, former: Iterable<string>) {
  const next = new Set(existing.filter(id => !active.has(id)));
  for (const candidates of [previous, former]) {
    for (const id of candidates) if (!active.has(id)) next.add(id);
  }
  if (existing.length === next.size && existing.every(id => next.has(id))) return existing;
  return Object.freeze([...next].sort((a, b) => Number(a) - Number(b)));
}

/** Persist identities lost between revisions, including nodes discarded from an undo branch. */
export function retainPptxNodeIdentities<T extends Snapshot>(before: Snapshot, after: T): T {
  if (before === after) return after;
  const previous = before.retiredIdentities;
  const current = after.retiredIdentities;
  const oldSlides = new Map(before.presentation.slides.map(slide => [slide.id, slide]));
  const activeSlides = new Set(after.presentation.slides.map(slide => slide.id));
  const slides = collectRetired(current.slides, previous.slides, activeSlides, oldSlides.keys());
  const empty: readonly string[] = Object.freeze([]);
  const shapes: Record<string, readonly string[]> = {};
  let changed = slides !== current.slides;
  for (const slide of after.presentation.slides) {
    const oldSlide = oldSlides.get(slide.id);
    const existing = current.shapes[slide.id] ?? empty;
    const older = previous.shapes[slide.id] ?? empty;
    const retirement = oldSlide?.elements === slide.elements && existing === older
      ? existing : collectRetired(existing, older, shapeIds(slide.elements), oldSlide ? shapeIds(oldSlide.elements) : empty);
    if (retirement.length) shapes[slide.id] = retirement;
    if (retirement !== existing) changed = true;
  }
  if (!changed && Object.keys(shapes).length === Object.keys(current.shapes).length) return after;
  return Object.freeze({ ...after, retiredIdentities: Object.freeze({ slides, shapes: Object.freeze(shapes) }) });
}
