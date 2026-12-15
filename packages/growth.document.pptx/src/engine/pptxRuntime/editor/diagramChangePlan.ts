import { posix as path } from 'node:path';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { allocatePart, relationshipPart } from '../presentation/editorXmlSupport.js';

type Part = { partPath: string; relationships: readonly unknown[] };
type Diagram = {
  id: string;
  diagramMarkup?: Readonly<Record<string,Part>>;
  diagramChangedSlots?: readonly string[];
  children?: readonly Diagram[];
};
type Slide = { id:string; partPath:string; elements: readonly Diagram[] };
type Snapshot = { source:Parameters<typeof pptxSourceGraph>[0]; presentation:{ slides:readonly Slide[] } };

function collect(elements: readonly Diagram[], result: Diagram[] = []) {
  for (const element of elements) {
    if (element.diagramMarkup) result.push(element);
    if (element.children) collect(element.children,result);
  }
  return result;
}

// Reflect the compiler's copy-on-write decision without opening an archive.
// Earlier dirty frames consume names in slide order. A source part retained by
// a second frame must never be advertised as being written to by this edit.
export function diagramEditParts(ast:Snapshot, target:Slide, shape:Diagram): string[] {
  const graph = pptxSourceGraph(ast.source);
  const paths = new Set(ast.source.parts.map(item=>item.partPath));
  const pages = ast.presentation.slides.map(page=>({page,frames:collect(page.elements)}));
  for (const {frames} of pages) for (const frame of frames) {
    for (const part of Object.values(frame.diagramMarkup!)) paths.add(part.partPath);
  }
  for (const {page,frames} of pages) {
    for (const frame of frames) {
      if (!frame.diagramChangedSlots?.length) continue;
      const parts = frame.diagramMarkup!;
      const shared = (slot:string) => {
        const file = parts[slot]?.partPath;
        return !!file && (graph.incoming(file).length>1 || frames.some(other =>
          frame!==other && other.diagramMarkup?.[slot]?.partPath===file));
      };
      const desired = new Set(frame.diagramChangedSlots);
      const copies = new Set<string>();
      if (shared('data') || graph.incoming(parts.drawing!.partPath).length>1) {
        for (const slot of ['data','drawing']) { desired.add(slot); copies.add(slot) }
      }
      for (const slot of desired) if (shared(slot)) copies.add(slot);
      const result = new Set<string>();
      if (copies.size) {
        result.add('[Content_Types].xml');
        result.add(page.partPath);
        result.add(relationshipPart(page.partPath));
      }
      for (const slot of desired) {
        const part=parts[slot]!;
        if (!copies.has(slot)) {
          result.add(part.partPath);
          continue;
        }
        const destination = allocatePart(paths,path.dirname(part.partPath),slot,'.xml');
        paths.add(destination);
        result.add(destination);
        if (part.relationships.length) result.add(relationshipPart(destination));
      }
      if (target.id === page.id && frame.id === shape.id) return [...result];
    }
  }
  return [];
}
