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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { Geometry3D, Primitive3D, Vector3 } from './pdfModelGeometry.js';
import { samplePdfModelTimeline } from './pdfModelTimeline.js';
import type { PdfModelAnimation } from './pdfModelTimeline.js';
import type { ModelRenderMode } from './pdfModelViewDetails.js';

// ECMA-363, §§9.2, 9.4.1–4, 9.5.1–4 and 9.6.1. This reader supports
// the no-compression profile with complete static base meshes.
const blocks = {
  header: 0x00443355, chain: 0xffffff14, priority: 0xffffff15,
  group: 0xffffff21, model: 0xffffff22, view: 0xffffff24, viewResource: 0xffffff52,
  mesh: 0xffffff31, base: 0xffffff3b,
  animation: 0xffffff43, motion: 0xffffff56,
};
const utf8 = new TextDecoder('utf-8', { fatal: true });
const faceLimit = 70_000;
const vertexLimit = 90_000;
const blockLimit = 8_192;
const aligned = (length: number) => Math.ceil(length / 4) * 4;
function requireU3d(condition: unknown, message: string): asserts condition {
  if (!condition) throw new Error(message);
}

class U3dReader {
  offset = 0;

  constructor(readonly bytes: Buffer) {}

  take(size: number) {
    const end = this.offset + size;
    requireU3d(end <= this.bytes.length, 'Truncated U3D block');
    const value = this.bytes.subarray(this.offset, end);
    this.offset = end;
    return value;
  }

  u32() { return this.take(4).readUInt32LE(); }
  int32() { return this.take(4).readInt32LE(); }
  float() {
    const value = this.take(4).readFloatLE();
    requireU3d(Number.isFinite(value), 'Nonfinite U3D coordinate');
    return value;
  }
  string() { return utf8.decode(this.take(this.take(2).readUInt16LE())); }
  exact() { requireU3d(this.offset === this.bytes.length, 'Unexpected U3D block data'); }
  padding(length: number) {
    requireU3d(this.take(aligned(length) - length).every(value => value === 0), 'Invalid U3D alignment');
  }

  block() {
    const type = this.u32();
    const size = this.u32();
    const metadata = this.u32();
    const data = new U3dReader(this.take(size));
    this.padding(size);
    this.take(metadata);
    this.padding(metadata);
    return { type, data };
  }
}

type Mesh = { faces: number; vertices: number; normals: number; indexesNormals: boolean; shading: number };
type SceneNode = { parent: string; matrix?: number[]; mesh?: string; visibility: number };
export type U3dNodeView = { name:string; visible?:boolean; transform?:number[]; opacity?:number; renderMode?:ModelRenderMode };
type TranslationMotion = { start: Vector3; end: Vector3; duration: number };

function readMeshDeclaration(data: U3dReader): Mesh {
  requireU3d(data.u32() === 0, 'Invalid U3D mesh chain index');
  const attributes = data.u32();
  const faces = data.u32(), vertices = data.u32(), normals = data.u32();
  const diffuse = data.u32(), specular = data.u32(), textures = data.u32(), shading = data.u32();
  requireU3d(attributes <= 1 && vertices >= 3 && vertices <= vertexLimit && faces > 0 && faces <= faceLimit
    && normals <= vertexLimit && (attributes === 1 || normals > 0) && !diffuse && !specular && !textures
    && shading > 0 && shading <= 64, 'Unsupported U3D mesh layout');
  for (let index = 0; index < shading; index++) {
    requireU3d(data.u32() === 0 && data.u32() === 0, 'Unsupported U3D mesh shading');
    data.u32(); // Original shading index.
  }
  requireU3d(data.u32() === vertices && data.u32() === vertices, 'Progressive U3D meshes require an alternate preview');
  data.take(12); // Informational quality factors.
  for (let index = 0; index < 8; index++) data.float(); // Quantization and normal generation parameters.
  requireU3d(data.u32() === 0, 'Skinned U3D meshes require an alternate preview');
  return {faces, vertices, normals, indexesNormals: attributes === 0, shading};
}

function readSceneNode(data: U3dReader, model: boolean): SceneNode {
  const count = data.u32();
  requireU3d(count <= 1, 'Instanced U3D nodes require an alternate preview');
  const parent = count ? data.string() : '';
  const matrix = count ? Array.from({ length: 16 }, () => data.float()) : undefined;
  requireU3d(!matrix || matrix[3] === 0 && matrix[7] === 0 && matrix[11] === 0 && matrix[15] === 1,
    'Unsupported U3D node transform');
  if (!model) return {parent, ...(matrix !== undefined && { matrix }), visibility: 0};
  const mesh = data.string();
  const visibility = data.u32();
  requireU3d(visibility <= 3, 'Invalid U3D visibility');
  return {parent, ...(matrix !== undefined && { matrix }), mesh, visibility};
}

function readMeshBase(data: U3dReader, mesh: Mesh): Primitive3D[] {
  requireU3d(data.u32() === 0 && data.u32() === mesh.faces && data.u32() === mesh.vertices
    && data.u32() === mesh.normals && data.u32() === 0 && data.u32() === 0 && data.u32() === 0,
    'U3D base mesh differs from its static declaration');
  const vertices = Array.from({length: mesh.vertices}, (): Vector3 => [data.float(), data.float(), data.float()]);
  for (let index = 0; index < mesh.normals * 3; index++) data.float();
  const primitives = Array.from({length: mesh.faces}, (): Primitive3D => {
    requireU3d(data.u32() < mesh.shading, 'Invalid U3D shading index');
    const points = Array.from({length: 3}, () => {
      const vertex = vertices[data.u32()];
      requireU3d(vertex && (!mesh.indexesNormals || data.u32() < mesh.normals), 'Invalid U3D vertex index');
      return vertex;
    });
    return {points, line: false};
  });
  return primitives;
}

function transformPoint(point: Vector3, matrix: number[]): Vector3 {
  const [x, y, z] = point;
  const coordinate=(row:number)=>itemAt(matrix, row) * x + itemAt(matrix, row + 4) * y + itemAt(matrix, row + 8) * z
    + itemAt(matrix, row + 12);
    return [coordinate(0),coordinate(1),coordinate(2)];
}

function cameraForPath(nodes: Map<string, SceneNode>, path: string[]) {
  const matrices: number[][] = [];
  let parent = '';
  for (const name of path) {
    const node = nodes.get(name);
    requireU3d(node && node.parent === parent, 'Missing U3D camera node in the PDF view path');
    if (node.matrix) matrices.unshift(node.matrix);
    parent = name;
  }
  const axis = (vector: Vector3) => matrices.reduce<Vector3>((value,matrix) => {
    const [x,y,z]=value;
    const coordinate=(row:number)=>itemAt(matrix, row)*x+itemAt(matrix, row+4)*y+itemAt(matrix, row+8)*z;
    return [coordinate(0),coordinate(1),coordinate(2)];
  },vector);
  return [...axis([1,0,0]),...axis([0,1,0]),...axis([0,0,1]),...matrices.reduce(transformPoint,[0,0,0])];
}

// ECMA-363 §§9.7.3 and 9.8.6. A single unquantized rigid translation track
// needs neither a skeleton nor motion blending or differential decoding.
function readSingleMotion(data: U3dReader): TranslationMotion {
  requireU3d(data.u32()===1,'Only single-track U3D motion can be previewed');
  data.float(); // Inverse quantizers apply only to interior samples.
  data.float();
  data.string();
  requireU3d(data.u32()===2,'Only two-keyframe U3D motion can be previewed');
  data.float();
  data.float();
  const frame=()=>{
    const time=data.float();
    const position:Vector3=[data.float(),data.float(),data.float()];
    requireU3d(Math.abs(data.float())===1 && data.float()===0 && data.float()===0 && data.float()===0
      && data.float()===1 && data.float()===1 && data.float()===1,'U3D preview supports translation-only motion');
    return {time,position};
  };
  const start=frame(), end=frame();
  requireU3d(start.time===0 && end.time>0,'Invalid U3D translation timeline');
  return {start:start.position,end:end.position,duration:end.time};
}

function readRigidAnimator(block: ReturnType<U3dReader['block']>, node: string): string {
  const {type,data}=block;
  requireU3d(type===blocks.animation && data.string()===node && data.u32()===1 && data.u32()===5
    && data.float()===1 && data.u32()===1,'Unsupported U3D node animator');
  const motion=data.string();
  requireU3d(motion && data.u32()<4 && data.float()===0 && data.float()===1 && data.float()>=0,'Unsupported U3D motion timing');
  data.exact();
  return motion;
}

export function u3dPreviewGeometry(bytes: Buffer, signal: AbortSignal, views: U3dNodeView[] = [],
  playback?: PdfModelAnimation, elapsed=0, cameraPath?: string[]): Geometry3D {
  const reader = new U3dReader(bytes);
  const {type, data: header} = reader.block();
  requireU3d(type === blocks.header && header.int32() <= 0 && header.u32() === 4, 'Unsupported U3D file profile');
  const declarationEnd = header.u32();
  requireU3d(declarationEnd >= reader.offset && header.take(8).readBigUInt64LE() === BigInt(bytes.length)
    && header.u32() === 106, 'Invalid U3D file header');
  header.exact();

  const meshes = new Map<string, Mesh>();
  const nodes = new Map<string, SceneNode>();
  const viewNodes = new Map<string, SceneNode>();
  const bases = new Map<string, Primitive3D[]>();
  const motions = new Map<string, TranslationMotion>();
  const animators = new Map<string, string>();
  const register = (block: ReturnType<U3dReader['block']>, chain?: string, chainType?: number) => {
    const {type, data} = block;
    const name = data.string();
    requireU3d(name && (chain === undefined || chain === name), 'Invalid U3D declaration name');
    if (type === blocks.mesh) {
      requireU3d((chainType === undefined || chainType === 1) && !meshes.has(name), 'Duplicate or misplaced U3D mesh');
      meshes.set(name, readMeshDeclaration(data));
    } else if (type===blocks.motion && chainType===undefined) {
      requireU3d(!motions.has(name),'Duplicate U3D motion resource');
      motions.set(name,readSingleMotion(data));
    } else if (type===blocks.viewResource && (chainType===undefined || chainType===2)) {
      // The PDF view supplies projection and rendering properties for its camera path.
      data.take(data.bytes.length-data.offset);
    } else {
      requireU3d((type === blocks.group || type === blocks.model || type === blocks.view)
        && (chainType === undefined || chainType === 0) && !nodes.has(name) && !viewNodes.has(name),
        'Unsupported U3D scene declaration');
      const node=readSceneNode(data, type === blocks.model);
      if (type===blocks.view) {
        viewNodes.set(name,node);
        data.string(); // View resource name.
        data.take(data.bytes.length-data.offset);
      } else {
        nodes.set(name,node);
      }
    }
    data.exact();
  };

  let blockCount = 0, positions = 0, faces = 0, priority = 0;
  while (reader.offset < bytes.length) {
    signal.throwIfAborted();
    requireU3d(++blockCount <= blockLimit, 'Too many U3D blocks');
    const declaring = reader.offset < declarationEnd;
    const block = reader.block(), {type, data} = block;
    requireU3d(!declaring || reader.offset <= declarationEnd, 'Misaligned U3D declaration section');
    if (declaring && type === blocks.chain) {
      const chain = data.string(), kind = data.u32(), attributes = data.u32();
      requireU3d(kind <= 2 && attributes < 4, 'Unsupported U3D chain');
      if (attributes & 1) data.take(16);
      if (attributes & 2) data.take(24);
      data.padding(data.offset);
      const members=data.u32();
      requireU3d(members===1 || members===2 && kind===0,'Unsupported U3D modifier chain');
      register(data.block(), chain, kind);
      if (members===2) animators.set(chain,readRigidAnimator(data.block(),chain));
    } else if (declaring) {
      register(block);
    } else if (type === blocks.priority) {
      const next = data.u32();
      requireU3d(next > 0 && next >= priority && next <= 0x7fffffff, 'Invalid U3D continuation priority');
      priority = next;
    } else if (type === blocks.base) {
      const name = data.string(), mesh = meshes.get(name);
      requireU3d(mesh && !bases.has(name), 'Missing or duplicate U3D base mesh');
      positions += mesh.vertices;
      faces += mesh.faces;
      requireU3d(positions <= vertexLimit && faces <= faceLimit, 'U3D mesh budget exceeded');
      bases.set(name, readMeshBase(data, mesh));
    } else if (type===blocks.viewResource) {
      register(block);
    } else {
      throw new Error('Unsupported U3D continuation');
    }
    data.exact();
  }
  requireU3d(declarationEnd <= reader.offset && meshes.size === bases.size, 'Incomplete U3D model');
  let duration=0;
  const nodeMotions=new Map<string,TranslationMotion>();
  for (const [node,name] of animators) {
    const motion=motions.get(name);
    requireU3d(motion,'Missing U3D motion resource');
    nodeMotions.set(node,motion);
    duration=Math.max(duration,motion.duration);
  }
  const frame=playback && samplePdfModelTimeline(playback,elapsed,0,duration);

  const viewByName = new Map<string, U3dNodeView>();
  for (const view of views) {
    requireU3d(!viewByName.has(view.name), 'The PDF 3D view contains duplicate node names');
    viewByName.set(view.name, view);
  }
  let hiddenByView = false;
  const primitives: Primitive3D[] = [];
  const visibleNodes=new Set<string>();
  for (const [name, node] of nodes) {
    signal.throwIfAborted();
    const matrices: number[][] = [], visited = new Set([name]);
    let visible: boolean | undefined;
    let opacity: number | undefined;
    for (let current = node, currentName = name;;) {
      const view = viewByName.get(currentName);
      visible ??= view?.visible;
      opacity ??= view?.opacity;
      const transform = view?.transform;
      const motion = frame && nodeMotions.get(currentName);
      if (transform?.length === 12) {
        matrices.push([ ...transform.slice(0, 3), 0, ...transform.slice(3, 6), 0,
          ...transform.slice(6, 9), 0, ...transform.slice(9), 1 ]);
      } else if (motion && frame) {
        const progress=Math.min(1,frame.modelTime/motion.duration);
        const position=motion.start.map((value,axis)=>value+(itemAt(motion.end, axis)-value)*progress);
        matrices.push([1,0,0,0, 0,1,0,0, 0,0,1,0, ...position, 1]);
      } else if (current.matrix) {
        matrices.push(current.matrix);
      }
      if (!current.parent) break;
      requireU3d(visited.size < 32 && !visited.has(current.parent), 'Invalid U3D scene hierarchy');
      visited.add(current.parent);
      const ancestor = nodes.get(current.parent) ?? viewNodes.get(current.parent);
      requireU3d(ancestor, 'Missing U3D parent node');
      currentName = current.parent;
      current = ancestor;
    }
    if (!node.mesh) continue;
    const mesh = bases.get(node.mesh ?? '');
    requireU3d(mesh, 'Invalid U3D render mesh');
    if (visible === false) {
      hiddenByView ||= node.visibility > 0;
      continue;
    }
    if (node.visibility === 0 && visible !== true) continue;
    requireU3d(primitives.length + mesh.length <= faceLimit, 'U3D rendered face budget exceeded');
    if (mesh.length) for (const visibleName of visited) visibleNodes.add(visibleName);
    for (const face of mesh) {
      const points = face.points.map(point => matrices.reduce(transformPoint, point));
      requireU3d(points.every(point => point.every(Number.isFinite)), 'Invalid transformed U3D mesh');
      primitives.push({points, line:false, ...optionalField('side', node.visibility===1 ? 'front' : node.visibility===2 ? 'back' : undefined),
        node:name, ...(opacity !== undefined && { opacity }), ...optionalField('renderMode', viewByName.get(name)?.renderMode)});
    }
  }
  const camera=cameraPath && cameraForPath(viewNodes,cameraPath);
  return {primitives,visibleNodes,...(camera !== undefined && { camera }),...optionalField('animation', frame),...(!primitives.length && hiddenByView ? {hiddenByView} : {})};
}
