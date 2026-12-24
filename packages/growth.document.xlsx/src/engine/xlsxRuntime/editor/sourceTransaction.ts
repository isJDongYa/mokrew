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
import { optionalField } from '@mokrew/contracts/field-values';
import { cloneOoxmlResources } from '@mokrew/document/opc/opc/package';
import { isDeepStrictEqual } from 'node:util';
import { createXlsxXmlPartDraft, type XlsxXmlPart } from '../ast/xmlPart.js';
import { readXlsxXmlPart } from '../parser/xmlPart.js';
import { xlsxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { copyXlsxPackagePart, diffXlsxPartState, snapshotXlsxAuthoredParts, xlsxXmlPartDrafts, xlsxXmlPartReader, type XlsxPartDrafts } from '../opc/partTrees.js';

type SourceEntries = ReadonlyMap<string, Uint8Array>;
type SourceParts = ReadonlyMap<string, XlsxXmlPart>;

// A read-only query may bind pending edits to a private draft. There is no
// write set to compute and the draft never replaces the session's source.
export function projectXlsxSourceParts<T>(sourceParts: SourceParts, sourceEntries: SourceEntries,
  project: (entries: XlsxMutableArchive) => T): T {
  return project(new XlsxMutableArchive(sourceParts, sourceEntries));
}

export function editXlsxSourceParts(sourceParts: SourceParts, sourceEntries: SourceEntries,
  apply: (entries: XlsxMutableArchive) => void, allocateObjectIdentity?: () => string) {
  const archive = new XlsxMutableArchive(sourceParts, sourceEntries, allocateObjectIdentity);
  const before = archive[xlsxXmlPartDrafts].snapshot();
  apply(archive);
  const changedParts = Object.freeze(diffXlsxPartState(before, archive));
  const { parts, resources } = archive.result();
  return Object.freeze({ xmlParts: parts, entries: resources, changedParts });
}

class XlsxMutableArchive extends Map<string, Uint8Array> {
  private readonly parts: Map<string, XlsxXmlPart>;
  private readonly resources: Map<string, Uint8Array>;
  private readonly compiled = new WeakMap<XlsxXmlPart, Uint8Array>();
  readonly [xlsxXmlPartDrafts]: XlsxPartDrafts;

  constructor(parts: SourceParts, entries: SourceEntries, allocateObjectIdentity?: () => string) {
    super();
    this.parts = new Map(parts);
    this.resources = cloneOoxmlResources(entries);
    this[xlsxXmlPartDrafts] = {
      ...optionalField('allocateObjectIdentity', allocateObjectIdentity),
      has: path => this.has(path),
      keys: () => this.keys(),
      delete: path => this.delete(path),
      read: path => createXlsxXmlPartDraft(this.readPart(path)).tree,
      write: (path, tree) => {
        if (this.has(path) && isDeepStrictEqual(this.readPart(path).tree, tree)) return false;
        const snapshot = createXlsxXmlPartDraft({ path, tree, modified: true }).commit();
        this.parts.set(path, snapshot);
        return true;
      },
      copy: (source, target) => {
        const part = this.parts.get(source);
        if (part && (part.modified || !this.resources.has(source))) {
          this.parts.set(target, createXlsxXmlPartDraft({ ...part, path: target }).commit());
        } else {
          copyXlsxPackagePart(this.resources, source, target);
          this.parts.delete(target);
        }
      },
      snapshot: () => snapshotXlsxAuthoredParts(this.parts, this.resources),
    };
  }

  override get size() { return this.paths().size; }
  override has(path: string) { return this.parts.has(path) || this.resources.has(path); }
  override keys() { return this.paths().keys(); }

  [xlsxXmlPartReader](path: string) {
    return this.parts.get(path)?.tree;
  }

  override get(path: string) {
    const part = this.parts.get(path);
    const resource = this.resources.get(path);
    if (!part || !part.modified && resource) return resource;
    let bytes = this.compiled.get(part);
    if (!bytes) {
      bytes = xlsxXmlPartBytes(part);
      this.compiled.set(part, bytes);
    }
    return bytes;
  }

  override set(path: string, bytes: Uint8Array) {
    const prior = this.parts.get(path);
    const previous = this.resources.get(path);
    if (!prior?.modified && (previous === bytes || previous && Buffer.from(previous).equals(bytes))) return this;
    const xml = this.parts.has(path) || /\.(?:xml|rels|vml)$/iu.test(path);
    this.resources.set(path, bytes);
    this.parts.delete(path);
    if (xml) {
      try {
        this.parts.set(path, readXlsxXmlPart(path, this.resources));
      } catch {
        // Imported or copied opaque resources retain their original bytes.
      }
    }
    return this;
  }

  override delete(path: string) {
    const part = this.parts.delete(path);
    const resource = this.resources.delete(path);
    return part || resource;
  }

  override clear() {
    this.parts.clear();
    this.resources.clear();
  }

  override entries() {
    const result = new Map<string,Uint8Array>();
    for (const path of this.keys()) {
      const value = this.get(path);
      if (value) result.set(path,value);
    }
    return result.entries();
  }
  override values() { return new Map(this.entries()).values(); }
  override [Symbol.iterator]() { return this.entries(); }
  override forEach(callback: (value: Uint8Array, key: string, map: Map<string, Uint8Array>) => void, thisArg?: unknown) {
    for (const path of this.keys()) {
      const value = this.get(path);
      if (value) callback.call(thisArg,value,path,this);
    }
  }

  result() {
    return { parts: new Map(this.parts), resources: cloneOoxmlResources(this.resources) };
  }

  private paths() { return new Set([...this.resources.keys(), ...this.parts.keys()]); }

  private readPart(path: string): XlsxXmlPart {
    let part = this.parts.get(path);
    if (!part) {
      part = readXlsxXmlPart(path, this.resources);
      this.parts.set(path, part);
    }
    return part;
  }
}
