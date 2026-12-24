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
export interface OoxmlContentTypeUpdate {
  readonly defaults?: Readonly<Record<string, string | null>>;
  readonly overrides?: Readonly<Record<string, string | null>>;
  readonly cleanupOrphans?: boolean;
  readonly cleanupUnusedDefaults?: boolean;
}

export interface OoxmlContentTypeUpdateReceipt {
  readonly changed: boolean;
  readonly added: readonly string[];
  readonly updated: readonly string[];
  readonly removed: readonly string[];
}

export interface NormalizedContentTypeUpdate {
  readonly defaults: ReadonlyMap<string, string | null>;
  readonly overrides: ReadonlyMap<string, string | null>;
}

export interface OoxmlXmlElement {
  readonly kind: 'element';
  name: OoxmlQualifiedName;
  attributes: OoxmlXmlAttribute[];
  children: OoxmlXmlNode[];
}

export interface OoxmlQualifiedName {
  qualifiedName: string;
  prefix: string;
  localName: string;
  namespaceUri: string;
}

export interface OoxmlXmlAttribute {
  readonly name: OoxmlQualifiedName;
  value: string;
}

export type OoxmlXmlNode =
  | OoxmlXmlElement
  | OoxmlXmlText
  | OoxmlXmlCData
  | OoxmlXmlComment
  | OoxmlXmlProcessingInstruction
  | OoxmlXmlDoctype;

export interface OoxmlXmlText {
  readonly kind: 'text';
  value: string;
}

export interface OoxmlXmlCData {
  readonly kind: 'cdata';
  value: string;
}

export interface OoxmlXmlComment {
  readonly kind: 'comment';
  value: string;
}

export interface OoxmlXmlProcessingInstruction {
  readonly kind: 'processing-instruction';
  readonly target: string;
  value: string;
}

export interface OoxmlXmlDoctype {
  readonly kind: 'doctype';
  value: string;
}

export type OoxmlArchiveEntries = ReadonlyMap<string, Uint8Array> & { peekXmlTree?(path: string | undefined): OoxmlXmlDocument | undefined };
export type OoxmlEntrySource = Pick<ReadonlyMap<string, Uint8Array>, 'size' | 'has' | 'get' | 'keys'> & {
  peekXmlTree?(path: string | undefined): OoxmlXmlDocument | undefined;
  [Symbol.iterator](): IterableIterator<readonly [string, Uint8Array], void, void>;
};

// Package editors can store resources and pending XML trees separately.
export interface OoxmlDraftEntries extends OoxmlEntrySource {
  set(path: string, bytes: Uint8Array): this;
  delete(path: string): boolean;
}

export interface OoxmlXmlDocument {
  readonly kind: 'document';
  readonly declarations?: readonly unknown[];
  declaration?: OoxmlXmlDeclaration;
  children: OoxmlXmlNode[];
}

export interface OoxmlXmlDeclaration {
  readonly version: string;
  readonly encoding?: string;
  readonly standalone?: string;
}

export interface MceContext {
  readonly namespaces: ReadonlyMap<string, string>;
  readonly ignorable: ReadonlySet<string>;
  readonly processContent: ReadonlySet<string>;
  readonly preserveElements: ReadonlySet<string>;
  readonly preserveAttributes: ReadonlySet<string>;
}

export interface OoxmlPackageModelLimits {
  readonly readXmlPart?: (path: string) => OoxmlXmlDocument;
  readonly allowEquivalentDefaults?: boolean;
  readonly allowUnnamedCustomProperties?: boolean;
  readonly packIri?: boolean;
  readonly projectCustomProperties?: (document: OoxmlXmlDocument) => readonly OoxmlCustomProperty[];
  readonly maxRelationshipParts?: number;
  readonly maxRelationshipsPerPart?: number;
  readonly maxTotalRelationships?: number;
  readonly maxContentTypeDefaults?: number;
  readonly maxContentTypeOverrides?: number;
}

export interface OoxmlPackageModel {
  readonly contentTypes: OoxmlContentTypesModel;
  readonly relationshipSets: readonly OoxmlPackageRelationshipSet[];
  readonly propertyParts: {
    readonly core?: string;
    readonly extended?: string;
    readonly custom?: string;
  };
  readonly properties: {
    readonly core: Readonly<Record<string, unknown>>;
    readonly extended: Readonly<Record<string, unknown>>;
    readonly custom: readonly OoxmlCustomProperty[];
  };
  readonly specialParts: {
    readonly macros: readonly string[];
    readonly signatures: readonly string[];
    readonly thumbnails: readonly string[];
    readonly embeddedObjects: readonly string[];
    readonly customXml: readonly string[];
  };
}

export interface OoxmlContentTypesModel {
  readonly diagnostics?: readonly { readonly code: 'duplicate-default'; readonly extension: string; readonly contentType: string }[];
  readonly defaults: Readonly<Record<string, string>>;
  readonly overrides: Readonly<Record<string, string>>;
  packIri?: boolean;
  overrideKeys?: Map<string, string>;
}

export interface OoxmlPackageRelationshipSet {
  readonly sourcePart: string;
  readonly relationshipPart: string;
  readonly relationships: readonly OoxmlPackageRelationship[];
}

export interface OoxmlPackageRelationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode: 'Internal' | 'External';
  readonly resolvedTarget: string;
  diagnostic?: string;
}

export type OoxmlPropertyValue = string | number | boolean;

export interface OoxmlPropertyVariant {
  readonly valueType: string;
  readonly value: OoxmlPropertyValue | null | {
    readonly baseType: string;
    readonly size: number;
    readonly lBounds?: number;
    readonly uBounds?: number;
    readonly items: readonly OoxmlPropertyVariant[];
  };
}

export interface OoxmlCustomProperty extends OoxmlPropertyVariant {
  readonly name: string;
  readonly propertyId: number;
  readonly formatId: string;
  readonly linkTarget?: string;
}

export type ResolvedOoxmlPackageModelLimits = Required<Pick<OoxmlPackageModelLimits, `max${string}` & keyof OoxmlPackageModelLimits>>;

export interface OoxmlOfficeDocumentPartExpectation {
  readonly label: string;
  readonly relationshipTypes: readonly string[];
  readonly contentTypes: readonly string[];
}

export interface OoxmlPackagePropertyUpdate {
  readonly core?: Readonly<Record<string, string | null>>;
  readonly extended?: Readonly<Record<string, OoxmlSimplePropertyValue>>;
  readonly custom?: Readonly<Record<string, OoxmlCustomPropertyMutation | null>> | ReadonlyMap<string, OoxmlCustomPropertyMutation | null>;
}

export type OoxmlSimplePropertyValue = string | number | boolean | null;

export interface OoxmlCustomPropertyMutation {
  readonly propertyId?: number;
  readonly type: OoxmlCustomPropertyType;
  readonly value: string | number | boolean;
}

export type OoxmlCustomPropertyType = 'bool' | 'i4' | 'r8' | 'lpwstr' | 'lpstr' | 'bstr' | 'filetime';

export interface OoxmlPackagePropertyUpdateReceipt {
  readonly changed: boolean;
  readonly changedParts: readonly string[];
}

export type PropertyKind = 'core' | 'extended' | 'custom';

export interface OoxmlRelationshipMutation {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode?: 'Internal' | 'External';
}

export interface OoxmlRelationshipGraphInspection {
  readonly relationshipSets: readonly OoxmlPackageRelationshipSet[];
  readonly issues: readonly OoxmlRelationshipGraphIssue[];
}

export interface OoxmlRelationshipGraphIssue {
  readonly kind: 'dangling' | 'cycle' | 'orphan-relationship-part';
  readonly sourcePart: string;
  readonly relationshipId: string;
  readonly target: string;
  readonly cycle?: readonly string[];
}

export interface OoxmlRelationshipUpdate {
  readonly upsert?: readonly OoxmlRelationshipMutation[];
  readonly removeIds?: readonly string[];
  readonly cleanupDangling?: boolean;
  relationshipIdSyntax?: string;
}

export interface OoxmlRelationshipUpdateReceipt {
  readonly changed: boolean;
  readonly added: readonly string[];
  readonly updated: readonly string[];
  readonly removed: readonly string[];
  readonly changedParts: readonly string[];
}

export interface OoxmlXmlParseLimits {
  readonly maxSourceCharacters?: number;
  readonly maxDepth?: number;
  readonly maxElements?: number;
  readonly maxAttributes?: number;
  readonly maxAttributesPerElement?: number;
  readonly maxTotalAttributeCharacters?: number;
  readonly maxTextNodeCharacters?: number;
  readonly maxTotalTextCharacters?: number;
  readonly maxNameCharacters?: number;
  locations?: WeakMap<object, { start: number; end: number }>;
  attributeLocations?: WeakMap<OoxmlXmlAttribute, { start: number; valueStart: number; valueEnd: number }>;
  attributeLocationsForElement?: (element: OoxmlXmlElement) => boolean;
}

export type ResolvedOoxmlXmlParseLimits = Required<Pick<OoxmlXmlParseLimits, `max${string}` & keyof OoxmlXmlParseLimits>>;

export type OoxmlXmlParent = OoxmlXmlDocument | OoxmlXmlElement;

export interface OoxmlArchiveReadLimits {
  /** Maximum number of non-directory ZIP records. */
  readonly maxEntries?: number;
  /** Maximum compressed package size accepted by this process. */
  readonly maxCompressedBytes?: number;
  /** Maximum uncompressed size of one OPC part. */
  readonly maxPartUncompressedBytes?: number;
  /** Maximum aggregate uncompressed size of all OPC parts. */
  readonly maxTotalUncompressedBytes?: number;
  /** Maximum uncompressed/compressed ratio for one OPC part. */
  readonly maxCompressionRatio?: number;
  packIri?: boolean;
  verifyZipHeaders?: boolean;
}

export type ResolvedOoxmlArchiveReadLimits = Required<Pick<OoxmlArchiveReadLimits, `max${string}` & keyof OoxmlArchiveReadLimits>>;
