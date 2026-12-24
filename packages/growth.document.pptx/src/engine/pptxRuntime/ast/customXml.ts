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
// Only relationship-bound custom data is owned. Do not infer a part's role
// from its directory, follow an external link or collect an existing orphan.
export const customXmlNamespaces = {
  strict: {
    datastoreItem: 'http://purl.oclc.org/ooxml/officeDocument/customXml',
    schemaLibrary: 'http://purl.oclc.org/ooxml/schemaLibrary/main',
    additionalCharacteristics: 'http://purl.oclc.org/ooxml/officeDocument/characteristics',
    Sources: 'http://purl.oclc.org/ooxml/officeDocument/bibliography',
  },
  transitional: {
    datastoreItem: 'http://schemas.openxmlformats.org/officeDocument/2006/customXml',
    schemaLibrary: 'http://schemas.openxmlformats.org/schemaLibrary/2006/main',
    additionalCharacteristics: 'http://schemas.openxmlformats.org/officeDocument/2006/characteristics',
    Sources: 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography',
  },
} as const;

export type LibraryEntry = { uri: string; manifestLocation?: string; schemaLocation?: string; schemaLanguage?: string };
export type CustomXmlItem = {
  partPath: string; owners: readonly string[]; hasRelationships: boolean;
  role: 'data' | 'schemaLibrary' | 'additionalCharacteristics' | 'Sources';
  propertiesPart?: string; itemId?: string; schemas?: readonly string[];
  library?: readonly LibraryEntry[];
  characteristics?: readonly { name: string; relation: string; val: string; vocabulary?: string }[];
  retained?: boolean; invalidProperties?: boolean;
};
type Package = { customXml?: readonly CustomXmlItem[]; specialParts: { customXml: readonly string[] } };

export function withPptxCustomXml<T extends Package>(pkg: T, customXml: readonly CustomXmlItem[]) {
  return { ...pkg, customXml: [...customXml].sort((a,b) => a.partPath < b.partPath ? -1 : a.partPath > b.partPath ? 1 : 0),
    specialParts: { ...pkg.specialParts, customXml: customXml.map(item => item.partPath).sort() } };
}

export function copyCustomXmlOwner<T extends Package>(pkg: T, source: string, destination: string, notes?: string) {
  const match = (item: CustomXmlItem) => item.owners.some(part => part === source || part === notes);
  if (!pkg.customXml?.some(match)) return pkg;
  return withPptxCustomXml(pkg, pkg.customXml.map(item => match(item)
    ? { ...item, owners: [...item.owners,destination].sort() } : item));
}

export function removeCustomXmlOwner<T extends Package>(pkg: T, owner: string, notes?: string) {
  const retired: CustomXmlItem[] = [];
  const match = (item: CustomXmlItem) => item.owners.some(part => part === owner || part === notes);
  if (!pkg.customXml?.some(match)) return { pkg, retired };
  const live = pkg.customXml.flatMap(item => {
    if (!match(item)) return [item];
    const owners = item.owners.filter(part => part !== owner && part !== notes);
    if (owners.length || item.retained) return [{ ...item, owners }];
    retired.push(item);
    return [];
  });
  return { pkg: withPptxCustomXml(pkg,live), retired };
}

export type CustomXmlEdit = {
  partPath: string;
  role: 'schemaReference' | 'schemaLibrary' | 'characteristic';
  index: number;
  field: string;
  value: string;
};
