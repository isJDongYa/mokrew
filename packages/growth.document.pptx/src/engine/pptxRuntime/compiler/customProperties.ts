import { updateOoxmlPackageProperties } from '@mokrew/document/opc/ooxml/properties';
import { PPTX_CUSTOM_PROPERTIES_NODE, type PptxCustomProperty } from '../ast/customProperties.js';

type Snapshot = {
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly presentation: { readonly package: { readonly properties: { readonly custom: readonly PptxCustomProperty[] } } };
};
type PropertyWrite = { type: string; value: PptxCustomProperty['value']; propertyId: number };

export function writePptxCustomProperties(entries: Map<string, Uint8Array>, ast: Snapshot) {
  const dirty = ast.dirtyFields[PPTX_CUSTOM_PROPERTIES_NODE];
  if (!dirty?.length) return;
  const active = ast.presentation.package.properties.custom;
  const names = new Set(active.map(property => property.name));
  const dirtyNames = new Set(dirty);
  const replacements = new Map<string, PropertyWrite | null>();
  for (const name of dirty) {
    if (!names.has(name)) replacements.set(name, null);
  }
  for (const { name, valueType, value, propertyId } of active) {
    if (dirtyNames.has(name)) replacements.set(name, { type: valueType, value, propertyId });
  }
  updateOoxmlPackageProperties(entries, { custom: replacements });
}
