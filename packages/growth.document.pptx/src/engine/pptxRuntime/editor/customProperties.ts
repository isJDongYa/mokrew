import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  CUSTOM_PROPERTY_FORMAT_ID,
  normalizeOoxmlCustomPropertyCommand,
} from '@mokrew/document/opc/ooxml/properties';
import { PPTX_CUSTOM_PROPERTIES_NODE, type PptxCustomProperty } from '../ast/customProperties.js';

type NodeMeta = ReturnType<typeof createNodeMeta>;
type CustomPropertyDocument = {
  readonly meta: NodeMeta;
  readonly presentation: {
    readonly meta: NodeMeta;
    readonly package: { readonly properties: { readonly custom: readonly PptxCustomProperty[] } };
  };
  readonly dirtyNodeIds: readonly string[];
  readonly dirtyFields: Readonly<Record<string, readonly string[]>>;
  readonly customPropertyIdHighWater?: number;
};

export function editPptxCustomProperty<Doc extends CustomPropertyDocument>(ast: Doc, command: Record<string, unknown>) {
  const { name, mutation } = normalizeOoxmlCustomPropertyCommand(command);
  const documentPackage = ast.presentation.package;
  const previousProperties = documentPackage.properties.custom;
  const index = previousProperties.findIndex(property => property.name === name);
  const previous = previousProperties[index];
  if (mutation === null ? !previous : previous?.valueType === mutation.type && previous.value === mutation.value) {
    return undefined;
  }
  let lastPropertyId = ast.customPropertyIdHighWater
    ?? previousProperties.reduce((highest, property) => Math.max(highest, property.propertyId), 1);
  if (mutation && !previous && ++lastPropertyId > 2_147_483_647) {
    throw new RangeError('PPTX custom property ID space is exhausted');
  }

  const nextProperty = mutation && Object.freeze({
    name,
    propertyId: previous?.propertyId ?? lastPropertyId,
    formatId: previous?.formatId ?? CUSTOM_PROPERTY_FORMAT_ID,
    valueType: mutation.type,
    value: mutation.value,
  });
  const custom = [...previousProperties];
  if (previous) custom.splice(index, 1, ...(nextProperty ? [nextProperty] : []));
  else if (nextProperty) custom.push(nextProperty);

  const nodeId = PPTX_CUSTOM_PROPERTIES_NODE;
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const nextAst = Object.freeze({
    ...ast,
    meta,
    customPropertyIdHighWater: lastPropertyId,
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    dirtyFields: Object.freeze({
      ...ast.dirtyFields,
      [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields[nodeId] ?? []), name])]),
    }),
    presentation: Object.freeze({
      ...ast.presentation,
      meta,
      package: Object.freeze({
        ...documentPackage,
        properties: Object.freeze({ ...documentPackage.properties, custom: Object.freeze(custom) }),
      }),
    }),
  });
  return Object.freeze({
    ast: nextAst,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: name, before: previous, after: nextProperty ?? undefined,
    })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
