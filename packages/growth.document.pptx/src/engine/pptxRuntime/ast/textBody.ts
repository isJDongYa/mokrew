type MarkupNode = {
  kind: string;
  name?: object;
  attributes?: readonly { name: object }[];
  children?: readonly MarkupNode[];
};

/** Text syntax belongs to the snapshot. Editors clone the selected body before changing it. */
export function freezePptxTextMarkup<T extends MarkupNode>(node: T): Readonly<T> {
  if (node.name) Object.freeze(node.name);
  if (node.attributes) {
    for (const attribute of node.attributes) {
      Object.freeze(attribute.name);
      Object.freeze(attribute);
    }
    Object.freeze(node.attributes);
  }
  if (node.children) {
    for (const child of node.children) freezePptxTextMarkup(child);
    Object.freeze(node.children);
  }
  return Object.freeze(node);
}

// Apply CT_TextBodyProperties defaults only after the layout/master cascade.
// This is a point-based projection. Never use its values as authored markup.
const defaults = Object.freeze({
  verticalOverflow: 'overflow', horizontalOverflow: 'overflow', vertical: 'horizontal', wrap: 'square',
  leftInset: 7.2, topInset: 3.6, rightInset: 7.2, bottomInset: 3.6, columns: 1, columnSpacing: 0,
  rightToLeftColumns: false, fromWordArt: false, anchor: 'top', anchorCenter: false,
  forceAntiAlias: false, compatibleLineSpacing: false,
});
const strictDefaults = Object.freeze({ ...defaults, rotation: 0, spaceFirstLastParagraph: false });

export function effectivePptxBodyProperties(
  properties?: Readonly<Record<string, unknown>>, strict = false,
): Readonly<Record<string, unknown>> {
  const base = strict ? strictDefaults : defaults;
  if (!properties) return base;
  const result: Record<string, unknown> = { ...base };
  for (const [name, value] of Object.entries(properties)) if (value !== undefined) result[name] = value;
  return Object.freeze(result);
}
