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
