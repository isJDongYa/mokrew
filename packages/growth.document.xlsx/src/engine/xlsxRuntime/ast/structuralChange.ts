// Both AST mutation helpers and editor transactions report these changes.
type StructuralValue = object | string | number | boolean | null;
export type StructuralChange = {
  kind: string;
  nodeId: string;
  property?: string;
  before?: StructuralValue;
  after?: StructuralValue;
};
