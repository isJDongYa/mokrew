import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

// Only Transitional form hosts use worksheet-qualified endpoints. Coordinates
// inside them are always drawing markers. Other object types stay in DrawingML.
export function controlMarkerNamespace(worksheet:string, drawing:string) {
  return worksheet===OOXML_NAMESPACE.spreadsheetml ? worksheet : drawing;
}

// Both list presentations need a visible viewport even before the first click.
export const listHostDefaults={rows:4,scrollWidth:14} as const;
