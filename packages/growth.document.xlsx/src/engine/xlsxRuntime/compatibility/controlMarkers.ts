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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

// Only Transitional form hosts use worksheet-qualified endpoints. Coordinates
// inside them are always drawing markers. Other object types stay in DrawingML.
export function controlMarkerNamespace(worksheet:string, drawing:string) {
  return worksheet===OOXML_NAMESPACE.spreadsheetml ? worksheet : drawing;
}

// Both list presentations need a visible viewport even before the first click.
export const listHostDefaults={rows:4,scrollWidth:14} as const;
