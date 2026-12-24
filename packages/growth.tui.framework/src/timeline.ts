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
export type TimelineRole = 'user' | 'assistant' | 'system' | 'tool' | string;

export interface TimelineItem {
  id: string;
  role: TimelineRole;
  actorName?: string;
  kind?: string;
  content?: string;
  metadata?: Record<string, unknown>;
}

export interface TimelineGroup {
  role: TimelineRole;
  actorName?: string;
  items: TimelineItem[];
}

export function groupTimelineItems(items: TimelineItem[]): TimelineGroup[] {
  const groups: TimelineGroup[] = [];

  for (const item of items) {
    const previous = groups.at(-1);
    if (previous && previous.role === item.role && previous.actorName === item.actorName) {
      previous.items.push(cloneItem(item));
    } else {
      groups.push({
        role: item.role,
        ...optionalField('actorName', item.actorName),
        items: [cloneItem(item)],
      });
    }
  }

  return groups;
}

function cloneItem(item: TimelineItem): TimelineItem {
  return {
    ...item,
    ...(item.metadata && { metadata: { ...item.metadata } }),
  };
}
