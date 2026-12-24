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
    metadata: item.metadata ? { ...item.metadata } : undefined,
  };
}
