const fieldProfileKey = 'mokrew.office.word.fieldProfile';
type FieldProfile = { name?: string; initials?: string; address?: string };

const valueLimits = { name: 256, initials: 32, address: 4096 } as const;

export function readWordFieldProfile(): FieldProfile {
  try {
    const raw = localStorage.getItem(fieldProfileKey);
    return raw ? validatedProfile(JSON.parse(raw)) : {};
  } catch { return {}; }
}

export function saveWordFieldProfile(values: Record<string, string>): void {
  localStorage.setItem(fieldProfileKey, JSON.stringify(validatedProfile(values)));
}

function validatedProfile(value: unknown): FieldProfile {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid Word field profile');
  const profile: FieldProfile = {};
  const source = value as Record<string, unknown>;
  for (const [field, limit] of Object.entries(valueLimits) as Array<[keyof FieldProfile, number]>) {
    const raw = source[field];
    if (raw === undefined) continue;
    if (typeof raw !== 'string') throw new Error('Invalid Word field profile');
    const text = raw.replace(/\r\n?/gu, '\n').trim();
    const malformed = field === 'address' ? /[\u0000-\u0008\u000b-\u001f]/u.test(text) : /[\u0000-\u001f]/u.test(text);
    if (malformed || text.length > limit) throw new Error('Invalid Word field profile');
    if (text) profile[field] = text;
  }
  return profile;
}
