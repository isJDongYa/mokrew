import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

// Check the profile before Chromium creates its own files. A pending marker
// distinguishes an interrupted first run from a profile predating the wizard.
export function desktopOnboarding(profile: string, mode = 'auto') {
  const marker = join(profile, 'onboarding');
  let pending = false;
  try {
    if (existsSync(marker)) pending = readFileSync(marker, 'utf8').trim() === 'pending';
    else if (!existsSync(join(profile, 'Preferences')) && !existsSync(join(profile, 'Local Storage'))) {
      pending = true;
      mkdirSync(profile, { recursive: true, mode: 0o700 });
      writeFileSync(marker, 'pending', { mode: 0o600 });
    }
  } catch (error) { console.warn('Cannot read onboarding state', error) }
  let show = mode === '1' || (mode !== '0' && pending);
  return {
    get show() { return show },
    complete() {
      if (!show) return;
      show = false;
      // An unwritable profile must not lock the user out of the workbench.
      try { writeFileSync(marker, 'complete', { mode: 0o600 }) }
      catch (error) { console.warn('Cannot save onboarding state', error) }
    },
  };
}
