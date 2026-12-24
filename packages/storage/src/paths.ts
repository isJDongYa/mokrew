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
import { homedir } from 'node:os';
import { join } from 'node:path';

export function dataDirectory(): string {
  return process.env.MOKREW_DATA_DIR ?? join(homedir(), '.mokrew');
}

export function storagePaths(root = dataDirectory()) {
  const data = join(root, 'data');
  const run = join(root, 'run');
  const profiles = join(root, 'profiles');
  const documents = join(data, 'documents');
  return {
    root, data, run, profiles,
    app: join(data, 'app.sqlite3'), workspaces: join(data, 'workspaces'),
    credentials: join(data, 'credentials'), connection: join(data, 'credentials', 'connection.key'),
    resources: join(data, 'resources'), documents: join(documents, 'snapshots'),
    wordBackups: join(documents, 'backups', 'word'),
    growths: join(data, 'growths'),
    skills: join(data, 'skills'), templates: join(data, 'templates'), seed: join(data, 'seed'),
    desktop: join(profiles, 'desktop'), chrome: join(profiles, 'chrome'), tui: join(profiles, 'tui'),
    address: join(run, 'runtime.json'), tmp: join(root, 'tmp'),
  };
}
