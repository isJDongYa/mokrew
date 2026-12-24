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
import { contextBridge } from 'electron';
import type { DesktopBridge, DesktopTab } from '@mokrew/contracts/desktop-bridge';
import { connection, notify } from './ipc.js';

const guide: Required<Pick<DesktopBridge<DesktopTab>, 'connection' | 'onboarding'>> = {
  connection,
  onboarding: {
    ready: notify('mokrew/onboarding-ready'),
    complete: notify('mokrew/onboarding-complete'),
  },
};
contextBridge.exposeInMainWorld('mokrew', guide);
