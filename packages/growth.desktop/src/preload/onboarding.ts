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
