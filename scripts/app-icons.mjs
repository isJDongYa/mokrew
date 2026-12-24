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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, Image } from '@napi-rs/canvas';
import { Data, NtExecutable, NtExecutableResource, Resource } from 'resedit';
import { nativeNotice } from './license-headers.mjs';

// The browser favicon is also the source artwork for every native size.
const source = new URL('../packages/growth.web/assets/mokrew.svg', import.meta.url);

export function iconPng(size, mac = false) {
  const image = new Image();
  image.src = readFileSync(source);
  if (!image.width) throw new Error('无法读取 Mokrew 图标');
  const canvas = createCanvas(size, size);
  const ctx = canvas.getContext('2d');
  ctx.imageSmoothingQuality = 'high';
  // Leave room around the tile in Finder and the Dock.
  const inset = mac ? Math.round(size * 100 / 1024) : 0;
  ctx.drawImage(image, inset, inset, size - 2 * inset, size - 2 * inset);
  return canvas.toBuffer('image/png');
}

export function macIcon(stage, output) {
  const iconset = join(stage, 'mokrew.iconset');
  mkdirSync(iconset);
  for (const size of [16, 32, 128, 256, 512]) {
    const name = join(iconset, `icon_${size}x${size}`);
    writeFileSync(name + '.png', iconPng(size, true));
    writeFileSync(name + '@2x.png', iconPng(size * 2, true));
  }
  execFileSync('/usr/bin/iconutil', ['-c', 'icns', '-o', output, iconset]);
}

export function windowsIcon() {
  const file = new Data.IconFile();
  for (const size of [16, 20, 24, 32, 40, 48, 64, 128, 256]) {
    file.icons.push({ data: new Data.RawIconItem(iconPng(size), size, size, 32) });
  }
  return file;
}

export function setWindowsIcon(executable) {
  // Only edit the staging copy, before distribution signing.
  const exe = NtExecutable.from(readFileSync(executable), { ignoreCert: true });
  const resources = NtExecutableResource.from(exe);
  const [group] = Resource.IconGroupEntry.fromEntries(resources.entries);
  if (!group) throw new Error('Electron 缺少应用图标资源');
  const icons = windowsIcon().icons.map(item => item.data);
  Resource.IconGroupEntry.replaceIconsForResource(resources.entries, group.id, group.lang, icons);
  const versions = Resource.VersionInfo.fromEntries(resources.entries);
  if (!versions.length) throw new Error('Electron 缺少版本资源');
  for (const info of versions) {
    for (const language of info.getAllLanguagesForStringValues()) {
      const original = info.getStringValues(language).LegalCopyright;
      info.setStringValue(language, 'LegalCopyright', [nativeNotice, original].filter(Boolean).join(' '));
    }
    info.outputToResourceEntries(resources.entries);
  }
  resources.outputResource(exe);
  writeFileSync(executable, Buffer.from(exe.generate()));
}

export function linuxIcons(root) {
  for (const size of [16, 24, 32, 48, 64, 128, 256, 512]) {
    const dir = join(root, `${size}x${size}`, 'apps');
    mkdirSync(dir, { recursive: true });
    writeFileSync(join(dir, 'mokrew.png'), iconPng(size));
  }
}
