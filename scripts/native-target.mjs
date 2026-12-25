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
const targets = { darwin: ['arm64', 'x64'], win32: ['x64'], linux: ['x64', 'arm64'] };

export function validateTarget({ platform, arch }) {
  if (!Object.hasOwn(targets, platform) || !targets[platform].includes(arch)) {
    throw new Error(`当前构建环境为 ${platform}-${arch}。Mokrew 支持 darwin-arm64、darwin-x64、win32-x64、linux-x64 和 linux-arm64。`);
  }
  return { platform, arch };
}

export function macTargetTriple(arch, minimum) {
  validateTarget({ platform: 'darwin', arch });
  return (arch === 'x64' ? 'x86_64' : arch) + '-apple-macosx' + minimum;
}

export function nativeTarget() {
  return validateTarget(process);
}
