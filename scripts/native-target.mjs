const targets = { darwin: 'arm64', win32: 'x64', linux: 'x64' };

export function validateTarget({ platform, arch }) {
  if (!Object.hasOwn(targets, platform) || targets[platform] !== arch) {
    throw new Error(`当前构建环境为 ${platform}-${arch}。Mokrew 支持 darwin-arm64、win32-x64 和 linux-x64。`);
  }
  return { platform, arch };
}

export function nativeTarget() {
  return validateTarget(process);
}
