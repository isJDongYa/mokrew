const targets = { darwin: 'arm64', win32: 'x64', linux: 'x64' };

export function nativeTarget() {
  const { platform, arch } = process;
  if (targets[platform] !== arch) {
    throw new Error(`当前构建环境为 ${platform}-${arch}。Mokrew 支持 darwin-arm64、win32-x64 和 linux-x64。`);
  }
  return { platform, arch };
}
