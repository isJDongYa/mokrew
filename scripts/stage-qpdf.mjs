import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync } from 'fflate';

export const qpdfVersion = '12.4.2';
// https://github.com/qpdf/qpdf/releases/expanded_assets/v12.4.2
const downloads = {
  darwin: { variant: 'bin-macos-arm64', sha256: '62e46987a30ea167cbc530ccb22690aec3d8c812ed09979a941bcee92e504b79' },
  linux: { variant: 'bin-linux-x86_64', sha256: 'db367d897829f22c4198ce1094143c9d467bd6ee7dfabc44ba6f02056b24f8b1' },
  win32: { variant: 'msvc64', sha256: 'db87077e683630c1217e0e8f9a20a9749d952ab676e881c3689187763a5de25d' },
};
const portableFiles = {
  darwin: { 'bin/qpdf': 'bin/qpdf', 'lib/libqpdf.30.4.2.dylib': 'lib/libqpdf.30.dylib' },
  linux: { 'bin/qpdf': 'bin/qpdf', 'lib/libqpdf.so.30.4.2': 'lib/libqpdf.so.30', 'lib/libjpeg.so.8': 'lib/libjpeg.so.8' },
};

export async function stageQpdf(root, program, platform, sign) {
  const download = downloads[platform];
  if (!download) return;
  const filename = `qpdf-${qpdfVersion}-${download.variant}.zip`;
  const cache = join(root, 'dist/vendor/qpdf', filename);
  const archive = existsSync(cache) ? readFileSync(cache) : await fetchArchive(filename);
  if (createHash('sha256').update(archive).digest('hex') !== download.sha256) throw new Error('qpdf 下载摘要不符 ' + filename);
  mkdirSync(dirname(cache), { recursive: true });
  if (!existsSync(cache)) writeFileSync(cache, archive);

  const portable = portableFiles[platform];
  const destination = name => portable ? portable[name]
    : /(?:^|\/)bin\/(qpdf\.exe|[\w.-]+\.dll)$/iu.exec(name)?.[1];
  const files = unzipSync(archive, { filter: file => Boolean(destination(file.name)) });
  const required = portable ? Object.values(portable) : ['qpdf.exe'];
  const names = Object.keys(files).map(destination);
  if (!required.every(file => names.includes(file))) throw new Error('qpdf 压缩包缺少运行文件 ' + filename);

  const directory = join(program, 'node_modules/@mokrew/sand.process/qpdf');
  for (const [name, bytes] of Object.entries(files)) {
    const path = join(directory, destination(name));
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, bytes, { mode: 0o755 });
    if (platform === 'darwin') sign(path);
  }
  const licenses = fileURLToPath(new URL('./qpdf-licenses/', import.meta.url));
  const notices = join(directory, 'licenses');
  mkdirSync(notices);
  cpSync(join(licenses, 'QPDF-LICENSE.txt'), join(notices, 'QPDF-LICENSE.txt'));
  if (platform === 'linux') cpSync(join(licenses, 'linux'), notices, { recursive: true });
  else for (const name of ['libjpeg-turbo-README.ijg', 'libjpeg-turbo-LICENSE.md']) {
    cpSync(join(licenses, name), join(notices, name));
  }
  if (platform === 'darwin') for (const name of ['OpenSSL-LICENSE.txt', 'THIRD-PARTY-NOTICES.txt']) {
    cpSync(join(licenses, name), join(notices, name));
  }
}

async function fetchArchive(filename) {
  const url = `https://github.com/qpdf/qpdf/releases/download/v${qpdfVersion}/${filename}`;
  const response = await fetch(url, { signal: AbortSignal.timeout(60_000) });
  if (!response.ok) throw new Error(`qpdf 下载失败 HTTP ${response.status} ${url}`);
  return Buffer.from(await response.arrayBuffer());
}
