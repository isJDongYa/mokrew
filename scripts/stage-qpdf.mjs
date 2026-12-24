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
  win32: { variant: 'mingw64', sha256: '773d2fa0c7d161e2271430734338e560a07b25d0edf11ceee8e53de435012766' },
};
export const windowsQpdfFiles = ['qpdf.exe','qpdf30.dll','libgcc_s_seh-1.dll','libstdc++-6.dll','libwinpthread-1.dll'];
const portableFiles = {
  win32: Object.fromEntries(windowsQpdfFiles.map(name=>[`qpdf-${qpdfVersion}-mingw64/bin/${name}`,name])),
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
  const destination = name => Object.hasOwn(portable,name) ? portable[name] : undefined;
  const files = unzipSync(archive, { filter: file => Boolean(destination(file.name)) });
  const required = Object.values(portable);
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
  if (platform === 'win32') {
    const thirdParty = fileURLToPath(new URL('../LICENSES/third-party/', import.meta.url));
    for (const path of ['runtime/win-gcc.txt','native/qpdf.txt']) cpSync(join(thirdParty,path),join(notices,path.split('/')[1]));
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

// A zero-page document cannot be linearized. Use one real page so this
// checks the same writer path as the PDF export operation.
export function smokeQpdf(executable,cwd,run,env) {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 72 72] /Resources << >> >>'];
  let pdf='%PDF-1.4\n';
  const entries=objects.map((object,i)=>{
    const offset=String(pdf.length).padStart(10,'0');
    pdf+=(i+1)+' 0 obj\n'+object+'\nendobj\n';
    return offset+' 00000 n \n';
  });
  const start=pdf.length;
  pdf+='xref\n0 4\n0000000000 65535 f \n'+entries.join('')+'trailer\n<< /Size 4 /Root 1 0 R >>\nstartxref\n'+start+'\n%%EOF\n';
  const input='样例 (1).pdf', output='线性化.pdf';
  writeFileSync(join(cwd,input),pdf);
  const check = args=>run(executable,args,{cwd,timeout:20_000,env});
  check([input,'--linearize',output]);
  check(['--check-linearization',output]);
  check([input,'--encrypt','reader','owner','256','--','encrypted.pdf']);
  check(['--password=reader','--check','encrypted.pdf']);
  check(['--empty','--pages',input,'1',output,'1','--','merged.pdf']);
  check(['merged.pdf','--split-pages','split.pdf']);
  check(['--check','split-2.pdf']);
}
