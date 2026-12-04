import {createHash} from 'node:crypto';
import {cpSync,existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {unzipSync} from 'fflate';

const version='12.4.2';
const targets={
  arm64:{asset:'arm64',sha256:'62e46987a30ea167cbc530ccb22690aec3d8c812ed09979a941bcee92e504b79'},
  x64:{asset:'x86_64',sha256:'dd3b01f4414d198529bb0f13bba59c2f016a328bb3506695087a96fb80fc1481'},
};

/**
 * Copies the official portable macOS distribution from the local cache.
 * Digests match https://github.com/qpdf/qpdf/releases/tag/v12.4.2.
 */
export function stageMacQpdf(root,programRoot,arch,sign) {
  const target=targets[arch];
  if (!target) return;
  const filename='qpdf-'+version+'-bin-macos-'+target.asset+'.zip';
  const path=join(root,'dist','vendor','qpdf',filename);
  if (!existsSync(path)) return;
  const archive=readFileSync(path);
  if (createHash('sha256').update(archive).digest('hex')!==target.sha256) throw new Error('QPDF archive integrity check failed');
  const wanted={
    'bin/qpdf':'bin/qpdf',
    'lib/libqpdf.30.4.2.dylib':'lib/libqpdf.30.dylib',
  };
  const files=unzipSync(archive,{filter:file=>Object.hasOwn(wanted,file.name)});
  const destination=join(programRoot,'node_modules','@mokrew','sand.process','qpdf');
  mkdirSync(join(destination,'bin'),{recursive:true});
  mkdirSync(join(destination,'lib'),{recursive:true});
  for (const [original,target] of Object.entries(wanted)) {
    if (!files[original]?.byteLength) throw new Error('Missing file in official QPDF bundle: '+original);
    writeFileSync(join(destination,target),files[original],{mode:0o755});
  }
  cpSync(fileURLToPath(new URL('./qpdf-licenses',import.meta.url)),join(destination,'licenses'),{recursive:true});
  sign(join(destination,'lib','libqpdf.30.dylib'));
  sign(join(destination,'bin','qpdf'));
}
