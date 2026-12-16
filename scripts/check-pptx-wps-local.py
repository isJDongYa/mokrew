#!/usr/bin/env python3
"""Opt-in macOS WPS controls. Never launched by CI or the general desktop suite.

MOKREW_TEST1_DIR=/path/to/test1 python3 scripts/check-pptx-wps-local.py \
  tmp/wps-check P050=pptx-05-hidden-slides-and-notes.pptx

Supply a new output directory and one or more ID=relative-path pairs. The source
root is test1/__echoink_document_fixtures__/pptx. Use a dedicated foreground
slot. No external links are activated. Any unrecognized dialog ends the run.
"""
import argparse
import fcntl
import hashlib
import json
import os
import plistlib
from pathlib import Path
import re
import runpy
import secrets
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from zipfile import is_zipfile

scripts = Path(__file__).resolve().parent
support = scripts / 'pptx-wps-local'


def installed_version():
    folder = Path('/Applications/wpsoffice.app/Contents')
    metadata = plistlib.loads((folder / 'Info.plist').read_bytes())
    binary = folder / 'MacOS' / metadata['CFBundleExecutable']
    info = binary.stat()
    return {'version': metadata['CFBundleShortVersionString'], 'build': metadata['CFBundleVersion'],
            'binaryInode': info.st_ino, 'binaryChangeNs': info.st_ctime_ns}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def save(path, value):
    tmp = path.with_suffix('.partial')
    tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf8')
    tmp.replace(path)


def alive(pid):
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    return True


def stop(*_):
    raise KeyboardInterrupt()


class Stage:
    def __init__(self, dest, label, output, pending):
        self.dest = dest
        self.name = label
        self.output = output
        self.pending = pending
        self.token = dest / 'running.json'
        self.record = {}
        self.editor = label + '.pptx'
        self.saved = output + '.pptx'

    def native(self, action):
        return subprocess.check_output(
            [self.dest.parent / 'instance', action, self.name, self.output],
            cwd=self.dest, text=True, timeout=25,
        )

    def status(self):
        state = json.loads(self.native('status'))
        if state['pid'] != self.record['pid']:
            raise RuntimeError('Launch record changed')
        return state

    def screenshot(self, label):
        state = self.status()
        windows = state['windows']
        if not state['active'] or not any(w['type'] in (self.editor, self.saved) for w in windows):
            raise RuntimeError('The designated WPS window is not in front')
        front = windows[0]
        expected = self.saved if label == 'saved' else self.editor
        if label != 'failure' and front['type'] != expected:
            raise RuntimeError('Unexpected dialog')
        shot = self.dest / (self.name + '-' + label + '.png')
        subprocess.run(['/usr/sbin/screencapture', '-o', '-x', '-l' + str(front['id']), shot],
                       check=True, timeout=6)
        self.record.setdefault('shots', {})[label] = sha(shot)

    def wait(self, target, timeout=17):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            state = self.status()
            titles = [w['type'] for w in state['windows']]
            if self.editor in titles or self.saved in titles:
                if not state['active']:
                    self.native('focus')
                elif target == 'folder' and titles[:3] == ['dialog', 'save', self.editor]:
                    return
                elif target == 'save' and titles[:2] == ['save', self.editor]:
                    return
                elif target in (self.editor, self.saved) and titles[0] == target:
                    return
            time.sleep(0.25)
        raise TimeoutError('Expected test window: ' + target)

    def send(self, target, step):
        self.wait(target)
        subprocess.run(['/usr/bin/osascript', support / 'SaveAs.applescript', str(self.record['pid']),
                        self.editor, step, self.output, self.dest], check=True, timeout=10)

    def save_as(self):
        target = self.dest / self.saved
        if target.exists():
            raise FileExistsError(target)
        self.send(self.editor, 'open')
        self.wait('save')
        time.sleep(0.5)
        self.send('save', 'name')
        self.send('folder', 'directory')
        time.sleep(0.8)
        if target.exists():
            raise FileExistsError(target)
        self.send('save', 'submit')
        self.wait(self.saved)
        if not target.is_file() or not is_zipfile(target):
            raise RuntimeError('No complete PPTX was written to the selected location')
        self.screenshot('saved')

    def finish(self):
        if not self.token.exists():
            return
        launch = json.loads(self.token.read_text())
        if launch['file'] != self.editor or not launch['new']:
            raise RuntimeError('Unexpected process identity. No further launches')
        self.native('quit')
        if alive(launch['pid']):
            raise RuntimeError('The test PID is still present. No further launches')
        self.record.update(launch, quit=True, end=time.time(), installedAfter=installed_version())
        save(self.dest / (self.name + '-session.json'), self.record)
        self.token.unlink()
        self.pending.unlink()

    def run(self, write):
        if self.token.exists() or self.pending.exists():
            raise RuntimeError('Previous test is still pending')
        before = installed_version()
        save(self.pending, {'token': str(self.token)})
        try:
            # Do not interrupt the interval between launch and recording the PID.
            with defer_signals():
                self.native('open')
            self.record = json.loads(self.token.read_text())
            self.record['installedBefore'] = before
            print('opened', self.editor, self.record['pid'], flush=True)
            self.wait(self.editor)
            time.sleep(0.7)
            self.screenshot('editor')
            if write:
                self.save_as()
        except BaseException as error:
            failure = {'message': str(error), 'session': self.record}
            try:
                failure['state'] = self.status()
                self.screenshot('failure')
            except Exception as report_error:
                failure['inspection'] = str(report_error)
            save(self.dest / (self.name + '-failure.json'), failure)
            raise
        finally:
            with defer_signals():
                self.finish()
            if self.record.get('quit'):
                print('exited', self.record['pid'], flush=True)
        if before != self.record['installedAfter']:
            raise RuntimeError('WPS changed during the test. Keep the partial trace separate.')
        return self.record


class defer_signals:
    def __enter__(self):
        self.old = signal.pthread_sigmask(signal.SIG_BLOCK, [signal.SIGTERM, signal.SIGHUP, signal.SIGINT])

    def __exit__(self, *_):
        signal.pthread_sigmask(signal.SIG_SETMASK, self.old)


def run_case(dest, case, source, pending):
    dest.mkdir()
    seed = secrets.token_hex(6)
    output = '9912' + str(secrets.randbelow(10**11))
    saved = dest / (output + '.pptx')
    row = {'input': sha(source), 'file': saved.name, 'name': source.name}
    for phase in ('close', 'save', 'verify'):
        label = 'mkwps-' + case + '-' + phase + '-' + seed
        copy = dest / (label + '.pptx')
        shutil.copyfile(saved if phase == 'verify' else source, copy)
        entry = Stage(dest, label, output if phase != 'verify' else output + '7', pending)
        row[phase] = entry.run(phase == 'save')
        if phase == 'save':
            row['output'] = sha(saved)
        expected = row['output'] if phase == 'verify' else row['input']
        if sha(copy) != expected or sha(source) != row['input']:
            raise RuntimeError('Source or unedited copy changed')
    if len({row[p]['pid'] for p in ('close','save','verify')}) != 3:
        raise RuntimeError('Could not prove separate processes')
    save(dest / 'done.json', row)
    oracle = runpy.run_path(str(scripts / 'check-pptx-wps-control-parts.py'))
    first, last = [oracle['inspect_parts'](p) for p in (source, saved)]
    save(dest / 'comparison.json', dict(source=first, result=last, compare=oracle['compare'](first,last)))
    print('checked', case, flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    parser.add_argument('cases', nargs='+')
    args = parser.parse_args()
    if sys.platform != 'darwin' or 'MOKREW_TEST1_DIR' not in os.environ:
        parser.error('macOS, WPS and MOKREW_TEST1_DIR are required')
    fixtures = (Path(os.environ['MOKREW_TEST1_DIR']) / '__echoink_document_fixtures__/pptx').resolve(strict=True)
    cases = {}
    for pair in args.cases:
        case, _, local = pair.partition('=')
        source = (fixtures / local).resolve(strict=True)
        if (not re.fullmatch(r'P[0-9]{3}', case) or case in cases or Path(local).is_absolute()
                or not source.is_relative_to(fixtures) or source.suffix.lower() != '.pptx' or not source.is_file()):
            parser.error('Use a unique Pnnn=sample.pptx inside the fixture directory')
        cases[case] = source
    output = args.output.resolve()
    if output.is_relative_to(fixtures):
        parser.error('Outputs must be separate from source fixtures')
    guard = Path(tempfile.gettempdir()) / ('mokrew-pptx-local-' + str(os.getuid()))
    guard.mkdir(exist_ok=True,mode=0o700)
    if guard.is_symlink() or guard.stat().st_uid != os.getuid() or guard.stat().st_mode & 0o077:
        raise RuntimeError('Unexpected lock directory')
    with (guard / 'lock').open('a') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        pending = guard / 'pending.json'
        if pending.exists():
            prior = Path(json.loads(pending.read_text())['token'])
            if not prior.exists() or alive(json.loads(prior.read_text())['pid']):
                raise RuntimeError('Unresolved prior launch. Inspect ' + str(prior))
            pending.unlink()
        output.mkdir(parents=True)
        subprocess.run(['swiftc',support / 'Instance.swift','-o', output / 'instance'], check=True)
        for signum in (signal.SIGTERM, signal.SIGHUP):
            signal.signal(signum, stop)
        for case, source in cases.items():
            run_case(output / case, case, source, pending)


if __name__ == '__main__':
    main()
