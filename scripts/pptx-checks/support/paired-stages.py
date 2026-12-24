# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Replay saved chart and custom-show stages by SHA-256 without running another editor."""
from gzip import decompress
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from paired_packages import compare_record, digest, dump, guard
from stage_parts import read_record
import stage_charts as charts
import stage_shows as shows

CHARTS = '8171622fbbfd4b0e6a4f7d8d36517d0f45643ed13e6caebb33d047dc1689adfb'
SHOWS = 'd8166cd1248c0d6c7ffaa27ab15f7d4385a91bd5b8c00a13dcd68abeba3ab0f3'
CONTROLS = '67ad9ade50f55b289960ccca25685797fda6889eff699ec28599b355500ff409'


def reference(directory, expected):
    raw = (directory / (expected + '.json.gz')).read_bytes()
    guard(digest(raw) == expected, 'Incorrect package observations')
    return json.loads(decompress(raw))


def location(directory, key):
    guard(len(key) == 64 and all(c in '0123456789abcdef' for c in key), 'Malformed SHA-256')
    return directory / (key + '.pptx')


def absent(states, change):
    entries = states[change['source']]['extensions']['records']['extension']
    return sorted([entries[i]['host'], entries[i]['key'], entries[i]['part']]
                  for row in change['extensions']['matches']['extension']
                  if row.get('keyAbsentInResult') for i in row['source'])


def chart_pairs(directory, controls):
    report = reference(directory, CHARTS)
    manifests = {key: read_record(directory, h) for key, h in report['manifests'].items()}
    guard(CONTROLS in report['manifests'].values() and len(manifests) == 6, 'Wrong chart references')
    records, states, changes = {}, {}, {}

    def observe(h, cell, point, bold):
        path = location(directory, h)
        actual = charts.state(path, h, code, cell, point, bold)
        proof = compare_record(code + ' state ' + h[:12], actual, report['states'][h])
        states[h] = actual
        records[h] = dict(code=code, proof=proof, tables=actual['tables'], charts=actual['charts'])
        return path

    for code in ('P046', 'P052'):
        single = code == 'P046'
        targets = [3, 4] if single else [1, 2]
        cell = '43' if single else '44'
        initial, final = ('38', '39') if single else ('42', '45')
        source = controls[code]['source']['sha256']
        saved = controls[code]['result']['sha256']
        start, control = observe(source, '42', initial, False), observe(saved, '42', initial, False)
        name = code + '-control'
        external = report['results'][name][0]['writer']
        baseline = charts.compare(states[source], states[saved], start, control, external, 'none', targets)
        changes[name] = [baseline]
        for mode, route in manifests['handoff-052.json']['routes'].items():
            if single:
                rows = manifests[mode[:2] + '-P046' + mode[2:] + '.json']['states']
                sequence = [rows['S' + str(i)] for i in range(4)]
            else:
                sequence = route['states']
            guard(len(sequence) == 4 and sequence[0]['sha256'] == source, 'Invalid initial stage')
            local_first = mode.startswith('M')
            end_text = single and local_first
            label = code + '-' + mode
            changes[label] = []
            before = start
            for i, row in enumerate(sequence[1:], 1):
                old = sequence[i-1]['sha256']
                h = row['sha256']
                path = observe(h, '44' if i == 3 and end_text else cell, final if i >= 2 else initial,
                               i == 3 and not end_text)
                native = local_first == (i % 2 == 1)
                writer = 'Mokrew' if native else external
                task = ['text', 'point', 'text' if end_text else 'bold'][i-1]
                delta = charts.compare(states[old], states[h], before, path, writer, task, targets)
                if i == (2 if local_first else 1):
                    delta['sameAbsentKeysAsControl'] = absent(states, delta) == absent(states, baseline)
                changes[label].append(delta)
                before = path
    guard(len(states) == 27 and states.keys() == report['states'].keys(), 'Incomplete chart stages')
    return records, compare_record('Chart routes', changes, report['results'])


def show_pairs(directory, controls):
    report = reference(directory, SHOWS)
    plan = read_record(directory, report['planHash'])
    case = controls['P054']
    guard(report['manifestHash'] == CONTROLS and report['plan'] == plan, 'Show plan')
    guard(plan['source'] == case['source']['sha256'] and plan['fixture'] == case['name'], 'Show source')
    records = {}

    def observe(h, wanted):
        path = location(directory, h)
        actual = shows.inspect(path, h, plan, wanted)
        proof = compare_record('Show state ' + h[:12], actual, report['states'][h])
        records[h] = dict(code='P054', proof=proof, **actual['bound']['actual'])
        return path, actual

    initial = shows.expected(plan, 0, 'S0')
    source, start = observe(plan['source'], initial)
    copy, baseline = observe(case['result']['sha256'], initial)
    external = report['control']['writer']
    no_edit = shows.compare(start, baseline, source, copy, external, 'control')
    compare_record('Show control', no_edit, report['control'])
    routes = {}
    for name, reference_route in report['routes'].items():
        save_as = name.endswith('-as')
        mode = 'saveAs' if save_as else 'inplace'
        local_first = name.startswith('M')
        index = 2 * int(local_first) + int(save_as)
        previous, before, prior = source, start, initial
        route = routes[name] = dict(steps=[], firstOutsidePlan=None)
        for i, (stage, archived) in enumerate(zip('ABC', reference_route['steps'], strict=True)):
            goal = shows.expected(plan, index, stage)
            previous_hash, current_hash = before['hash'], archived['result']
            target, after = observe(current_hash, goal)
            native = local_first == (i % 2 == 0)
            evidence = archived['receipt']
            if native:
                receipt = shows.native(directory, previous_hash, current_hash, mode, name, stage, prior, goal, evidence)
                filename = '/'.join([receipt['label'], 'desktop', 'P054', mode, stage + '.pptx'])
            else:
                receipt = shows.outside(directory, previous_hash, current_hash, mode, evidence)
                filename = receipt['label'] + '/' + receipt['output']
            writer = 'Mokrew' if native else external
            delta = shows.compare(before, after, previous, target, writer, stage)
            delta.update(receipt=receipt, file=filename)
            if delta['residual'] and route['firstOutsidePlan'] is None:
                route['firstOutsidePlan'] = [writer, stage]
            if native:
                guard(receipt['parts'] == delta['physical']['changed'], 'Changed part list')
            else:
                delta['againstNoEdit'] = shows.against_control(baseline, no_edit, after, delta)
            route['steps'].append(delta)
            previous, before, prior = target, after, goal
        if not local_first:
            route['closedReadback'] = shows.native(directory, before['hash'], before['hash'], mode, name,
                                                    'verify', prior, goal, reference_route['closedReadback'])
    guard(len(routes) == 4 and len(records) == 13 and records.keys() == report['states'].keys(), 'Incomplete show stages')
    return records, compare_record('Show routes', routes, report['routes'])


def main(directory, output):
    controls = read_record(directory, CONTROLS)
    chart, chart_proof = chart_pairs(directory, controls)
    show, show_proof = show_pairs(directory, controls)
    result = dict(charts=chart_proof, shows=show_proof, states={**chart, **show})
    guard(len(result['states']) == 40, 'Stage identity collision')
    output.write_bytes(dump(result))
    compare_record('Stage output', result, json.loads(output.read_bytes()))
    print('Verified 27 chart documents, 13 custom-show documents and 22 session receipts')


if __name__ == '__main__':
    main(*map(Path, sys.argv[1:]))
