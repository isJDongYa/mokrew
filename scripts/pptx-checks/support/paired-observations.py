# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Recompute extension, relationship, text and playback evidence for closed control pairs."""
from collections import Counter, defaultdict
from gzip import decompress
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from paired_packages import compare_record as compare, digest, dump, guard, read_package
import paired_extensions as extensions
import paired_opc as opc
import paired_text as text
import paired_playback as playback

PINNED = {
    'manifest': '67ad9ade50f55b289960ccca25685797fda6889eff699ec28599b355500ff409',
    'extensions': '54a3d2db58636ecb0c13ce663403484a58cd4b5f790c58edbd1d466f32480905',
    'opc': 'fb374f6083bd968837634a751790cc7361129740a10f2c7bfafc586f6c0e3337',
    'text': '0995eff04a0b17e748843a3472470ca77ff4d765cce4a069e31c51d71ec82b83',
    'playback': '2f6ac0f6349524d01fc185736f8fc989d71d6dbb443acd35bfd4a342a4414c3e',
}
SIDES = ('source', 'result')


def references(directory):
    refs = {}
    for area, expected in PINNED.items():
        suffix = '.json' if area == 'manifest' else '.json.gz'
        raw = (directory / (area + suffix)).read_bytes()
        guard(digest(raw) == expected, 'Unexpected reference ' + area)
        refs[area] = json.loads(raw if area == 'manifest' else decompress(raw))
    guard(len(refs['manifest']) == 94, 'Expected all control pairs')
    for key, prop, collection in [('extensions', 'inputsHash', 'cases'), ('opc', 'inputs', 'cases'),
                                  ('text', 'manifestSha256', 'pairs'), ('playback', 'controls', 'files')]:
        guard(refs[key][prop] == PINNED['manifest'], key + ' manifest')
        guard(refs[key][collection].keys() == refs['manifest'].keys(), key + ' coverage')
    guard(refs['opc']['scopes'] == PINNED['extensions'], 'Wrong OPC scope mapping')
    guard(refs['playback']['mapping'] == PINNED['text'], 'Wrong playback correspondence')
    return refs


def text_pair(packages, manifest, reference, totals):
    nodes, result = [], {}
    for side in SIDES:
        package = packages[side]
        record = manifest[side]
        node = text.snapshot(package)
        nodes.append(node)
        slides = [(s['id'], s['show']) for s in record['slides']]
        guard([(n['key'], n['show']) for n in node['children']] == slides, 'Page identity or visibility')
        # Paths in the historical report are descriptive. Inputs are opened by digest only.
        result[side] = dict(path=reference[side]['path'], sha256=package.digest, counts=text.census(node),
                            excluded=node['excluded'])
    stats = result['stats'] = defaultdict(Counter)
    result['tree'] = text.compare(*nodes, 'locked-pair', stats)
    for kind, counts in stats.items():
        for side in SIDES:
            guard(counts['paired'] + counts[side + 'Only'] == result[side]['counts'][kind], 'Text census ' + kind)
        totals[kind].update(counts)
    return result


def playback_pair(packages, manifest, mapping, counts):
    result = {}
    for side in SIDES:
        observed = playback.snapshot(packages[side], mapping, side, manifest[side])
        observed.update(path=mapping[side]['path'], sha256=packages[side].digest)
        playback.tally(counts[side], observed)
        targets = [[sum(len(t['nodes']) for t in page['timing']),
                    sum(item['kind'] == 'spTgt' for t in page['timing'] for item in t['targets'])]
                   for page in observed['pages']]
        guard(targets == [s['timing'] for s in manifest[side]['slides']], 'Timing census ' + side)
        result[side] = observed
    result['difference'] = playback.difference(result['source'], result['result'])
    return result


def main(directory, fixtures, output):
    refs = references(directory)
    text.self_check()
    text_counts, graph_counts = defaultdict(Counter), defaultdict(Counter)
    play_counts = {side: Counter() for side in SIDES}
    scopes, records = {}, {}
    for code, case in sorted(refs['manifest'].items()):
        reference = refs['extensions']['cases'][code]
        relative = reference['fixture']
        source = (fixtures / relative).resolve()
        guard(source.is_relative_to(fixtures.resolve()) and source.name == case['name'], code + ' fixture')
        paths = {'source': source, 'result': directory / (case['result']['sha256'] + '.pptx')}
        packages = {side: read_package(path, case[side]['sha256']) for side, path in paths.items()}
        (first, left), (last, right) = [opc.inspect_package(packages[side], case[side]) for side in SIDES]
        scope = scopes[code] = extensions.compare(first, last)
        scope['fixture'] = relative
        record = records[code] = dict(fixture=relative)
        record['extensions'] = compare(code + ' extensions', scope, reference)
        index, graph = opc.compare(left, right)
        graph.update(fixture=relative, byDigest=opc.coincidences(left, right))
        record['opc'] = compare(code + ' OPC', graph, refs['opc']['cases'][code])
        compare(code + ' relationship index', index, refs['opc']['index'][code])
        for name, row in index.items():
            graph_counts[name].update(row)
        mapping = text_pair(packages, case, refs['text']['pairs'][code], text_counts)
        record['text'] = compare(code + ' text', mapping, refs['text']['pairs'][code])
        timeline = playback_pair(packages, case, mapping, play_counts)
        record['playback'] = compare(code + ' playback', timeline, refs['playback']['files'][code])
        for side, path in paths.items():
            guard(digest(path.read_bytes()) == packages[side].digest, code + ' source changed')
    overview = dict(files=len(scopes), pages=sum(len(row['pageComparison']) for row in scopes.values()),
                    parts=sum(len(row[side]['scopes']) for row in scopes.values() for side in SIDES),
                    categories=extensions.summarize(scopes))
    guard(overview['pages'] == 519, 'Incomplete slide coverage')
    compare('extension summary', overview, refs['extensions']['summary'])
    compare('extension index', extensions.review_index(scopes), refs['extensions']['index'])
    compare('OPC summary', graph_counts, refs['opc']['totals'])
    compare('text totals', text_counts, refs['text']['totals'])
    formats = compare('style declarations', text.FORMATS, refs['text']['declarations'])
    compare('playback totals', play_counts, refs['playback']['counts'])
    result = dict(controls=PINNED, records=records, extensions=overview, opc=graph_counts, text=text_counts,
                  styles=len(text.FORMATS), styleDigest=formats, playback=play_counts)
    output.write_bytes(dump(result))
    compare('report readback', json.loads(output.read_bytes()), json.loads(dump(result)))
    print('Compared', len(records), 'closed pairs and', overview['pages'], 'pages')


if __name__ == '__main__':
    main(*map(Path, sys.argv[1:]))
