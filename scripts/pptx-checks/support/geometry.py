# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""DrawingML positions in EMUs. Ancestors run from the nearest group to the root."""
import math


def subtract(p, q):
    return [p[0]-q[0], p[1]-q[1]]


def add(p, q):
    return [p[0]+q[0], p[1]+q[1]]


def rotate(p, center, angle):
    r = math.radians(angle)
    c, s = math.cos(r), math.sin(r)
    x, y = subtract(p, center)
    return add(center, [c*x-s*y, s*x+c*y])


def read_box(xfrm, namespace='*'):
    result = {}
    for key in ('off', 'ext', 'chOff', 'chExt'):
        pair = xfrm.find('{' + namespace + '}' + key)
        if pair is not None:
            axes = ('cx', 'cy') if key in ('ext', 'chExt') else ('x', 'y')
            result[key] = [int(pair.get(axis)) for axis in axes]
    return dict(result, rot=int(xfrm.get('rot', 0)), h=xfrm.get('flipH') in ('1', 'true'),
                v=xfrm.get('flipV') in ('1', 'true'))


def transform(box, group=False):
    off, size = box['off'], box['ext']
    result = dict(off=off, size=size, rotation=box['rot']/60000, flip=[box['h'], box['v']],
                  center=add(off, [v/2 for v in size]))
    if group:
        result.update(childOff=box['chOff'], childSize=box['chExt'])
        assert all(v > 0 for v in result['childSize']), 'Degenerate group transform'
    return result


def apply(t, point, *, from_child):
    if from_child:
        point = add(t['off'], [(point[i]-t['childOff'][i])*t['size'][i]/t['childSize'][i] for i in (0,1)])
    reflected = [2*t['center'][i]-point[i] if t['flip'][i] else point[i] for i in (0,1)]
    return rotate(reflected, t['center'], t['rotation'])


def project(t, ancestors, position):
    point = apply(t, position, from_child=False)
    for parent in ancestors:
        point = apply(parent, point, from_child=True)
    return point
