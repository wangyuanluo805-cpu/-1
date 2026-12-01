#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Python 侧地址解析器：与 static/js/region_mixin.js 的 parseAddress 同口径。
三级（省+市+区）全命中才算成功，剩余串进 street；任一缺失返回 ('','','',addr)，绝不猜。
region_data.json 由 region_mixin.js 的 _regionData 一次性抽取，本模块只读它。"""
import json
import os

_DATA = None


def _data_path():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), 'region_data.json')


def _load():
    global _DATA
    if _DATA is None:
        with open(_data_path(), encoding='utf-8') as f:
            _DATA = json.load(f)
    return _DATA


def parse_region(addr):
    """返回 (province, city, district, street)。三级全命中→拆分；否则 ('','','',addr)。"""
    addr = (addr or '').strip()
    if not addr:
        return ('', '', '', '')
    region = _load()
    for prov, cities in region.items():
        if prov not in addr:
            continue
        for city, d in cities.items():
            if city not in addr:
                continue
            dsts = d if isinstance(d, list) else list(d.keys())
            hit = None
            for dist in dsts:
                if dist in addr:
                    idx = addr.index(dist) + len(dist)
                    hit = (prov, city, dist, addr[idx:].strip())
            if hit:
                return hit
    return ('', '', '', addr)


def build_region_json(region_js_path, out_path):
    """从 region_mixin.js 抽取 _regionData 花括号块并落成 json（只读源文件）。"""
    with open(region_js_path, encoding='utf-8') as f:
        txt = f.read()
    i = txt.index('_regionData:')
    j = txt.index('{', i)
    depth = 0
    end = None
    for k in range(j, len(txt)):
        c = txt[k]
        if c == '{':
            depth += 1
        elif c == '}':
            depth -= 1
            if depth == 0:
                end = k
                break
    if end is None:
        raise ValueError('_regionData 花括号未闭合')
    data = json.loads(txt[j:end + 1])
    with open(out_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, separators=(',', ':'))
    return len(data)


if __name__ == '__main__':
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    js = os.path.join(base, 'static', 'js', 'region_mixin.js')
    out = _data_path()
    n = build_region_json(js, out)
    print('region_data.json provinces=%d out=%s' % (n, out))
