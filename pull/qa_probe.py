"""Read-only probe: run the QA importer's own reader and report what it keeps."""
import collections
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.environ.setdefault('KFG_XL', '/tmp/KFG.xlsx')
import qa_import

per, meta = qa_import.read()
blocks, attr, skipped = meta
print('blocks:')
for b in blocks:
    print('  ', b)
print('rows skipped for Title not QA:', skipped)
print('attribute counts:', attr)
by = collections.defaultdict(int)
for (d, side, q, login), c in per.items():
    by[(side, q)] += c['calls']
for k in sorted(by):
    print('  %-5s %-10s calls %d' % (k[0], k[1], by[k]))
print('team total calls', sum(v for k, v in by.items() if k[0] == 'team'))
print('kfg total calls', sum(v for k, v in by.items() if k[0] == 'kfg'))
