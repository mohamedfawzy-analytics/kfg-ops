"""The rules that used to be typed into the importers now come from his Targets tab.

This proves three things:
  1. a Targets tab that says nothing leaves every rule exactly as it is today,
     which is the only reason the dashboard numbers cannot move;
  2. a tab that does name a rule is read, in the spelling a person writes;
  3. the fallbacks in pull/rules.py still equal the values the importers used
     before the sweep, pinned here by hand.
"""
import os
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import targets
import rules

TODAY = {
    'brands': ['BK', 'KB&FF', 'PH', 'SW', 'TB', 'APB'],
    'ob_minimum': {'PH': 6.5, 'BK': 4.5, 'SW': 4.0, 'TB': 3.5, 'KB': 3.0},
    'qa_attr': {'IB AR': 9, 'IB EN': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3},
    'ob_tabs': [('PH', 'PH OB', 190), ('BK', 'BK OB', 190), ('KB', 'KB OB', 207),
                ('TB', 'TB OB', 190), ('SW', 'Sub OB', 190)],
}


def sheet(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Targets'
    ws.append(['Metric', 'Target'])
    for r in rows:
        ws.append(list(r))
    return wb


def main():
    fails = []

    def want(cond, msg):
        if not cond:
            fails.append(msg)

    # 1. the fallbacks are still exactly today's values
    want(rules.brands({}) == TODAY['brands'], 'the brand fallback moved')
    want(rules.ob_tabs({}) == TODAY['ob_tabs'], 'the outbound tab fallback moved')
    for b, v in TODAY['ob_minimum'].items():
        want(rules.ob_minimum({}, b) == v, 'the %s minimum fallback moved' % b)
    for q, v in TODAY['qa_attr'].items():
        want(rules.attr_count({}, q) == v, 'the %s attribute count fallback moved' % q)

    # 2. a tab that says nothing changes nothing
    wb = sheet([('AHT', 150), ('GCA', 100), ('Adherence', 95)])
    got = targets.read(wb)
    # a tab that says nothing still publishes the approved values, so the page never
    # has to carry a list of its own; what it did not name is marked as not from it
    r0 = got.get('_rules') or {}
    want(r0.get('brands') == list(rules.DEFAULT_BRANDS), 'the approved brand list was not published: %r' % (r0.get('brands'),))
    want(r0.get('queues') == rules.DEFAULT_QUEUES, 'the approved queue list was not published: %r' % (r0.get('queues'),))
    want((r0.get('qa_attr') or {}).get('OB Sales') == 4, 'the approved attribute counts were not published: %r' % (r0.get('qa_attr'),))
    want(r0.get('from_tab') == [], 'a tab with no rules named rules: %r' % (r0.get('from_tab'),))
    want(got['aht'] == 150 and got['gca'] == 100 and got['adherence'] == 95, 'the card targets did not read')

    # 3. a tab that names the rules is read, and read the way he writes them
    wb = sheet([
        ('AHT', 150),
        ('Brands', 'BK, KB & FF, PH, SW, TB, APB'),
        ('OB minimum PH', 7),
        ('OB minimum bk', '5.5'),
        ('QA NC Attribute IB', 9),
        ('QA NC Attribute WhatsApp', 2),
        ('OB tab PH', 'PH OB|190'),
        ('OB tab KB', 'KB OB 207'),
    ])
    got = targets.read(wb)
    r = got.get('_rules') or {}
    want(r.get('brands') == ['BK', 'KB & FF', 'PH', 'SW', 'TB', 'APB'], 'the brand list did not read: %r' % (r.get('brands'),))
    want((r.get('ob_minimum') or {}).get('PH') == 7.0, 'the PH minimum did not read')
    want((r.get('ob_minimum') or {}).get('BK') == 5.5, 'a lowercase brand minimum did not read')
    want((r.get('qa_attr') or {}).get('IB') == 9, 'the IB attribute count did not read')
    want((r.get('qa_attr') or {}).get('WhatsApp') == 2, 'the WhatsApp attribute count did not read')
    tabs = r.get('ob_tabs') or []
    want(['PH', 'PH OB', 190] in tabs, 'the PH outbound tab did not read: %r' % (tabs,))
    want(['KB', 'KB OB', 207] in tabs, 'the KB outbound tab with a space did not read: %r' % (tabs,))
    want(rules.brands(r) == ['BK', 'KB & FF', 'PH', 'SW', 'TB', 'APB'], 'the read brand list was not used')
    want(rules.ob_minimum(r, 'PH') == 7.0, 'the read minimum was not used')
    want(rules.ob_tabs(r)[0] == ('PH', 'PH OB', 190), 'the read tabs were not used')

    if fails:
        print('FAIL')
        for f in fails:
            print('  - ' + f)
        sys.exit(1)
    print('PASS  rules read from the Targets tab, fallbacks unchanged')


if __name__ == '__main__':
    main()
