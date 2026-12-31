"""The rules that used to be typed into the importers, read from his Targets tab.

His instruction, 31 December: nothing that is data may live in the code. A rule he
can change - which brands the dashboard carries, the smallest order a brand counts,
how many quality attributes a queue has, which workbook tabs are outbound and under
which COMP_TYPEID - belongs in the Targets tab where he can change it, not in a
Python literal.

Every reader here takes the rules the Targets tab published and falls back to the
value the code used before, so a tab that says nothing changes nothing. That
fallback is the only reason these numbers are still in the file, and
rules_test.py prints which ones the tab did not carry.
"""
import tabname

tabname.install()


# The values the importers have always used. Kept here, in one place, so a
# fallback is visible and so a test can prove the defaults still produce exactly
# the numbers the dashboard shows today.
DEFAULT_BRANDS = ['BK', 'KB&FF', 'PH', 'SW', 'TB', 'APB']
DEFAULT_OB_MINIMUM = {'PH': 6.5, 'BK': 4.5, 'SW': 4.0, 'TB': 3.5, 'KB': 3.0}
DEFAULT_ATTR = {'IB AR': 9, 'IB EN': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3}
DEFAULT_STATUS = 'closed'
DEFAULT_SOURCE = 'Call Center (Default)'
DEFAULT_OB_TABS = [('PH', 'PH OB', 190), ('BK', 'BK OB', 190), ('KB', 'KB OB', 207),
                   ('TB', 'TB OB', 190), ('SW', 'Sub OB', 190)]
# The brand's own detail tab in the workbook, where the GCA and order figures live.
# The tab's name is his, not ours, so the pair is a rule he can change: "Brand tab
# PH | Pizza Hut" in the Targets tab. Until his tab carries it, this is the pair
# the code has always used.
DEFAULT_BRAND_TABS = {'PH': 'Pizza Hut', 'BK': 'Burger King', 'SW': 'Subway',
                      'TB': 'Taco Bell', 'KB&FF': 'Kababji & FleyFley ', 'APB': 'APB'}


def brands(rules):
    """The brands the dashboard carries, in the order he reads them."""
    got = (rules or {}).get('brands')
    if isinstance(got, list) and got:
        return [str(b).strip() for b in got if str(b).strip()]
    return list(DEFAULT_BRANDS)


def ob_minimum(rules, brand):
    """The smallest order the outbound card counts for that brand."""
    got = (rules or {}).get('ob_minimum') or {}
    try:
        if brand in got:
            return float(got[brand])
    except (TypeError, ValueError):
        pass
    return DEFAULT_OB_MINIMUM.get(brand)


def attr_count(rules, queue):
    """How many quality attributes that queue carries, for the NC denominator."""
    got = (rules or {}).get('qa_attr') or {}
    try:
        if queue in got:
            return int(got[queue])
    except (TypeError, ValueError):
        pass
    return DEFAULT_ATTR.get(queue)


def ob_tabs(rules):
    """Which workbook tabs are outbound, and the COMP_TYPEID each one counts."""
    got = (rules or {}).get('ob_tabs')
    out = []
    if isinstance(got, list):
        for item in got:
            try:
                brand, tab, comp = item
                out.append((str(brand).strip(), str(tab).strip(), int(comp)))
            except (TypeError, ValueError):
                continue
    return out or list(DEFAULT_OB_TABS)


def brand_tabs(rules):
    """Which workbook tab holds each brand's own figures."""
    got = (rules or {}).get('brand_tabs') or {}
    out = dict(DEFAULT_BRAND_TABS)
    if isinstance(got, dict):
        for code, tab in got.items():
            if str(code).strip() and str(tab).strip():
                out[str(code).strip()] = str(tab).strip()
    return out


def from_workbook(wb):
    """The rules his Targets tab publishes, read from the workbook in hand.

    Every importer that has the workbook can ask for the rules itself instead of
    carrying a copy of them, and a tab that says nothing leaves the defaults."""
    try:
        import targets as tgt
        return (tgt.read(wb) or {}).get('_rules') or {}
    except Exception:
        return {}


# The queues his quality page shows, in his order, and which Target Type each one
# counts on the team side. Both are rules he can change: a Targets row "Queues |"
# and a row "Target type WhatsApp | manual program level". Until his tab carries
# them these are the values the page has always shown.
DEFAULT_QUEUES = ['IB AR', 'IB EN', 'CDM', 'OB Sales', 'Survey', 'WhatsApp']
DEFAULT_TARGET_TYPE = {'IB AR': 'manual program level', 'WhatsApp': 'manual program level',
                       'OB Sales': 'manual agent level', 'Survey': 'manual agent level',
                       'CDM': 'manual agent level'}


def queues(rules):
    got = (rules or {}).get('queues')
    if isinstance(got, list) and got:
        return [str(q).strip() for q in got if str(q).strip()]
    return list(DEFAULT_QUEUES)


def target_type(rules):
    got = (rules or {}).get('target_type') or {}
    out = dict(DEFAULT_TARGET_TYPE)
    if isinstance(got, dict):
        for q, tt in got.items():
            if str(q).strip() and str(tt).strip():
                out[str(q).strip()] = str(tt).strip()
    return out


def order_status(rules):
    """Which ORDERSTATUS counts as a sale. His rule, from the Targets tab."""
    got = str((rules or {}).get('order_status') or '').strip()
    return got.casefold() if got else DEFAULT_STATUS


def source_name(rules):
    """Which SRC_NAME counts as one of his outbound calls."""
    got = str((rules or {}).get('source_name') or '').strip()
    return got if got else DEFAULT_SOURCE


def unused(rules):
    """What the tab did not carry, so the pull can say it out loud."""
    rules = rules or {}
    out = []
    if not rules.get('brands'):
        out.append('brands')
    if not rules.get('ob_minimum'):
        out.append('OB minimum')
    if not rules.get('qa_attr'):
        out.append('QA attribute counts')
    if not rules.get('ob_tabs'):
        out.append('OB tabs')
    if not rules.get('brand_tabs'):
        out.append('brand tabs')
    if not rules.get('queues'):
        out.append('queues')
    if not rules.get('target_type'):
        out.append('target types')
    return out
