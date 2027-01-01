"""The rules the importers read, from the workbook he edits himself.

His instruction, 1 January: nothing that is data may live in the code. A rule he
can change - which brands the dashboard carries, the smallest order a brand
counts, how many quality attributes a queue has, which workbook tabs are outbound
and under which COMP_TYPEID, which tab holds each brand's own figures, which
queues the page shows, which Target Type each queue counts, the order status and
the source name - lives in his own workbook, because some of them differ from
month to month.

Where they are read from is decided in rules_file: the Rules tab of the Raw Data
workbook the pull is importing when it carries one, and KFG-Rules.xlsx in the same
Drive folder when it does not.

There are no fallback values here any more. A rule neither place carries is
named, and the pull stops with that sentence instead of using a number of its own:
a figure nobody gave is not a figure.
"""
import rules_file

RULES = rules_file.RULES


class RuleMissing(SystemExit):
    """A rule his file does not carry. The message is the whole point: it names
    the rule and the file, so the fix is one row in a workbook he already owns."""

    def __init__(self, what):
        SystemExit.__init__(
            self,
            'No rule carries a value for %s. The pull reads his rules from %s. Add that row '
            '(columns Rule / Item / Value) there and run again; the pull will not use a value of its own.'
            % (what, rules_file.source_line()))


def _rules(rules):
    return rules_file.load() if rules is None else rules


def brands(rules=None):
    """The brands the dashboard carries, in the order he reads them."""
    got = _rules(rules).get('brands')
    if got:
        return [str(b).strip() for b in got if str(b).strip()]
    raise RuleMissing('brands')


def queues(rules=None):
    got = _rules(rules).get('queues')
    if got:
        return [str(q).strip() for q in got if str(q).strip()]
    raise RuleMissing('queues')


def client_hide(rules=None):
    """Queues his client quality table does not show. Empty is a real answer."""
    return [str(q).strip() for q in (_rules(rules).get('client_hide') or []) if str(q).strip()]


def ob_minimum(rules=None, brand=None):
    """The smallest order the outbound card counts for that brand."""
    got = _rules(rules).get('ob_minimum') or {}
    try:
        if brand in got:
            return float(got[brand])
    except (TypeError, ValueError):
        pass
    raise RuleMissing('the smallest order for %s (Rule ob_minimum, Item %s)' % (brand, brand))


def attr_count(rules=None, queue=None):
    """How many quality attributes that queue carries, for the NC denominator."""
    got = _rules(rules).get('qa_attr') or {}
    try:
        if queue in got:
            return int(got[queue])
    except (TypeError, ValueError):
        pass
    raise RuleMissing('the attribute count for %s (Rule qa_attr, Item %s)' % (queue, queue))


def ob_tabs(rules=None):
    """Which workbook tabs are outbound, and the COMP_TYPEID each one counts."""
    got = _rules(rules).get('ob_tabs')
    out = []
    if isinstance(got, list):
        for item in got:
            try:
                brand, tab, comp = item
                if comp is None:
                    raise RuleMissing('the COMP_TYPEID for the outbound tab %s (Rule ob_tabs, Detail column)' % tab)
                out.append((str(brand).strip(), str(tab).strip(), int(comp)))
            except (TypeError, ValueError):
                continue
    if out:
        return out
    raise RuleMissing('which workbook tabs are outbound (Rule ob_tabs)')


def brand_tabs(rules=None):
    """Which workbook tab holds each brand's own figures."""
    got = _rules(rules).get('brand_tabs') or {}
    out = {}
    for code, tab in got.items():
        if str(code).strip() and str(tab).strip():
            out[str(code).strip()] = str(tab)
    if out:
        return out
    raise RuleMissing("which workbook tab holds each brand's own figures (Rule brand_tabs)")


def target_type(rules=None):
    got = _rules(rules).get('target_type') or {}
    out = {}
    for q, tt in got.items():
        if str(q).strip() and str(tt).strip():
            out[str(q).strip()] = str(tt).strip()
    if out:
        return out
    raise RuleMissing('which Target Type each queue counts on the team side (Rule target_type)')


def order_status(rules=None):
    """Which ORDERSTATUS counts as a sale."""
    got = str(_rules(rules).get('order_status') or '').strip()
    if got:
        return got.casefold()
    raise RuleMissing('which order status counts as a sale (Rule order_status)')


def source_name(rules=None):
    """Which SRC_NAME counts as one of his outbound calls."""
    got = str(_rules(rules).get('source_name') or '').strip()
    if got:
        return got
    raise RuleMissing('which source name counts as an outbound call (Rule source_name)')


def from_workbook(wb=None):
    """The rules in hand. The argument stays only so call sites read the same: the
    rules are read from the workbook the pull is importing (its Rules tab) or from
    KFG-Rules.xlsx, never from the workbook object passed here."""
    return rules_file.load()


def source():
    """Where this run's rules came from: the tab in his workbook, or the file."""
    rules_file.load()
    return rules_file.source()


def source_line():
    """The same, as one sentence a person reads. Never loads anything itself, so a
    caller that has already failed to read the rules can still say where it looked."""
    return rules_file.source_line()


def missing(rules=None):
    return rules_file.missing(_rules(rules))


def unused(rules=None):
    """What the rules file did not carry, so a job can say it out loud."""
    return missing(rules)
