"""His workbook's tab names, matched the way a person reads them.

The tabs are written by hand, so a name can carry a stray space on the end: the
sheet he calls "Kababji & FleyFley" is stored as "Kababji & FleyFley " with a
space after it. A lookup on the exact text then misses a tab that is right
there, and a whole run stops over one character nobody can see.

Every lookup goes through here. An exact name wins; otherwise the ends are
trimmed and the case is ignored on both sides. Nothing is guessed: a name that
matches no tab is still missing, and two tabs that both match after trimming is
an error rather than a pick.
"""
import openpyxl


def sheet(wb, want):
    """The workbook's own name for the tab called `want`, or None."""
    if want is None:
        return None
    want = str(want)
    names = list(getattr(wb, 'sheetnames', []) or [])
    if want in names:
        return want
    key = want.strip().casefold()
    if not key:
        return None
    hits = [n for n in names if str(n).strip().casefold() == key]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise KeyError('two tabs match %r once trimmed: %s'
                       % (want, ', '.join(repr(h) for h in hits)))
    return None


def at(wb, want):
    """The worksheet called `want`, matched the way a person reads the name."""
    got = sheet(wb, want)
    if got is None:
        raise KeyError('Worksheet %s does not exist.' % want)
    return wb[got]


def has(wb, want):
    """Whether the workbook carries the tab called `want`."""
    try:
        return sheet(wb, want) is not None
    except KeyError:
        return False


def install():
    """Make every wb[name] in this process read the name the way a person does.

    One install covers every importer, including the tabs named from his own
    Targets tab, without each script having to remember to be careful.
    """
    cls = openpyxl.workbook.workbook.Workbook
    if getattr(cls, '_kfg_tabname', False):
        return
    orig = cls.__getitem__

    def __getitem__(self, key):
        try:
            return orig(self, key)
        except KeyError:
            got = sheet(self, key)
            if got is None or got == key:
                raise
            return orig(self, got)

    cls.__getitem__ = __getitem__
    cls._kfg_tabname = True
