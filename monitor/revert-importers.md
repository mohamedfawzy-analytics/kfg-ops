# Reverting the batched importers

Three files write their table in batches instead of one statement per row:
`pull/wa_import.py`, `pull/fte_import.py` and `pull/import_brand.py`. They landed
as three commits on 24 Dec 2026. If one of them has to go back, this is the whole
operation, and it is one command.

## The command

```
git revert --no-edit aa739b27 4fde1c4f 389175ca && git push origin main
```

| commit | file |
| --- | --- |
| `aa739b27` | `pull/wa_import.py` - the WhatsApp table |
| `4fde1c4f` | `pull/fte_import.py` - the Queue FTE table |
| `389175ca` | `pull/import_brand.py` - the brand and agent-brand rows |

Each revert restores that file to its 22 Dec baseline version (`ce01ebcb`). The
three commits touch different files, so the reverts cannot conflict with each
other, and they do not touch anything else.

`monitor/revert-importers.sh` runs the same command.

## If git revert will not apply

```
git checkout ce01ebcb -- pull/wa_import.py pull/fte_import.py pull/import_brand.py
git commit -m "Restore the importers that wrote one row per statement"
git push origin main
```

## What it costs, and what it does not change

Reverting makes the pull slower, not different: the batched writers and the ones
they replaced write the same rows. The figures do not move. The 25 Dec rehearsal
measured the batched pull at 188-225 s against 269 s, with the seven table hashes
and the seven snapshot hashes identical before and after.

Nothing else follows from it. The roster create path (`pull/roster_import.py`),
the page summary (`pull/page_summary.py`, `pull/page_summary` and `page-people`
rows) and the deck dispatch in `.github/workflows/pull.yml` are separate commits
and stay where they are.

## After a revert

1. Run the pull once by hand: Actions, `kfg-pull`, Run workflow, force on. Let it
   finish.
2. Check the run is green and that the seven tables and the seven snapshots hash
   the same as they did before it ran.
3. Nothing else needs a deploy: the page reads the tables, not the writers.
