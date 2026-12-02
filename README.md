# Livescore.in match filter

`livescore_filter.py` scans the scheduled football matches for a day on livescore.in and keeps those where:

- **one team** (home or away) had **Over 2.5 goals in at least 4 of its last 5 league matches**, and
- **the other team** had **Both Teams To Score in at least 4 of its last 5 league matches**.
- Matches with **no odds** on livescore.in are excluded.

"League matches" means each team's own league games. Cups, super cups, friendlies and continental or
international competitions are skipped when counting the last 5. The fixture itself can be in any
competition. A team with fewer than 5 finished league games is not counted.

## Run

```bash
pip install openpyxl reportlab
python3 livescore_filter.py            # today
python3 livescore_filter.py --day 1    # tomorrow
```

It writes `output/livescore_matches_<date>.xlsx`, `.pdf` and `_log.json`. The log lists matches that met the form rule but were dropped because they had no odds.
Times are in UTC. The odds are full-time pre-match prices (1X2, Over 2.5, BTTS Yes) from the first bookmaker livescore.in lists for that match.
