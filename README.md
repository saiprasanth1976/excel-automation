# Timecard Automation MVP

## Preprocessing Toggle (`config.json`)

Under `preprocessing`:

- `"enabled": true` — Refreshes `RADAR Load Date`, runs the `Control` refresh macro/button and `RefreshAll()`, then runs the `Grand Total` vs. `missing_hours` reconciliation check.
- `"enabled": false` — Skips all refresh steps, reads the existing `RADAR Load Date` cell, and starts directly at **verification of unsubmitted hours** (when `"verify_unsubmitted_hours_on_skip": true`).

## Quick Start

```bash
pip install -r requirements.txt
python run_mvp.py config.json
```
