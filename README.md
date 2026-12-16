# Utah ski monitor

Checks lift, trail and gate status at Solitude, Snowbird, Alta and Brighton every few minutes
and emails an alert when something changes. GitHub Actions runs it, so nothing has to be on at home.

## What's here

| File | What it is |
| --- | --- |
| `utah_ski_monitor_2.3.py` | The monitor. If several versions are here, the highest number runs. |
| `utah_ski_probe_1.1.py` | Quick test that each resort's data can be read from GitHub. |
| `.github/workflows/ski-monitor.yml` | The schedule: a check every 5 minutes, 8:30 AM to 4:30 PM Utah time. |
| `utah_ski_state.json` | Last known status of everything. Each run rewrites it. |
| `utah_ski_changes.csv` | One row per status change. Each run adds to it. |

## Email settings

These are repository secrets (Settings > Secrets and variables > Actions). They are never in a file.

| Secret | Value |
| --- | --- |
| `SKI_EMAIL_USER` | The Gmail address that sends the alerts |
| `SKI_EMAIL_APP_PASSWORD` | That account's 16-letter app password |
| `SKI_EMAIL_TO` | Who receives the alerts (comma separated for more than one) |

Never upload a `utah_ski_config.json` that has a password in it. This repository is public.

## Everyday use

- **See what it did:** Actions tab. Open the newest green or running `Monitor shift`, then `run`, then `Run the task`.
  One shift stays on for up to 5 h 40 min and checks every 5 minutes, so a day is only a few shifts.
  Shifts marked cancelled, or lasting a few seconds, are spares that were not needed. That is normal.
- **Run something by hand:** Actions > Ski monitor > Run workflow, and pick a task:
  - `probe` can GitHub read each resort's data?
  - `status` print what is open right now (changes nothing, sends nothing)
  - `test-email` send a sample alert
- **Pause it:** Actions > Ski monitor > the `...` button > Disable workflow. Enable it the same way.
- **New version of the script:** upload it next to the old one. The highest version number runs.

## What a red X means

- A `Monitor shift` ended red with "An alert email could not be sent": the email login or connection failed.
  The alert is kept and retried. Fix the secret if needed, then run `test-email`.
- `probe` or `status` failed: at least one resort did not answer GitHub.
- A yellow warning "No resort answered" is a one-off miss. It tries again on the next run.

## Changing settings

With no settings file, the monitor uses its defaults (shown below). To change something, add a file
named `utah_ski_config.json` (Add file > Create new file) holding only the lines you want to change:

```json
{
  "resorts": ["solitude", "snowbird", "alta", "brighton"],
  "categories": ["lifts", "gates", "trails"],
  "alert_on": ["open", "hold", "closed"],
  "closed_alert_window": ["08:00", "15:30"],
  "daily_summary_time": "16:15",
  "failure_alert_after": 6
}
```

- `categories`: what to send alerts about. Remove `"trails"` for lifts and gates only.
- `alert_on`: `open`, `hold`, `closed`, `expected`.
- `closed_alert_window`: "closed" alerts are sent only between these times.
- `daily_summary_time`: when the daily summary goes out. Use `null` for no summary.
- `failure_alert_after`: failed checks in a row before a "no data" email.

The hours it runs are set in `.github/workflows/ski-monitor.yml` (`ACTIVE_FROM` and `ACTIVE_UNTIL`), not here.
