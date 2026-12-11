---
name: schedule-agent
description: Local CLI tool for Outlook personal calendar management (calendar-only OAuth, automatic conflict downgrade to a secondary draft calendar) and strictly read-only PRIVATE Memos 26.11.3+ access. Use for listing, creating, promoting, or cleaning Outlook events, daily time-blocking, and reading private Memos notes.
---

# schedule-agent

Make sure `schedule-agent` is installed in `PATH` (for example `~/.local/bin/schedule-agent`). It reads `config.yaml` and `data/outlook.token.json` from the binary's directory (or via `SCHEDULE_AGENT_CONFIG` / `-config`) and outputs JSON.

## Commands

### 1. List Outlook primary and draft calendars
```bash
schedule-agent outlook list
schedule-agent outlook list -date 2026-12-11
schedule-agent outlook list -from "2026-12-11 00:00" -to "2026-12-14 00:00"
```

### 2. Add an Outlook event (auto conflict check)
```bash
# Default: checks primary calendar first. If any timed event overlaps, it automatically
# writes to the secondary draft calendar ("AI 建议日程") and returns status="downgraded_due_to_conflict".
schedule-agent outlook add \
  -title "Project sync" \
  -start "2026-12-11 14:00" \
  -end "2026-12-11 15:30" \
  -desc "Notes"

# Always write to the secondary draft calendar (for daily planning proposals):
schedule-agent outlook add \
  -title "Draft chapter 3 (1/3)" \
  -start "2026-12-11 09:00" \
  -end "2026-12-11 10:30" \
  -proposed

# Force primary calendar write only after explicit user confirmation on a conflict:
schedule-agent outlook add -title "Overlap meeting" -start "2026-12-11 14:00" -end "2026-12-11 15:00" -force
```

### 3. Promote a confirmed draft event into the primary calendar
```bash
schedule-agent outlook promote -id "<draft_event_id>"
```

### 4. Clean up expired unconfirmed drafts (never touches primary calendar)
```bash
schedule-agent outlook cleanup
schedule-agent outlook cleanup -before 2026-12-11
```

### 5. Read PRIVATE Memos (strictly read-only)
```bash
schedule-agent memos list-private -limit 20
schedule-agent memos list-private -limit 20 -tag "ideas"
```

## Working Guidelines

- If `outlook add` returns `downgraded_due_to_conflict`, tell the user which primary event overlapped, confirm the item was saved as a draft in the secondary calendar, and offer 1–2 nearby free slots. Only call `outlook promote` after the user confirms.
- For daily time-blocking, adjust working hours and block durations to match the user's preferences (e.g., 09:00–12:00 / 14:00–18:00 / 20:00–22:00, 60–90 minute blocks with 15-minute buffers).
- Call `memos list-private` only when the user asks to review private notes or pull context/ideas.
