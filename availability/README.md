# Is Furkan online?

**https://sillygoose3424.github.io/projects/availability/**

- Availability is computed automatically from the weekly school timetable embedded in `index.html` (busy during class, free otherwise, Europe/Vienna time). Ferien ranges in `HOLIDAYS` always count as free.
- `status.json` acts as a manual override while its `manual_until` timestamp is in the future (set via commits, e.g. by Vibe on request).
- `comments-backend.gs` is the Google Apps Script that stores visitor comments in a Google Sheet, with profanity filtering.
