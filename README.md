# Delivery / Throughput Logger

A small Google Apps Script that logs work items as they complete and rolls
them into a daily throughput summary in a Google Sheet.

A clean, generic demo of an operations-reporting pattern — log events, roll
them up, surface the numbers. No proprietary data or logic; a reusable
technique written from scratch.

## What it shows

- Logging events to a Sheet, directly or via a web endpoint (`doPost`)
- A daily summary that counts completed / rejected / in-progress items
- A time-driven trigger that runs the summary automatically
- Secrets and IDs read from Script Properties, never hardcoded

## Setup

1. Create a Google Sheet with two tabs: `Log` and `Summary`.
2. In the Apps Script project: **Project Settings → Script Properties**, add
   `SHEET_ID` = your Sheet's ID.
3. Run `setup()` once to add headers.
4. Run `demoSeed()` to see it working with sample rows.
5. (Optional) Run `createDailyTrigger()` to schedule the summary daily.

## Why it exists

Operations teams need to see throughput without anyone compiling it by hand.
This is the minimal shape of that: events in, a summary out, on a schedule.

## Notes

Demo only. No real data. If you expose `doPost` as a Web App, add a shared
token (stored in Script Properties) and validate it before trusting input.
