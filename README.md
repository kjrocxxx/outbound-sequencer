# Outbound email sequencer

Turns a HubSpot list into careful five-step email sequences.

**Tools:** Murf.ai. Google Apps Script, HubSpot, Gmail, Google Sheets

## The problem

The team needed list-driven outbound that sends from a real inbox, stops the moment someone replies and leaves a record in the CRM.

## What I built

- **Live audience.** New members of a HubSpot list are added to the sequence automatically, with no duplicate rows.
- **Threaded follow-ups.** Each follow-up replies in the original Gmail thread.
- **Stop rules.** Replies and unsubscribe requests end the sequence.
- **Safe by default.** Dry-run mode, a daily send limit, sender validation and a lock against overlapping runs.
- **CRM logging.** Sent emails are recorded on the HubSpot contact, with a dashboard in Sheets.

## How it runs

![Flow](images/sequencer-flow.png)

## What it looks like

![Sample screen](images/sequencer-screen.png)

## What it gives the team

- Sequences run from tools the team already uses.
- Nobody has to remember to stop a follow-up.
- A full log of every action.

## Run it

1. Create a Google Sheet, open Extensions, then Apps Script, and paste in `Code.gs`.
2. Add `HUBSPOT_PRIVATE_APP_TOKEN` under Script Properties.
3. Run `initializeProject()`, then fill in the Config and SequenceSteps sheets.
4. Keep `DRY_RUN = TRUE` until a test send and reply detection both work.

Screens use made-up sample data.
