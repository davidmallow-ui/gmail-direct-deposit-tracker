# Gmail Direct Deposit Tracker

A Google Apps Script that watches Gmail for your bank's direct deposit alerts, logs each deposit into your Google Sheet, and emails you a short summary. It writes only into empty cells and never changes formulas or totals.

## You need

- A Google account with Gmail and Google Sheets
- Email deposit alerts turned on at your bank

## Setup

1. Create or open your Google Sheet and add the two tabs shown below.
2. Choose **Extensions > Apps Script**, paste in `Code.gs`, and save.
3. Reload the Sheet. A **Deposit Tracker** menu appears.
4. Choose **Deposit Tracker > Set up**. It asks for your details one question at a time, and offers to create an hourly time-driven trigger.
5. Approve the Google permissions when asked, then run **Set up** again if the first run stopped.

To create the trigger yourself: in Apps Script, open **Triggers**, add one for `checkDeposits`, event source **Time-driven**, hourly.

## Configuration

Nothing personal goes in the code. Your answers are stored in the script's private Script Properties.

| Setting | What it is | Default |
|---|---|---|
| `GMAIL_QUERY` | Gmail search for your bank's alerts | none |
| `NOTIFY_EMAIL` | Where summaries go | none |
| `PAY_SCHEDULE_TAB` | Pay schedule tab name | `Pay Schedule` |
| `REIMBURSEMENTS_TAB` | Reimbursements tab name | `Reimbursements` |
| `PROCESSED_LABEL` | Gmail label for processed alerts | `Processed-DD` |
| `ANCHOR_PAYCHECK_DATE` | Any one biweekly payday | none |
| `BONUS_MONTHS`, `BONUS_DAY` | Bonus schedule | no bonus, day 15 |
| `INTERNET_REIMB_AMOUNT` | Fixed internet reimbursement | 0 (off) |

`SHEET_ID` is captured automatically during setup.

## Example sheet layout

Headers go in row 1. Totals can sit in columns to the right.

**Pay Schedule** (fill in your own dates; the script fills `Amount` and `Deposit date`)

| Pay date | Day | Type | Amount | Deposit date | Notes |
|---|---|---|---|---|---|
| 2030-01-04 | Fri | Paycheck | | | |
| 2030-01-15 | Tue | Bonus | | | |

**Reimbursements**

| Date received | Type | Description | Amount | For month | Notes |
|---|---|---|---|---|---|

## How deposits are sorted

- Matches your internet reimbursement amount: added to Reimbursements.
- Arrives within one day of an open pay schedule row: fills that row.
- Matches no scheduled date: added to Reimbursements as "Other deposit".
- Matches two rows equally (for example, paycheck and bonus on the same day): nothing is written and the email asks you to review it.

## Limits

- Alert wording differs by bank. Check the first few entries against your statement.
- Only alerts from the last 30 days are processed.
- This is a convenience log, not an accounting record.

## AI-assisted development

I first built this tool with Google Gemini, which I use mostly for Google Workspace integrations. This public version was rewritten and documented with Claude from a written description of the original, with personal details removed.
