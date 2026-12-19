# Daily Task Tracker

A Google Apps Script that turns weekly task documents into a tracked to-do list and sends one summary email every evening.

Drop a Google Doc of tasks into a Drive folder. The script adds each task to a Google Sheet, looks up its details and deadline on the web, and emails a list of open tasks every day at about 5:15 pm Eastern. Tasks get marked done by ticking a box in the Sheet or by replying to the email in plain words. Finished tasks move to an Archive tab.

## How it works

Each daily run does five steps, in this order:

1. **Reads completion emails** sent to a Resend receiving address. Only emails from allowed senders count.
2. **Reads new task docs** from a Google Drive folder. OpenAI pulls out each task's name, link, deadline and priority.
3. **Looks up details** for each new task with Tavily. If the doc gives a link, it crawls that page; if not, it searches for the organization's main page. OpenAI then writes a short summary and finds the deadline.
4. **Marks tasks done** from the emails and from boxes ticked in the Sheet, then moves them to the Archive tab.
5. **Emails a summary** of open tasks, with overdue tasks first and the rest sorted by priority, then deadline.

## Built with

| Service | Used for |
|---|---|
| Google Apps Script | Runs the job on a daily trigger |
| Google Drive, Docs, Sheets | Task docs in, task list out |
| [Tavily](https://tavily.com) | Web search, crawl and page extraction |
| [OpenAI](https://platform.openai.com) | Reading docs, web pages and emails |
| [Resend](https://resend.com) | Receiving completion emails |
| Gmail (MailApp) | Sending the daily summary |

## Spreadsheet

The script creates a spreadsheet called **Task Tracker** with two tabs:

- **Tasks**: open tasks.
- **Archive**: completed tasks, moved over at the end of each run.

| Column | Notes |
|---|---|
| Task number | Assigned in order; never reused |
| Task name | As written in the doc |
| Priority | High / Medium / Low, from the doc. If the doc gives none, or contradicts itself, OpenAI infers one |
| Details | 2–3 sentences from the organization's website |
| Link | From the doc, or found by search |
| Deadline | From the doc or website; otherwise 7 days after the task was added |
| Completed | Checkbox |
| Date added, Source doc ID, Completed on | Hidden helper columns |

If a task with the same name and link already exists, the script skips it. This includes tasks in the Archive tab.

## Setup

### 1. Get API keys
- Tavily API key
- OpenAI API key (needs billing set up)
- Resend API key, plus your free `<id>.resend.app` receiving address (shown in the Resend dashboard under Emails > Receiving)

### 2. Create the Apps Script project
1. Go to [script.google.com](https://script.google.com) and create a new project.
2. Paste the contents of `Code.gs` into the editor and save.
3. In **Project Settings**, set the time zone to **America/New_York**.

### 3. Add Script Properties
In **Project Settings > Script Properties**, add:

| Property | Required | Value |
|---|---|---|
| `TAVILY_API_KEY` | Yes | Your Tavily key |
| `RESEND_API_KEY` | Yes | Your Resend key |
| `OPENAI_API_KEY` | Yes | Your OpenAI key |
| `TASKS_FOLDER_ID` | Yes | The folder's ID, from its URL: `drive.google.com/drive/folders/<ID>` |
| `RECIPIENT` | Yes | Email address that gets the daily summary |
| `ALLOWED_SENDERS` | No | Comma-separated addresses whose emails count as completion updates (defaults to `RECIPIENT`) |
| `REPLY_TO` | No | Your resend.app address, so replies to the summary are read as completion updates |
| `OPENAI_MODEL` | No | Defaults to `gpt-4o-mini` |
| `SHARE_SHEET_WITH` | No | Who gets editor access to the Sheet when it's created (defaults to `RECIPIENT`) |

The script also saves a few properties of its own (`SHEET_ID`, `PROCESSED_DOC_IDS`, `PROCESSED_EMAIL_IDS`). Leave these alone.

### 4. Run it
1. Run `checkSetup` and check the log for any missing properties.
2. Put a tasks doc in the folder and run `runDaily` once by hand. Approve the permissions Google asks for.
3. Check that the spreadsheet was created and the summary email arrived.
4. Run `createDailyTrigger` to schedule the daily run.

## Marking tasks done

Either works:
- **Tick the box** in the Completed column of the Tasks tab.
- **Email or reply** in plain words, for example "finished 3 and 7" or "done with the science fair signup". The script matches the email to task numbers. Anything it can't match is listed in the next summary.

## Limits

- **6-minute runs.** Apps Script stops any run after 6 minutes, so each run looks up details for at most 10 new tasks. The rest are finished on later runs and show `[pending]` until then.
- **Approximate timing.** Daily triggers fire within about 15 minutes of the time set.
- **Checking happens once a day.** Ticked boxes and emails are acted on at the next 5 pm run, not instantly.

## Security

- API keys live in Script Properties, never in the code.
- Completion emails from anyone not listed in `ALLOWED_SENDERS` are ignored.
- Web page text is sent to OpenAI as information only. The script never acts on instructions found in it.
