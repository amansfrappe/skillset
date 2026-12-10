---
name: team-work-sheet
description: Build one Excel workbook of everything a team did, attempted and delivered over any date range, split month by month, with hyperlinks to tickets, pull requests, release notes, documents and timesheets. Asks for the credentials and sources first, reads GitHub, Jira, Frappe timesheets, Drive deployment folders, WhatsApp exports, Wispr Flow meetings and pasted emails, then verifies the file before it is shared. Trigger on "excel of all the work", "everything done in the last N months", "monthly work sheet", "tasks done / delivered sheet", "team work report in Excel", or "same sheet as last time". For a .docx report about one person use manager-work-report instead.
---

# Team Work Sheet

One workbook, every claim traceable to a ticket, PR, release note, timesheet row or message. Never
invent work, outcomes or dates.

`$S` below is this skill's `scripts/` folder, `$W` a new empty folder in the session scratchpad,
`$C` the project's config file `.claude/team-work-sheet.config.json`.

## 1. Intake

If `$C` exists, run the token check (step 2) before asking anything, so you only ask for what is
missing or failing. Then send **one** message that lists everything, marking what you already have:

1. Date range (default: first day of two months ago to today).
2. Scope: which products or clients count, and what to leave out.
3. GitHub token(s) and the organisations to read.
4. Jira site URL, email, API token and project keys.
5. Site URL, API key and secret for each site: the one holding timesheets, and any to token-check.
6. Drive folders with deployment notes (they must be readable by link).
7. WhatsApp chat export zips, and which chats are personal (only work lines are read from those).
8. Meetings: Wispr Flow is read from this machine; ask only whether to include it.
9. Email: connect the browser extension signed in to the mailbox, or paste the threads.
10. Where to save the file.

Accept "same as last time" and use `$C` and the stored credentials.

Credentials: save each one the moment it arrives, value on stdin, into the project's secret store
(for example `secrets set NAME`), and use it only through that store (`secrets run PREFIX -- ...`).
With no store, set environment variables for the single command. Never write a value into the
config, a script, the workbook, a commit or memory. Production sites get GET requests only. Tell the
user to rotate anything pasted into the chat.

If `$C` is missing, copy `references/config.example.json`, fill it from the answers and keep it out
of version control: it names clients, people and folders.

## 2. Check and collect

Load the secret prefixes the config names, then run each step. All of them only read.

```bash
run() { <secret-store> run GITHUB_TOKEN,JIRA,ERP_PROD -- python3 -I $S/collect.py "$1" --config $C --work $W --from $FROM --to $TO "${@:2}"; }
run check
run github; run timesheets; run drive; run notes; run wispr
run whatsapp --zips <the zips the user named>
```

Write `$W/curated.json` (step 3) and then `run jira` **last**: it also fetches every ticket that the
GitHub data, timesheets or curated releases cite, including ones closed before the range.

Report failing tokens now and carry on with the sources that work.

## 3. Curate

Read what was collected, then write `$W/curated.json` following `references/curated.example.json`.
This is the judgement step; the builder only counts.

- **Releases:** one entry per production deployment, from the notes documents, trackers, release PRs
  and the client chat. List tickets yourself by reading each notes document. Leave out anything its
  text says is held, reverted, "currently live" or "not in this release": a ticket number appearing
  in a document does not mean it shipped.
- **Overrides:** reverts, partial releases, and tickets whose Jira status is wrong.
- **Other tasks:** real work with no ticket (incidents, restores, demos, plans).
- **Meetings:** one line of outcome each, only for in-scope meetings.
- **Docs:** an allowlist of work links from the chats, copied exactly.
- **Emails:** summaries only. No keys, passwords, account numbers, certificates, IPs or phone numbers.
- **Never include** private remarks, performance or management matters, leave, salary or personal
  projects.
- **Notes:** say plainly what was not collected.

## 4. Build and verify

```bash
<python with openpyxl> -I $S/build.py --config $C --work $W --curated $W/curated.json --from $FROM --to $TO --out "<folder>/Team_Work_${FROM}_to_${TO}.xlsx"
<secret-store> run <every prefix> -- <python with openpyxl> -I $S/verify.py "<the xlsx>" $W
```

The builder prints counts, releases and month splits, and stops on a ticket, release document or
chat link it cannot find. Fix the input, never the check. Read the printed product split and add
`ticket_product` entries for anything misfiled. `verify.py` must exit 0 before the file is shared.
Formulas calculate when the file is opened; say so if nothing here can recalculate them.

Tabs: Summary, Month Summary, one per month, Tasks, Releases, Pull Requests, Jira Tickets, Meetings,
emails (if any), Docs & Recordings, Daily Log, Commits, All Links.

## 5. Report

Reply with the file path, tasks per month and releases, then: failing or expiring tokens, things to
check before sharing (released but not Done in Jira, unconfirmed deployments, folders or repos open
to anyone), and what was left out.

`$W` holds copies of chats and exports. Offer to delete it; delete only after a yes.

## Gotchas

- Commit counts mislead when one repository is bulk-pushed; compare delivered tasks and merged PRs.
- Timesheet hours drafted after the fact are estimates.
- A repository that was moved still resolves, but under its new owner; check its visibility before
  sharing links.
- GitHub search stops at 1,000 results per query.
- Product comes from `ticket_product`, then `summary_keywords`, then the project key. Keywords misfile
  tickets that merely mention another product, so read the printed split.
- Everything is read live: a rebuild of an old range shows today's Jira statuses.
- A Drive folder that lists nothing is not link-readable: ask for access or for the files.
