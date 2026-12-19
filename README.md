# pst-extractor

Python script that turns an Outlook PST into three CSVs (emails, contacts and unique addresses) that can be searched in Excel.

## Why

A `.pst` file is an Outlook mailbox export, and it can't be opened without Outlook. If you no longer have Outlook, or the account the PST came from, the emails and contacts inside are locked away. Outlook's own exports don't help much either: classic Outlook's CSV export leaves out email dates, and the new Outlook has no CSV export at all.

This tool gets the data out in a form anyone can filter and search in Excel, without Outlook.

## What it produces

It runs `readpst` to convert the PST, reads the recipient lists `readpst` leaves out with `libpff-python`, and writes:

| File | Contents |
| --- | --- |
| `emails.csv` | One row per email: folder, date (Melbourne time), from, to, cc, bcc, subject, plain-text body, and whether it has attachments |
| `contacts.csv` | One row per contact: name, company, job title, email addresses, phone, fax and pager numbers |
| `addresses.csv` | One row per unique email address, with the names and phone numbers linked to it |

Everything runs locally. The script makes no network calls.

> **Status:** v1 is in progress. The commands below describe the finished tool.

## Setup

Runs on macOS or WSL (Ubuntu).

1. Install `readpst` (part of libpst):

   ```bash
   brew install libpst          # macOS
   sudo apt install pst-utils   # WSL / Ubuntu
   ```

   Check it with `readpst -V`.

2. Install [uv](https://docs.astral.sh/uv/getting-started/installation/).

3. From the repo folder, install the dependencies:

   ```bash
   uv sync
   ```

   This creates `.venv` with Python 3.10 or later, `libpff-python`, `pytest` and `ruff`. uv downloads a suitable Python if the system one is too old.

## Usage

Before a run, check there is free disk space of roughly the size of the PST (`df -h`). The converted files take about that much.

```bash
uv run pst_extractor.py mailbox.pst output_folder
```

The output folder is created if it doesn't exist, and must be empty if it does. Afterwards it holds:

```txt
output_folder/
├── emails.csv
├── contacts.csv
├── addresses.csv
└── readpst_output/    # converted files, kept for spot-checking
```

A summary of what was found, written and skipped is printed at the end.

| Exit code | Meaning |
| --- | --- |
| 0 | The run finished. Some items may have been skipped, so read the summary. |
| 1 | The run failed. Delete the output folder before trying again. |
| 2 | The arguments were wrong. |

### macOS: use a case-sensitive output folder

On a default macOS disk, `readpst` fails on most mailboxes with this error:

```txt
mk_recurse_dir: Cannot change to directory Contacts: Not a directory
```

`readpst` writes a file named `contacts` beside the mailbox's `Contacts` folder, and a default macOS disk treats those as the same name. WSL isn't affected if the output folder is inside the Linux file system (not under `/mnt/c`).

To avoid it, create a case-sensitive disk image outside this repo, and write the output there:

```bash
hdiutil create -size 20g -type SPARSE -fs "Case-sensitive APFS" -volname pst-work ~/pst-work
hdiutil attach ~/pst-work.sparseimage
uv run pst_extractor.py mailbox.pst /Volumes/pst-work/output_folder
```

`20g` is the most it can hold, and it only takes up space as it fills. Choose a size well above the PST's. Newer macOS versions warn that these commands are deprecated, but they still work.

The image holds everything the run writes, so delete it once the output is no longer needed:

```bash
hdiutil detach /Volumes/pst-work
rm ~/pst-work.sparseimage
```

## Known limits

- **Deleted Items is left out.** `readpst` finds that folder by its English name, so in a mailbox set up in another language, deleted emails are included.
- **Emails whose only body is in Rich Text Format (RTF) have a blank `body`.** The row is still written with all its other details.
- **Only emails and contacts are extracted.** Calendar items, tasks, notes and journal entries aren't.
- **Attachments aren't exported.** `has_attachment` only shows whether an email had any. Images shown in the body (such as signature logos) and the calendar file on a meeting request don't count, so a real `.ics` file attached to an email isn't counted either.
- **Some recipients show only a name.** When Outlook stored only a name in an email's `to` or `cc`, the address is filled in only if that name has exactly one address elsewhere in the mailbox. Every address still goes into `addresses.csv`.
- **Addresses in email bodies aren't collected.** `addresses.csv` is built from headers, recipient lists and contacts only.
- **A contact holds at most three email addresses**, because that's all `readpst` exports.
- **`readpst` may skip a few items.** The summary counts them, but `readpst` doesn't say what they were.
- **Dates are in Melbourne time.** A date with no time zone is assumed to be Melbourne time already.
- **Some cells are changed to suit Excel.** Any text cell longer than Excel's 32,767-character limit is cut and ends in ` [TRUNCATED]`. A cell that starts with `=`, `+`, `-` or `@`, or a number that starts with `0`, gets a leading apostrophe, so Excel doesn't treat it as a formula or drop the zero.
- **On macOS, the output folder must be on a case-sensitive disk.** See [the steps above](#macos-use-a-case-sensitive-output-folder). The script doesn't check for this.
- **Windows is only supported through WSL.**

## Development

```bash
uv run pytest       # run the tests
uv run ruff check   # lint
```

Tests use made-up data only, built inside the tests.

## Handling mailbox data

PST files and the CSVs made from them contain personal data. Never commit them: `.gitignore` blocks `*.pst`, `*.csv`, `readpst`'s mbox and contacts files, and `readpst_output/`. Run `git status` before committing to be sure. Delete the PST and the output folder once they are no longer needed.
