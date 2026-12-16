# pst-extractor

Python script that turns an Outlook PST into three CSVs (emails, contacts and unique addresses) that can be searched in Excel.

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

## Development

```bash
uv run pytest       # run the tests
uv run ruff check   # lint
```

Tests use made-up data only, built inside the tests.

## Handling mailbox data

PST files and the CSVs made from them contain personal data. Never commit them: `.gitignore` blocks `*.pst`, `*.csv`, `readpst`'s mbox and contacts files, and `readpst_output/`. Run `git status` before committing to be sure. Delete the PST and the output folder once they are no longer needed.
