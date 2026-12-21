# PST Extractor

## What this is
A local Python script that turns an Outlook `.pst` file into three CSVs that can be searched in Excel:

- `emails.csv`: one row per email (folder, Melbourne date, from/to/cc/bcc, subject, plain-text body, `has_attachment`)
- `contacts.csv`: one row per contact (name, company, job title, emails, phones, fax and pager numbers)
- `addresses.csv`: one row per unique email address, with the names and phone numbers linked to it

It runs `readpst` (libpst) to convert the PST, uses `libpff-python` to read the recipient lists `readpst` leaves out, then streams the converted files one item at a time. The whole tool is `pst_extractor.py`. It makes no network calls.

- **v1 (current):** the one-command script, milestone "v1 — Script".

I'm John, a Customer Operations Specialist at Flo Energy moving into data engineering. I'm using this project to learn, so explain the reasoning behind choices that aren't obvious. Be honest and direct; I don't need validation.

## Where things live
The design docs and tickets are the source of truth, not this file. Read them before making design decisions.

**Notion** (decisions and design)
- PRD: https://app.notion.com/p/436226a1ede88164b283c7ac6a61f74e
- Technical Design (v1), a child page of the PRD: https://app.notion.com/p/437226a1ede8812cafc4ce84932b6396
  - §1 purpose and changes from the PRD
  - §2 high-level flow, project layout (§2.3), setup, running and exit codes (§2.4)
  - §3 assumptions, constraints, dependencies and risks
  - §4 architectural decisions and libraries considered
  - §5 components and their boundaries (§5.1), data flow, function signatures (§5.3), data classes and CSV columns (§5.4)
  - §6 error handling (§6.1), logging (§6.2), security and data handling (§6.3), constants (§6.4), performance
  - §7 detailed design, one subsection per function group, each with its test cases
  - §8 testing approach, requirement traceability and test data rules

**Linear** (tracks the work)
- Team: McLeish_Projects (key `MCL`)
- Project: PST Extractor (`P-MCL-4`): https://linear.app/mcleish-projects/project/pst-extractor-78fa1297f31d
- Milestone: "v1 — Script"
- The Definition of Done is in the project description.
- The team also holds unrelated projects, so only work with issues in P-MCL-4.

**Getting the context**
- If Linear and Notion MCP tools are available, fetch the ticket I mention (and its comments) and the relevant Technical Design section before starting. Don't work from memory.
- If they aren't available, say so and ask me to paste the ticket or section. Don't guess at acceptance criteria.
- Don't edit Linear or Notion from here unless I ask. Tell me what you'd change and I'll do it, or ask you to.

## Data safety (non-negotiable)
A real PST holds someone's private mailbox, plus third parties' names, addresses, phone numbers and email contents.
- Never read, print, summarise or copy any of these unless I explicitly ask:
  - `.pst` / `.ost` files
  - `readpst`'s converted files: the `readpst_output/` folder, and any `mbox*` or `contacts*` files
  - the CSVs the script writes (`emails.csv`, `contacts.csv`, `addresses.csv`) and the output folder they're in
- Don't run the script on a real PST unless I ask. Running it reads the mailbox.
- Never put their contents in code, tests, commit messages, PR descriptions or tickets. The same goes for log output or a run summary from a real run, beyond the totals.
- Test data is made up and built inside the tests: invented names, `example.com` addresses and invented phone numbers (Technical Design §8.3). Never stored as fixture files.
- `.gitignore` blocks `*.pst`, `*.ost`, `*.csv`, mbox and contacts files, `readpst_output/`, the usual output folder names and `.venv`. Run `git status` before every commit, and stop if any of these show up.

## Design rules to keep
These come from the Technical Design. If a change would break one, flag it rather than working around it.
- **Boundaries (§5.1):** only `convert_pst` and `find_output_files` know about `readpst` (its flags, messages and file names). Only the Recipients group (`read_recipient_lists` and its helpers `_walk_folders`, `_is_email`, `_read_recipients` and `_decode_mapi_string`) uses `libpff-python` (`pypff`).
- **Excel safety (§7.8):** every text cell in all three CSVs goes through `excel_safe`. The script's own `date` and `has_attachment` values are the only exceptions. Nothing else changes text to suit Excel.
- **Constants (§6.4):** constants (`readpst` flags, delimiter, cell limit, time zone, encoding and so on) sit at the top of `pst_extractor.py`. There is no config file. Don't inline them.
- **No silent losses (§6.1):** one bad email or contact never stops the run. It is skipped, counted and logged, and the run continues. Only run-level problems (`ExtractorError`, `OSError`) stop it. For emails and contacts, found always equals written plus skipped; if not, the run exits 1.
- **Safe logs (§6.2):** logs never include subjects, addresses or content. A warning names only the folder, the item's position and the error type.
- **Exit codes (§2.4):** `0` the run finished (even with skips), `1` the run failed, `2` bad arguments (argparse's default; don't override it).
- **Streaming (§6.5):** emails are read and written one at a time. Don't load the whole mailbox into memory, and don't add pandas.

## Commands
```bash
brew install libpst                                   # setup, macOS (WSL: sudo apt install pst-utils)
readpst -V                                            # check readpst is installed
uv sync                                               # setup: creates .venv, installs deps (incl. dev group)
uv run pst_extractor.py mailbox.pst output_folder     # run the tool (not working yet: the CLI is a later v1 ticket)
uv run pytest                                         # tests
uv run ruff check                                     # lint (E, F, I rules; config in pyproject.toml)
```
Update this section if the setup in the README changes.

## Working conventions
- **Branches:** use the Linear branch name for the ticket, e.g. `john/mcl-74-create-claudemd`.
- **Commits:** use Conventional Commits (https://www.conventionalcommits.org/en/v1.0.0/). See the Commit messages section.
- **Scope:** stay within the ticket's acceptance criteria. If you find work that's outside them, tell me so I can raise a new ticket. Don't absorb it.
- **Design drift:** if the code needs to differ from the Technical Design, stop and tell me. Decisions get written into the doc, not just the code.
- **Small changes:** make targeted edits. Don't refactor or reformat code I haven't asked about.
- **When you finish:** tell me what changed, file by file, and call out any decision you made on my behalf.

## Commit messages
Use the Conventional Commits format. My notes on it are in the Code Cookbook in Notion: https://app.notion.com/p/368226a1ede881f38fcddfac9771d0a9

```txt
type(scope): short description

[optional body]

Refs: MCL-59
```

- **type:** one of the types below.
- **scope:** optional. Use the part of the script affected: `convert`, `recipients`, `emails`, `contacts`, `addresses`, `excel`, `cli`, `tests`, `README`. These follow the function groups in Technical Design §5.1. Leave it out if the change spans several.
- **description:** a short summary in the imperative, lowercase, with no full stop.
- **body:** only for changes that aren't obvious. Leave a blank line after the description. Explain *why*, not *what*, because the diff already shows what changed.
- **footer:** always `Refs: <ticket ID>`. Don't use `Fixes`, `Closes` or `Resolves`, because Linear treats those as closing words. I close tickets myself, after a comment confirming each acceptance criterion.

| Type | Use when... |
| --- | --- |
| `feat` | Adding new functionality |
| `fix` | Fixing a bug or incorrect behaviour |
| `refactor` | Restructuring code without changing behaviour |
| `docs` | Documentation-only changes |
| `test` | Adding or updating tests |
| `chore` | Maintenance (dependencies, config, tooling, `.gitignore`) |
| `style` | Formatting or whitespace, with no logic change |
| `perf` | Performance improvements |

Examples:
```txt
docs: add CLAUDE.md with project context, data rules and conventions

Refs: MCL-74
```
```txt
feat(excel): add excel_safe for every text cell

Measures length in UTF-16 code units, as Excel does, so a cell
full of emoji isn't cut in the middle of one or left over the
limit.

Refs: MCL-59
```

Keep each commit to one logical change. Propose the message and wait for me to confirm before you commit.

## Merge commit messages
PRs are merged into this repo with a merge commit (GitHub's "Create a merge commit" option). It's the preferred method because it keeps the branch's own commits, and their `feat`/`fix` types, in `main`'s history.

Merge commits follow the same Conventional Commits convention as regular commits (see Commit messages above), with these specifics:
- **type:** always `chore`, whatever the PR's own commits are. The work was done and reviewed on the branch; the merge only puts it into `main`. This only holds for merge commits: a squash merge would need a type that reflects the work.
- **ticket title:** use the ticket's title as written in Linear, lowercased in the commit title and as written in the description. File names keep their case when lowercasing, e.g. `CLAUDE.md` stays `CLAUDE.md`.
- **PR number:** the commit title ends with `(#<PR number>)`, as GitHub does.
- **Where the values come from:** take the PR number, owner and head branch from the PR itself, not from the Linear branch name, because the two can differ. Take the ticket key and title from Linear.

I do the merge myself. Don't merge PRs; draft the message and I'll paste it in.

When I ask you to draft a merge commit message, give it as two separate parts, matching GitHub's merge form, so I can paste each into its own field:

**Commit title** (one line):
```txt
chore: merge <ticket key> <ticket title, lowercase> (#<PR number>)
```

**Extended description:**
```txt
Merge pull request #<PR number> from <owner>/<branch>

<ticket key>: <ticket title>

Refs: <ticket key>
```

Example, for PR #1:
```txt
chore: merge MCL-58 set up repo with uv, pytest and ruff (#1)
```
```txt
Merge pull request #1 from gamefreak431/john/mcl-58-set-up-repo-with-uv-pytest-and-ruff

MCL-58: Set up repo with uv, pytest and ruff

Refs: MCL-58
```
