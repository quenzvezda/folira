# Agent evaluation

Folira exists so that an agent can work with Excel and Word files without writing a script, and spend few tokens doing it. This page describes how that is measured. A feature that does not help here needs another good reason.

## In every build

`folira-verify agent-eval-test <fresh directory>` creates five synthetic files that resemble real ones: a defect tracker with hidden rows, colours and a link to another workbook, a numbered specification, a web export named `.xls` and a table of 20,000 payments. It answers five everyday questions with the tools and checks the answers, and it fails when an answer needs more characters than its budget. CI runs it with the other checks. Raise a budget only for a reason worth its tokens in every chat.

## Before a release

The budgets assume the right calls. Whether a new agent finds them is tested with one:

1. Run `agent-eval-test` with the release candidate. The directory now holds the files, `questions.md` and `answers.json`.
2. Give a new agent, without any other context, `questions.md`, the folder (without `answers.json`) and only the Folira tools.
3. Give a second new agent the same questions, with scripts allowed and without Folira.
4. Compare both reports with `answers.json`, and note tasks solved, turns, tokens, cost and time with the same yardstick for both. One run is an indication, not a measurement; repeat it when results are close.

A new chat without personal settings, limited to one Folira build, is started with Claude Code like this (`folira.json` names the `folira.exe` to test):

```powershell
Get-Content questions.md | claude -p --tools "" --setting-sources "" --strict-mcp-config --mcp-config folira.json --allowedTools "mcp__folira__*" --no-session-persistence --output-format json
```

Read the agents' criticism as carefully as their answers: a refusal, a misread status or a page read for one word shows where the tools do not fit the question.

## Results

The runs below used four tasks on private files of the same kinds: open visible defects with their colours, facts about a 913-block specification, records per status in a 37 MB web export, and one edit in a workbook with a link and in-cell pictures.

Each row is one new chat. New tokens are input and output without cache reads.

| Date | Subject | Tasks solved | Turns | New tokens | Cost | Time |
| --- | --- | --- | --- | --- | --- | --- |
| 2026-12-23 | Python scripts | 4 of 4 | 11 | 62,000 | $0.68 | 2:26 |
| 2026-12-23 | Folira preview.14 | 3 of 4 | 25 | 173,000 | $1.67 | 1:23 |
| 2026-12-23 | Folira preview.15 | 4 of 4 | 24 | 61,000 | $0.63 | 1:22 |
| 2026-12-23 | Folira preview.15 | 4 of 4 | 31 | 79,000 | $0.87 | 2:02 |

Two of the scripts crashed and were corrected; no Folira call failed in the preview.15 runs. On these tasks Folira costs about as much as scripts and is faster. What the last runs still found wasteful: `inspect` with `detail: "structures"` lists every picture and cannot be limited to one sheet, and render results carry process details nobody needs.
