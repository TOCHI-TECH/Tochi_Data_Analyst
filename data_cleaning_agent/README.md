# Data-cleaning AI agent

An AI agent that checks an Excel or CSV file for data quality problems, tells
you what it found, asks your permission before fixing anything, and then
writes a plain-English report.

## The five steps, and where each one lives

| Step | What it means | File |
|---|---|---|
| 1. Role | The agent's job description and rules | `role.md` |
| 2. Brain | The Claude model (Opus 5.5) that reads the role and decides what to do | `brain.py` |
| 3. Memory | A notebook (`memory.json`) of notes and your past yes/no answers, read back at the start of every run | `memory.py` |
| 4. Tools | Python functions the agent can call: list sheets, profile a column, find text-numbers, duplicates, blanks, outliers, recalculate a pivot, ask permission, apply a fix, save, report | `tools.py` |
| 5. Test | Run it on a real workbook and check its answers against what you already know | see below |

The human-in-the-loop permission step lives in `permission.py`, shared by both modes.

`agent.py` joins them with a loop: Claude asks for a tool, the code runs it
and sends back the result, and this repeats until Claude is done. Claude
chooses which tool to use next. That's what makes it an agent rather than a
fixed script.

## How a run goes

1. **Check:** the agent inspects every sheet.
2. **Notify:** it lists each problem with the sheet, column, rows and why it matters.
3. **Ask permission:** you type which fixes to approve (`1,3`, `all` or `none`).
   The code refuses any fix you did not approve. This is enforced in Python,
   not just asked of the model.
4. **Fix:** approved fixes go into a cleaned copy. Your original file is never changed.
5. **Report:** a Markdown report is saved next to the cleaned copy.

Outputs go to an `agent_output/` folder next to your file.

## Free mode (no AI, no API key, no cost)

```bash
pip install pandas openpyxl
python free_mode.py ../Excel_Analysis_Practice_Dataset.xlsx
```

Free mode follows the same check → notify → permission → fix → report flow,
but plain Python decides every step instead of Claude:

| | Free mode (`free_mode.py`) | AI agent (`agent.py`) |
|---|---|---|
| Cost | Free | Claude API credits |
| Who decides what to check | Fixed list, every column | Claude picks the next tool |
| Fixes | Spaces, spellings, text-numbers, exact duplicate rows | Same tools |
| Reads written insights | No. It prints pivot totals so you can compare them yourself | Yes. It flags insights that contradict the data |
| Report | Filled-in template | Written by Claude in plain English |

Running both on the same file is a good way to see what the "brain" adds.

## Setup for the AI agent

```bash
pip install -r requirements.txt
ant auth login            # or: export ANTHROPIC_API_KEY=sk-ant-...
python agent.py ../Excel_Analysis_Practice_Dataset.xlsx
```

`ant auth login` signs you in through your browser with a Claude Console
account (console.anthropic.com, separate from claude.ai). An API key from the
Console works too. Never put the key in the code.

## Step 5: what a good test looks like

On `Excel_Analysis_Practice_Dataset.xlsx` the agent should find at least:

- 13 revenue cells stored as text in `Cleaned_data`, worth ₦327,000 that the pivots leave out
  (54 cells, ₦1,754,000, in `Raw Data`, including values typed like "NGN 24,500")
- Gender written several ways in `Raw Data` ("Male", "male", " Male ", "M", ...)
- 14 repeated Transaction IDs in `Raw Data`
- The INSIGHTS line "Female patients contribute more revenue than male patients"
  contradicts the data: Male ₦7.35M vs Female ₦6.21M in `Cleaned_data`

If it misses one, improve the role or a tool description and run it again.
That loop of test, adjust, retest is Step 5.

## Limits

- The cleaned copy holds the data tables only (values, no formatting, charts or
  pivots). Rebuild pivots on the cleaned sheet in Excel.
- A sheet counts as a data table when its first filled row is text headers.
  Other sheets (pivots, notes) are read cell by cell.
