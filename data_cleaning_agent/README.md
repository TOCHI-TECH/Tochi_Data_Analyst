# Data-cleaning AI agent

An AI agent that cleans an Excel or CSV file and writes a plain-English report
of every problem it finds. Built step by step, following the five steps of
building an agent:

| Step | What it means | Where it lives | Status |
|---|---|---|---|
| 1. Role | The agent's job description | `role.md` | Draft |
| 2. Brain | The Claude model that does the thinking | `brain.py` | Done |
| 3. Memory | What it remembers between files | coming next | |
| 4. Tools | The Python functions it can call to inspect and fix data | coming next | |
| 5. Test | Run it on a real workbook and check its answers | coming next | |

## Setup

```bash
pip install -r requirements.txt
ant auth login            # or: export ANTHROPIC_API_KEY=sk-ant-...
python brain.py           # the brain introduces itself
```

`ant auth login` signs you in through your browser with a Claude Console
account (console.anthropic.com, separate from claude.ai). The other option is an
API key from the Console. Either way, never paste the key into the code.
