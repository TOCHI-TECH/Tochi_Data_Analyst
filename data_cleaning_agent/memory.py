"""Step 3: memory.

Claude forgets everything when a run ends. To remember things between files,
the agent keeps a small notebook in memory.json. Two kinds of notes go in it:

  - notes the agent chooses to save with the `remember` tool
    (for example "Revenue columns in this clinic's files often hold text numbers")
  - your yes/no answers to its fix requests, saved automatically, so it learns
    which fixes you usually approve

At the start of every run, the notebook is read back and shown to Claude.
"""
import json
from datetime import datetime
from pathlib import Path

MEMORY_FILE = Path(__file__).parent / "memory.json"
KEEP_LAST = 60  # oldest notes drop off so the notebook stays short


def load() -> list[dict]:
    if MEMORY_FILE.exists():
        return json.loads(MEMORY_FILE.read_text(encoding="utf-8"))
    return []


def save_note(note: str, source: str = "agent") -> str:
    notes = load()
    notes.append({"date": datetime.now().strftime("%Y-%m-%d"), "source": source, "note": note})
    MEMORY_FILE.write_text(json.dumps(notes[-KEEP_LAST:], indent=2, ensure_ascii=False), encoding="utf-8")
    return "Saved to memory."


def as_text() -> str:
    notes = load()
    if not notes:
        return "Your memory is empty. This is your first file."
    return "\n".join(f"- [{n['date']}, {n['source']}] {n['note']}" for n in notes)
