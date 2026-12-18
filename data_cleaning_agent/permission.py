"""The human-in-the-loop step, shared by the AI agent and free mode.

Nothing gets fixed until you approve it here.
"""
import json

import memory
from tools import Workbook


def ask_permission(wb: Workbook, issues: list[dict]) -> str:
    """The human-in-the-loop step: you decide what gets fixed."""
    print("\n" + "=" * 70)
    print("PERMISSION NEEDED: the agent wants to fix these problems\n")
    for it in issues:
        print(f"  [{it['id']}] {it['problem']}\n        fix: {it['proposed_fix']}\n")
    answer = input("Type the ids to approve (e.g. 1,3), 'all', or 'none': ").strip().lower()
    ids = [it["id"] for it in issues]
    if answer == "all":
        chosen = ids
    elif answer in ("", "none", "no", "n"):
        chosen = []
    else:
        wanted = {a.strip() for a in answer.split(",")}
        chosen = [i for i in ids if i.lower() in wanted]
    for it in issues:
        if it["id"] in chosen:
            wb.approved[it["id"]] = it["proposed_fix"]
        verdict = "APPROVED" if it["id"] in chosen else "declined"
        memory.save_note(f"{verdict}: {it['proposed_fix']} ({it['problem']})", source="analyst")
    print("=" * 70 + "\n")
    return json.dumps({"approved": chosen, "declined": [i for i in ids if i not in chosen]})
