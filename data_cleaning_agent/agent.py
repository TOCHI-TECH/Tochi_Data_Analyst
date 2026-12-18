"""The agent: role + brain + memory + tools, joined by a loop.

    python agent.py path/to/your_file.xlsx

How the loop works:
  1. We send Claude the task, its memory and the list of tools.
  2. Claude answers. If it wants to use a tool, it says which one and with what inputs.
  3. Our code runs that tool and sends the result back.
  4. Repeat until Claude says it is finished.

Claude decides WHICH tools to call and in what order. That freedom to choose
its own next step is what makes this an agent and not just a script.
"""
import json
import sys
from pathlib import Path

import memory
from brain import think
from tools import TOOLS, Workbook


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


def run_tool(wb: Workbook, out_dir: Path, name: str, args: dict) -> str:
    if name == "ask_permission":
        return ask_permission(wb, args["issues"])
    if name == "save_cleaned_copy":
        return wb.save_cleaned_copy(out_dir)
    if name == "write_report":
        path = out_dir / f"{wb.path.stem}_report.md"
        path.write_text(args["markdown"], encoding="utf-8")
        return f"Report saved to {path}"
    if name == "remember":
        return memory.save_note(args["note"])
    result = getattr(wb, name)(**args)  # every other tool is a Workbook method
    return json.dumps(result, default=str, ensure_ascii=False)


def main(path: str):
    wb = Workbook(path)
    out_dir = wb.path.parent / "agent_output"
    out_dir.mkdir(exist_ok=True)

    messages = [{"role": "user", "content": (
        f"Please check this file: {wb.path.name}\n\n"
        f"Your memory from earlier files:\n{memory.as_text()}"
    )}]

    while True:
        reply = think(messages, TOOLS)
        # Keep Claude's whole reply (including tool requests) in the conversation.
        messages.append({"role": "assistant", "content": reply.content})

        for block in reply.content:
            if block.type == "text" and block.text.strip():
                print(f"\nAGENT: {block.text}\n")

        if reply.stop_reason == "tool_use":
            results = []
            for block in reply.content:
                if block.type != "tool_use":
                    continue
                print(f"  ...using tool {block.name}")
                try:
                    out, err = run_tool(wb, out_dir, block.name, block.input), False
                except Exception as e:  # tell Claude what went wrong so it can retry
                    out, err = f"Error: {e}", True
                results.append({"type": "tool_result", "tool_use_id": block.id,
                                "content": out, "is_error": err})
            messages.append({"role": "user", "content": results})
            continue

        if reply.stop_reason == "refusal":
            print("The model declined this request.")
            break
        if reply.stop_reason == "max_tokens":
            print("The reply was cut off (max_tokens). Try again.")
            break

        # Claude finished its turn. You can ask a follow-up or press Enter to quit.
        follow_up = input("You (press Enter to finish): ").strip()
        if not follow_up:
            break
        messages.append({"role": "user", "content": follow_up})

    if wb.fix_log:
        print("Fixes applied:\n  " + "\n  ".join(wb.fix_log))
    print(f"Outputs are in {out_dir}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Usage: python agent.py path/to/file.xlsx")
    main(sys.argv[1])
