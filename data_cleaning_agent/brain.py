"""Step 2: the brain.

The "brain" is the Claude model. This file creates one connection to Claude
and gives it the role from role.md, so every other step can reuse it.

Try it on its own:
    python brain.py
"""
from pathlib import Path

import anthropic

# Which Claude model does the thinking. Opus is the strongest reasoning model.
MODEL = "claude-opus-5-5"

# The role we wrote in Step 1 becomes the model's "system prompt": standing
# instructions it reads before every message.
ROLE = (Path(__file__).parent / "role.md").read_text(encoding="utf-8")

# The client reads your key from the ANTHROPIC_API_KEY environment variable
# (or from `ant auth login`), so the key never sits in the code.
client = anthropic.Anthropic()


def think(messages, tools=None):
    """Send the conversation so far to Claude and return its reply."""
    return client.beta.messages.create(
        model=MODEL,
        max_tokens=16000,
        system=ROLE,
        messages=messages,
        tools=tools or [],
        # How hard the model thinks. "high" suits careful data checking.
        output_config={"effort": "high"},
        # If the main model declines a request, the API retries it on a
        # fallback model automatically instead of just stopping.
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",
    )


if __name__ == "__main__":
    reply = think([{
        "role": "user",
        "content": "In two sentences, who are you and what will you do with a spreadsheet I give you?",
    }])
    for block in reply.content:
        if block.type == "text":
            print(block.text)
