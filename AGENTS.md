# AGENTS.md

Rules for any AI agent working in this repo.

## Reproducibility of installs

If you install or download anything from the web, it MUST be reproducible by the next agent. Pick one:

1. **Replicate it into the repo's local `.claude/` folder** so it's checked in and travels with the project, **or**
2. **Write it down below** in the log.

This applies to:

- **MCP tools** — name, source URL, install command, and any config (without secrets).
- **Libraries / packages** — pin them in the relevant manifest (`package.json`, `requirements.txt`, etc.). A manifest entry counts as "written down"; don't also duplicate it here.
- **Skills** — name, where it came from, and where it now lives in `.claude/skills/`.
- **CLI tools fetched from the web** — name, version, source URL, install command.

Don't leave a tool working only on your machine. If the next agent can't reconstruct your environment from this repo, you didn't finish.

## Install log

Append new entries; don't rewrite history.

| Date | Type | Name | Source | How to install / where it lives |
|------|------|------|--------|---------------------------------|
| 2026-06-18 | MCP | linkedin | https://github.com/stickerdaniel/linkedin-mcp-server (PyPI: `mcp-server-linkedin`) | `uvx mcp-server-linkedin@latest`; configured in `.mcp.json`. First-time auth: `uvx mcp-server-linkedin@latest --login` (browser login, no API key). |
| 2026-06-18 | MCP | playwright | https://github.com/microsoft/playwright-mcp (npm: `@playwright/mcp`) | `npx -y @playwright/mcp@latest`; configured in `.mcp.json`. |
| 2026-06-22 | Repo | hiring-agent | https://github.com/interviewstreet/hiring-agent | Cloned to `hiring-agent/`. Setup: `cd hiring-agent && uv venv --python 3.12 .venv && uv pip install --python .venv/bin/python -r requirements.txt`. Run: `.venv/bin/python score.py <resume.pdf>`. Needs its own LLM backend — Ollama (default `gemma3:4b`) or Gemini (`GEMINI_API_KEY`). Does not use Claude. Section extraction is single-shot/no-retry; gemma3:4b occasionally fails the skills section — just re-run. |
| 2026-06-22 | CLI | ollama | https://github.com/ollama/ollama (v0.30.10) | Userspace install (no sudo): downloaded `ollama-linux-amd64.tar.zst` from GitHub release, decompressed via Python `zstandard`, extracted to `~/.local`. Binary: `~/.local/bin/ollama`. Start: `ollama serve &`. Model: `ollama pull gemma3:4b`. |
