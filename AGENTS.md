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
