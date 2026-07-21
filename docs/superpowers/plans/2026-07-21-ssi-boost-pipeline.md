# LinkedIn SSI Boost Pipeline Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A daily-runnable `/ssi-boost` skill that engages with DS/AI/MLOps LinkedIn posts (react + comment "will test this !!"), views prospect profiles, and follows up with new connections — raising the two weakest SSI components (Engage with insights: 0.8, Find the right people: 3.04).

**Architecture:** The linkedin MCP handles all *read* operations (feed, profiles, inbox) and messaging; the Playwright MCP handles *write* engagement (like, comment) since the linkedin MCP has no reaction/comment tools. A JSON log file with a tiny Python helper prevents double-commenting on the same post. Everything is packaged as one Claude Code skill invoked manually or via `/loop`.

**Tech Stack:** linkedin MCP (`mcp-server-linkedin`), Playwright MCP (`@playwright/mcp`, chromium headless), Python 3 stdlib (json only), Claude Code skill.

## Global Constraints

- Comment text is exactly: `will test this !!` — never vary it.
- Only engage with posts matching the DS/AI/MLOps keyword list (defined in Task 3) — skip everything else.
- Per run caps: max 8 comments, max 8 reactions, max 15 profile views, max 10 follow-up messages. LinkedIn rate-limit safety; no reliable error signal exists (see memory: connect MCP never surfaces cap errors).
- Never comment twice on the same post: check `ssi_engagement_log.json` before every comment, log after every comment.
- Playwright MCP is headless chromium — Task 1 must confirm a logged-in LinkedIn session exists before any engagement task runs.
- All new files live in `/home/sliosb2000/Linkedin_tools/` (scripts) and `/home/sliosb2000/Linkedin_tools/.claude/skills/ssi-boost/` (skill).

---

### Task 1: Verify tooling and LinkedIn login state

**Files:**
- No files created. Read-only verification.

**Interfaces:**
- Consumes: `.mcp.json` (already contains `linkedin` and `playwright` servers — verified 2026-07-21, no changes needed).
- Produces: confirmation that (a) linkedin MCP tools respond, (b) Playwright's chromium session is logged in to LinkedIn. Later tasks assume both.

- [ ] **Step 1: Load the needed tool schemas**

In a Claude Code session in `/home/sliosb2000/Linkedin_tools`, load schemas:

```
ToolSearch query: "select:mcp__linkedin__get_feed,mcp__linkedin__get_my_profile,mcp__playwright__browser_navigate,mcp__playwright__browser_snapshot"
```

Expected: 4 function schemas returned.

- [ ] **Step 2: Verify linkedin MCP session**

Call `mcp__linkedin__get_my_profile` with no arguments.
Expected: your profile (Benjamin Sliosberg) returned. If auth error → re-authenticate the linkedin MCP before continuing (its own login flow, outside this plan).

- [ ] **Step 3: Verify Playwright is logged in to LinkedIn**

Call `mcp__playwright__browser_navigate` with `url: "https://www.linkedin.com/feed/"`, then `mcp__playwright__browser_snapshot`.

Expected: snapshot shows the feed (post cards, "Start a post" box).
Failure mode: snapshot shows the login/"Sign in" page. Fix: run Playwright MCP headed once to log in manually, persisting the profile:

```json
"playwright": {
  "command": "npx",
  "args": ["-y", "@playwright/mcp@latest", "--browser", "chromium", "--no-sandbox", "--user-data-dir", "/home/sliosb2000/.linkedin-playwright-profile"]
}
```

(temporarily drop `--headless`, log in via `browser_navigate` to linkedin.com, then restore `--headless`; keep `--user-data-dir` permanently so the session persists). Re-run Step 3 until the feed renders.

- [ ] **Step 4: Commit nothing** — this task changes no files unless Step 3's fix was needed; if `.mcp.json` was edited:

```bash
git add .mcp.json
git commit -m "chore: persist playwright profile for linkedin session"
```

---

### Task 2: Engagement log helper (dedup)

**Files:**
- Create: `/home/sliosb2000/Linkedin_tools/ssi_engagement_log.py`
- Data file (created on first run): `/home/sliosb2000/Linkedin_tools/ssi_engagement_log.json`

**Interfaces:**
- Consumes: nothing.
- Produces: CLI used by the skill in Task 3:
  - `python3 ssi_engagement_log.py check <post_url>` → prints `SEEN` or `NEW`, exit code 0 either way
  - `python3 ssi_engagement_log.py add <post_url> <date> <author>` → appends entry, prints `LOGGED`
  - `python3 ssi_engagement_log.py stats` → prints total count and per-date counts

- [ ] **Step 1: Write the script with built-in self-check**

```python
#!/usr/bin/env python3
"""Dedup log for SSI engagement pipeline. Usage:
  check <post_url>            -> SEEN | NEW
  add <post_url> <date> <author> -> LOGGED
  stats                       -> counts per date
  selftest                    -> runs asserts on a temp file
"""
import json, sys, os

LOG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ssi_engagement_log.json")

def load(path=LOG):
    if not os.path.exists(path):
        return []
    with open(path) as f:
        return json.load(f)

def save(entries, path=LOG):
    with open(path, "w") as f:
        json.dump(entries, f, indent=2)

def norm(url):
    return url.split("?")[0].rstrip("/")

def check(url, path=LOG):
    return "SEEN" if any(e["url"] == norm(url) for e in load(path)) else "NEW"

def add(url, date, author, path=LOG):
    entries = load(path)
    if any(e["url"] == norm(url) for e in entries):
        return "SEEN"
    entries.append({"url": norm(url), "date": date, "author": author})
    save(entries, path)
    return "LOGGED"

def stats(path=LOG):
    entries = load(path)
    by_date = {}
    for e in entries:
        by_date[e["date"]] = by_date.get(e["date"], 0) + 1
    lines = [f"total: {len(entries)}"] + [f"{d}: {n}" for d, n in sorted(by_date.items())]
    return "\n".join(lines)

def selftest():
    import tempfile
    tmp = os.path.join(tempfile.gettempdir(), "ssi_log_selftest.json")
    if os.path.exists(tmp):
        os.remove(tmp)
    assert check("https://x.com/p/1", tmp) == "NEW"
    assert add("https://x.com/p/1", "2026-07-21", "alice", tmp) == "LOGGED"
    assert check("https://x.com/p/1?utm=feed", tmp) == "SEEN"  # query-string stripped
    assert add("https://x.com/p/1", "2026-07-21", "alice", tmp) == "SEEN"  # no dup rows
    assert "total: 1" in stats(tmp)
    os.remove(tmp)
    print("OK")

if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "check":
        print(check(sys.argv[2]))
    elif cmd == "add":
        print(add(sys.argv[2], sys.argv[3], sys.argv[4]))
    elif cmd == "stats":
        print(stats())
    elif cmd == "selftest":
        selftest()
    else:
        sys.exit(f"unknown command: {cmd}")
```

- [ ] **Step 2: Run the self-check**

Run: `python3 /home/sliosb2000/Linkedin_tools/ssi_engagement_log.py selftest`
Expected: `OK`

- [ ] **Step 3: Smoke the CLI against the real log**

Run: `python3 ssi_engagement_log.py check https://www.linkedin.com/feed/update/urn:li:activity:000/`
Expected: `NEW` (log file doesn't exist yet — that's fine, `load()` returns `[]`).

- [ ] **Step 4: Commit**

```bash
git add ssi_engagement_log.py
git commit -m "feat: dedup log helper for SSI engagement pipeline"
```

---

### Task 3: The ssi-boost skill

**Files:**
- Create: `/home/sliosb2000/Linkedin_tools/.claude/skills/ssi-boost/SKILL.md`

**Interfaces:**
- Consumes: `ssi_engagement_log.py` CLI from Task 2 (`check`/`add`/`stats`), linkedin + playwright MCP tools from Task 1.
- Produces: user-invocable `/ssi-boost` skill running one full daily cycle.

- [ ] **Step 1: Write the skill file**

```markdown
---
name: ssi-boost
description: Run one daily LinkedIn SSI cycle — engage with DS/AI/MLOps posts (react + comment "will test this !!"), view prospect profiles, follow up with new connections. Use when the user says /ssi-boost, "run the SSI cycle", or "boost my SSI".
---

# SSI Boost — daily cycle

Run all 4 phases in order. Respect every cap. Report a summary table at the end.

## Hard rules
- Comment text is EXACTLY: `will test this !!`
- Caps per run: 8 comments, 8 reactions, 15 profile views, 10 messages.
- Before commenting on any post: `python3 /home/sliosb2000/Linkedin_tools/ssi_engagement_log.py check <post_url>` — skip if SEEN.
- After each successful comment: `python3 /home/sliosb2000/Linkedin_tools/ssi_engagement_log.py add <post_url> <YYYY-MM-DD> "<author>"`.
- If any Playwright step shows a login page, self-heal once: Read /home/sliosb2000/.linkedin-mcp/cookies.json,
  inject via mcp__playwright__browser_run_code_unsafe with
  `await page.context().addCookies([...])` (keep only name, value, domain, path, secure, httpOnly fields),
  re-navigate to the feed. If STILL on a login page, STOP and tell the user the session expired.
  Never write cookie values into any report, log, or file.

## Keyword filter (a post qualifies if its text matches ≥1, case-insensitive)
machine learning, deep learning, data science, data scientist, MLOps, ML ops,
LLM, GenAI, generative AI, RAG, fine-tuning, model deployment, model serving,
feature store, MLflow, Kubeflow, Databricks, PyTorch, TensorFlow, scikit-learn,
vector database, prompt engineering, AI agent, agentic, foundation model,
data pipeline, dbt, airflow, computer vision, NLP

## Phase 1 — Feed engagement (SSI: Engage with insights)
1. Load tools: ToolSearch "select:mcp__linkedin__get_feed" and the playwright browser tools
   (browser_navigate, browser_snapshot, browser_find, browser_click, browser_type).
2. Call mcp__linkedin__get_feed. Filter posts against the keyword list. Collect up to 8
   qualifying posts with their URLs/URNs (feed URL form:
   https://www.linkedin.com/feed/update/urn:li:activity:<id>/).
3. If fewer than 4 qualify, top up from company posts: mcp__linkedin__get_company_posts
   for databricks, then anthropic, until you have up to 8.
4. For each post (dedup-check first):
   a. browser_navigate to the post URL; browser_snapshot to confirm the post rendered.
   b. Click the Like button (browser_find "React Like" / "Like" button, then browser_click).
   c. Click the Comment button; browser_type the exact text `will test this !!` into the
      comment box ("Add a comment…"); click the comment submit button ("Comment"/"Post").
   d. browser_snapshot to verify the comment now appears under the post. Only then log it
      with ssi_engagement_log.py add.
   e. If any element is not found, skip the post (do not retry more than once) and move on.

## Phase 2 — Profile views (SSI: Find the right people)
1. Load: ToolSearch "select:mcp__linkedin__search_people,mcp__linkedin__get_person_profile".
2. search_people for 2–3 of: "machine learning engineer", "MLOps engineer", "head of data",
   "data science recruiter" (rotate queries day to day).
3. get_person_profile on up to 15 results, prioritizing technical staff > CTOs > recruiters
   (per project memory). Viewing the profile is the point — no connect requests in this skill.

## Phase 3 — Inbox follow-up (SSI: Build relationships)
1. Load: ToolSearch "select:mcp__linkedin__get_inbox,mcp__linkedin__send_message".
2. get_inbox; identify NEW conversations/accepts with no reply from us yet (max 10).
3. For each, send_message a short personalized 2-sentence note: thank them for connecting,
   one line referencing their role/company, mention remote DS/AI consulting availability.
   Do NOT send to conversations we already replied to.

## Phase 4 — Report
Print: comments posted (with post authors), reactions, profiles viewed, messages sent,
posts skipped as SEEN, and `ssi_engagement_log.py stats` output.
```

- [ ] **Step 2: Verify the skill is discovered**

Restart the Claude Code session (skills index at startup), then check the available-skills list contains `ssi-boost`.
Expected: `/ssi-boost` appears / Skill tool accepts `skill: "ssi-boost"`.

- [ ] **Step 3: Commit**

```bash
git add .claude/skills/ssi-boost/SKILL.md
git commit -m "feat: ssi-boost daily engagement skill"
```

---

### Task 4: Supervised dry run (2-post cap)

**Files:**
- Modifies (data only): `ssi_engagement_log.json`

**Interfaces:**
- Consumes: `/ssi-boost` skill from Task 3.
- Produces: proof the Playwright comment flow works on real LinkedIn DOM; any selector fixes fed back into SKILL.md.

- [ ] **Step 1: Run a capped cycle**

Invoke: `/ssi-boost` with the instruction "dry run: max 2 comments, max 3 profile views, skip Phase 3".
Expected: 2 comments posted, both verified via snapshot, both logged.

- [ ] **Step 2: Manually verify on LinkedIn**

Open one engaged post in your own browser: the comment `will test this !!` is visible under your name, and the post is liked.

- [ ] **Step 3: Verify dedup**

Re-invoke the same dry run. Expected: both posts reported as `SEEN`, zero new comments on them.

- [ ] **Step 4: Fix selectors if needed**

If Step 1 failed on a button (LinkedIn DOM labels drift), read the failing `browser_snapshot`, update the button descriptions in `SKILL.md` Phase 1 step 4 to match the actual accessible names, and re-run Step 1.

- [ ] **Step 5: Commit**

```bash
git add .claude/skills/ssi-boost/SKILL.md ssi_engagement_log.json
git commit -m "test: supervised dry run of ssi-boost, selector fixes"
```

---

### Task 5: Recurrence

**Files:**
- None (runtime configuration).

**Interfaces:**
- Consumes: working `/ssi-boost` from Task 4.
- Produces: a daily cadence.

- [x] **Step 1: Create the local cron job (every Saturday 1:00 AM, Claude Sonnet)**

System crontab (CronCreate was ruled out — session-only, in-memory, no model choice; a cloud `/schedule` routine can't reach the local MCP auth). Installed entry:

```cron
0 1 * * 6 cd /home/sliosb2000/Linkedin_tools && /home/sliosb2000/.local/bin/claude -p "Invoke the ssi-boost skill and run one full cycle." --model sonnet --allowedTools "mcp__linkedin,mcp__playwright,Bash(python3:*),Read,Skill,ToolSearch,Grep" >> /home/sliosb2000/Linkedin_tools/ssi_cron.log 2>&1
```

Output logs to `ssi_cron.log` (git-ignored). Tools are allow-listed narrowly instead of `--dangerously-skip-permissions`.

- [ ] **Step 2: Verify and monitor**

After the first Saturday run, check `ssi_engagement_log.py stats` shows new entries dated that Saturday. Check SSI weekly at https://www.linkedin.com/sales/ssi — expect "Engage with insights" to move first. Note: the machine (WSL2) must be awake at 1 AM Saturday for the job to fire.

---

## Self-review notes

- Spec coverage: tool import (Task 1 — both MCPs already configured, so verification only), skill creation (Task 3), implementation + test (Tasks 2, 4), DS/AI/MLOps filter + exact comment text (Task 3 keyword list + hard rules), recurrence (Task 5). ✓
- No placeholders: all code, keyword lists, and commands are complete. ✓
- Interface consistency: `check/add/stats` CLI names match between Task 2 code and Task 3 SKILL.md. ✓
