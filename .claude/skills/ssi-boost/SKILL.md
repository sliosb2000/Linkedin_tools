---
name: ssi-boost
description: Run one daily LinkedIn SSI cycle — engage with DS/AI/MLOps posts (react + comment "will test this !!"), view prospect profiles, follow up with new connections. Use when the user says /ssi-boost, "run the SSI cycle", or "boost my SSI".
---

# SSI Boost — daily cycle

Run all 4 phases in order. Respect every cap. Report a summary table at the end.

## Hard rules
- Comment text is EXACTLY: `will test this !!`
- Caps per run: 8 comments, 8 reactions, 15 profile views, 10 messages.
- Before commenting on any post: `python3 /home/sliosb2000/Linkedin_tools/ssi_engagement_log.py check <post_url>` — skip if SEEN. Use the post's CANONICAL page URL (the `linkedin.com/posts/...` slug form shown in the browser address bar after navigation), not the feed activity URL.
- After each successful comment: `python3 /home/sliosb2000/Linkedin_tools/ssi_engagement_log.py add <post_url> <YYYY-MM-DD> "<author>"` — use that SAME canonical post-page URL used for the check above.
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
   a. browser_navigate to the post URL; browser_snapshot to confirm the post rendered. Read the
      resulting CANONICAL post-page URL from the browser (the `linkedin.com/posts/...` slug form,
      not the feed activity URL you started with) — this canonical URL is what you'll use for the
      dedup check (run it now, before liking/commenting) and for the post-comment log `add`, so
      both use the exact same URL.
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
