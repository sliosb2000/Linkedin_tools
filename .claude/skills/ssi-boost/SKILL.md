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
- Phase 5 (content sourcing) is OPTIONAL and OFF BY DEFAULT — never run it on a plain `/ssi-boost`,
  only when the user explicitly asks for content/post ideas. Within Phase 5, NEVER publish a post
  (step 6) without the user first explicitly naming which draft and which final caption to
  publish. Drafting captions is fine unprompted once Phase 5 has been triggered; publishing is not.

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

## Phase 5 — Content sourcing (optional, off by default)
Only run this phase if the user explicitly asks for post ideas / content sourcing / repost
drafts (e.g. "find me posts to share", "give me content ideas"). Skip it on a plain `/ssi-boost`.

1. From the same feed pull used in Phase 1 (or a fresh `get_feed` if Phase 1 already
   consumed the batch), collect up to 5 posts that:
   - Match the keyword filter above (so they're on-topic for Benjamin's DS/AI/GenAI niche), AND
   - Have an attached image/graphic (skip text-only posts — the point is to repost the original image), AND
   - Are NOT already in ssi_engagement_log.py (check each candidate URL) and are not posts
     Benjamin authored himself.
2. For each of the 5, browser_navigate to confirm the canonical post URL and that an image is
   present; do not like/comment/log these — sourcing is read-only and separate from Phase 1's cap.
3. List the 5 canonical post URLs for Benjamin to open and review the original image/post itself.
4. Draft one repost caption per post (5 total). Tone and constraints:
   - Written as Benjamin reacting to someone else's work — never imply he built, ran, or
     authored the research/tool/model. Lead with "reactor" language: "Just came across...",
     "This caught my eye...", "Interesting approach to...", "Hadn't considered this angle on...".
   - Convey genuine curiosity/enthusiasm about the technology or idea, not a dry summary —
     write like someone excited to have found it, in 2-4 sentences.
   - Do not fabricate credentials, results, or claims not present in the original post.
   - No hashtag stuffing; 0-3 relevant hashtags max, only if they fit naturally.
   - Do not use the `will test this !!` comment text here — this is caption drafting, not
     the engagement comment.
5. Present as a numbered list: post URL → one-line description of what it's about → the
   drafted caption. Wait here for Benjamin's response — he may accept a caption as-is, edit
   the wording, or pick a different one of the 5 to run with. Do not proceed to step 6 until
   he confirms which post (and which final caption text) to publish.
6. Publish the chosen post, using the original image and the confirmed caption:
   a. browser_navigate to the chosen post's canonical URL. Grab the full-size attachment
      (not a profile/reaction thumbnail) via mcp__playwright__browser_run_code_unsafe:
      `page.locator('img[alt="View image"]').first()` (or the equivalent element for the
      post's actual media, e.g. a video element if it's a video attachment) → `getAttribute('src')`.
   b. Download that URL with `curl -sL "<src>" -o <path>` into
      `/home/sliosb2000/Linkedin_tools/.playwright-mcp/uploads/<slug>.jpg` — the upload tool only
      accepts paths under the project directory / `.playwright-mcp`, so download straight there
      (or copy in) rather than to the scratchpad.
   c. browser_navigate to https://www.linkedin.com/feed/; dismiss any promo dialog first
      (`browser_find` "Dismiss" and click it if present, it otherwise blocks every other click).
   d. Click "Start a post", then "Add media", then use mcp__playwright__browser_file_upload with
      the downloaded file's absolute path.
   e. Click "Next" inside the compose dialog (there may be two "Next" matches on the page —
      target the one inside `role=dialog`).
   f. browser_type the confirmed caption into `role=textbox[name="Text editor for creating content"]`.
   g. browser_snapshot to confirm both the caption text and the image preview are correct in the
      dialog before publishing — this is a public, hard-to-reverse action, so verify first.
   h. Click "Post". browser_find the caption's opening words afterward to confirm it now appears
      live in the feed under Benjamin's name.
   i. Delete the temp file from `.playwright-mcp/uploads/` once confirmed live.
   This phase does not touch ssi_engagement_log.py — sourcing/reposting is tracked separately
   from the Phase 1 engagement cap and dedup log.
