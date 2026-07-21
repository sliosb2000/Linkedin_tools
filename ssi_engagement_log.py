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
