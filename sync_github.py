from __future__ import annotations

import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path

import yaml

BASE = Path(__file__).resolve().parent
DATA_FILE = BASE / "data/projects.yaml"
USERNAME = "Thafundraiser007"
TOPIC = "cv-project"


def api_get(url: str):
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "CV-Automation",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    token = os.getenv("GITHUB_TOKEN")
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)


def prettify(name: str) -> str:
    return name.replace("-", " ").replace("_", " ").strip()


def load_existing():
    if not DATA_FILE.exists():
        return {"projects": []}
    with DATA_FILE.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {"projects": []}


def save(data):
    with DATA_FILE.open("w", encoding="utf-8") as f:
        yaml.safe_dump(data, f, sort_keys=False, allow_unicode=True, width=110)


def main():
    url = f"https://api.github.com/users/{USERNAME}/repos?per_page=100&sort=updated"
    try:
        repos = api_get(url)
    except urllib.error.HTTPError as e:
        print(f"GitHub API error: {e.code} {e.reason}")
        sys.exit(1)
    except Exception as e:
        print(f"Could not reach GitHub: {e}")
        sys.exit(1)

    tagged = [r for r in repos if TOPIC in (r.get("topics") or []) and not r.get("fork")]
    data = load_existing()
    projects = data.setdefault("projects", [])
    by_repo = {str(p.get("repo", "")).rstrip("/").casefold(): p for p in projects}

    added = 0
    for repo in tagged:
        html = repo.get("html_url", "")
        key = html.rstrip("/").casefold()
        if key in by_repo:
            continue

        desc = (repo.get("description") or "").strip()
        topics = [t for t in (repo.get("topics") or []) if t != TOPIC]
        bullets = []
        if desc:
            bullets.append(desc if desc.endswith(".") else desc + ".")
        if topics:
            bullets.append("Technologies/topics: " + ", ".join(topics) + ".")
        if not bullets:
            bullets.append("Add 2–3 CV-focused achievement bullets for this project.")

        repo_name = repo.get("name", "Untitled Project")
        projects.insert(0, {
            "title": prettify(repo_name),
            "repo_display": repo_name,
            "repo": html,
            "enabled": True,
            "bullets": bullets,
        })
        added += 1

    save(data)
    print(f"GitHub sync complete. Added {added} new project(s) tagged '{TOPIC}'.")
    print(f"Review: {DATA_FILE}")


if __name__ == "__main__":
    main()
