#!/usr/bin/env python3
"""Validate private quiz packages; publish data, then activate verified live quizzes.

This command edits a checkout only. It never commits, pushes, deploys or sends mail.
Requires Python 3.11+ and the IANA Europe/London timezone (tzdata on Windows).
"""
from __future__ import annotations

import argparse
import hashlib
import ipaddress
import json
import math
import os
from pathlib import Path
import re
import shutil
import socket
import sys
import tempfile
from datetime import date, datetime, time, timedelta, timezone
from urllib.parse import urlsplit, unquote
from urllib.request import Request, HTTPRedirectHandler, build_opener
from zoneinfo import ZoneInfo

LONDON = ZoneInfo("Europe/London")
PUBLIC_ROOT = "https://pezperry.github.io/equity-blog/knowledge-quizzes/"
QUIZ_ROOT = "https://equityandmarketsinsight.com/KnowledgeQuizzes?quiz="
ISSUE_RE = re.compile(r"week-\d{4}-\d{2}-\d{2}\Z")
ID_RE = re.compile(r"[a-z0-9][a-z0-9-]{0,99}\Z")
MEDIA_RE = re.compile(r"[a-zA-Z0-9][a-zA-Z0-9_.-]{0,119}\.(?:png|jpg|jpeg|webp)\Z")
INSTANT_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]+)?(?:Z|[+-][0-9]{2}:[0-9]{2})")
DATE_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
MAX_JSON_BYTES = 750_000
REVIEW_CHECKS = ("source_check", "one_best_answer_check", "visual_check", "article_links_check")
LIVE_CHECKS = ("anonymous", "explanations", "visuals", "related_links", "keyboard", "retry")


class QuizError(ValueError):
    pass


def require(condition, message):
    if not condition:
        raise QuizError(message)


def text(value, name, limit=10000):
    require(isinstance(value, str) and bool(value.strip()) and len(value) <= limit,
            f"{name} must be non-empty text (maximum {limit} characters)")
    return value


def known_fields(value, allowed, name):
    require(not (set(value) - set(allowed)), f"{name} contains fields outside the public contract: {', '.join(sorted(set(value) - set(allowed)))}")


def instant(value, name):
    text(value, name)
    require(INSTANT_RE.fullmatch(value), f"{name} must be an ISO timestamp with T, seconds and a timezone offset")
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError as exc:
        raise QuizError(f"{name} must be an ISO timestamp") from exc
    require(parsed.tzinfo is not None and parsed.utcoffset() is not None,
            f"{name} must include its timezone offset")
    return parsed


def calendar_date(value, name):
    text(value, name)
    require(DATE_RE.fullmatch(value), f"{name} must use YYYY-MM-DD")
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise QuizError(f"{name} must be a valid calendar date") from exc


def public_url(value, name):
    text(value, name, 2048)
    try:
        p = urlsplit(value)
        require(p.scheme == "https" and p.hostname and not p.username and not p.password,
                f"{name} must be a public HTTPS URL without credentials")
        require(p.port in (None, 443), f"{name} must use the default HTTPS port")
        host = p.hostname.lower()
        require("." in host and not host.endswith((".local", ".internal", ".localhost", ".test", ".invalid")),
                f"{name} must use a public hostname")
        try:
            address = ipaddress.ip_address(host)
        except ValueError:
            address = None
        if address is not None:
            require(address.is_global, f"{name} must not use a private IP")
        require(not any(ord(c) < 32 for c in value), f"{name} contains control characters")
    except (ValueError, TypeError) as exc:
        raise QuizError(f"{name} is not a valid HTTPS URL") from exc
    return value


def safe_path(root: Path, relative: str):
    require(isinstance(relative, str) and relative and "\\" not in relative,
            "A file path must be relative and use forward slashes")
    target = root / relative
    require(not Path(relative).is_absolute() and all(p not in ("..", ".") for p in Path(relative).parts),
            f"Unsafe path: {relative}")
    require(target.resolve().is_relative_to(root.resolve()), f"Path escapes its root: {relative}")
    cursor = target
    while cursor != root:
        require(not cursor.is_symlink(), f"Symlinks are not accepted: {relative}")
        cursor = cursor.parent
    require(not root.is_symlink(), "Root must not be a symlink")
    return target


def load_json(path: Path):
    require(path.is_file() and not path.is_symlink(), f"Missing or unsafe JSON file: {path}")
    require(path.stat().st_size <= MAX_JSON_BYTES, f"JSON exceeds {MAX_JSON_BYTES} bytes: {path}")
    try:
        value = json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, OSError) as exc:
        raise QuizError(f"Cannot read JSON: {path.name}") from exc
    require(isinstance(value, dict), f"JSON must be an object: {path.name}")
    return value


def encoded(value):
    result = (json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + "\n").encode("utf-8")
    require(len(result) <= MAX_JSON_BYTES, f"Encoded JSON exceeds {MAX_JSON_BYTES} bytes")
    return result


def digest(value):
    return hashlib.sha256(encoded(value)).hexdigest()


def image_name(src, issue_id):
    prefix = PUBLIC_ROOT + "media/" + issue_id + "/"
    require(isinstance(src, str) and src.startswith(prefix), "Image URL must use this issue's canonical media path")
    name = src[len(prefix):]
    require(bool(MEDIA_RE.fullmatch(name)) and unquote(name) == name,
            "Image must be a plain PNG, JPEG or WebP filename without query strings")
    return name


def check_image(path):
    require(path.is_file(), f"Missing image: {path.name}")
    require(16 <= path.stat().st_size <= 12_000_000, f"Image size out of bounds: {path.name}")
    header = path.read_bytes()[:16]
    ext = path.suffix.lower()
    valid = ((ext == ".png" and header.startswith(b"\x89PNG\r\n\x1a\n")) or
             (ext in (".jpg", ".jpeg") and header.startswith(b"\xff\xd8\xff")) or
             (ext == ".webp" and header.startswith(b"RIFF") and header[8:12] == b"WEBP"))
    require(valid, f"Image content does not match its extension: {path.name}")


def assert_external(path, repo):
    require(not path.resolve().is_relative_to(repo.resolve()), "Draft packages and receipts must stay outside the public checkout")


def validate_package(package: Path, *, now=None):
    """Return validated issue, media names and external links. No network side effects."""
    now = now or datetime.now(timezone.utc)
    require(package.is_dir() and not package.is_symlink(), "Package must be a real directory")
    issue = load_json(safe_path(package, "issue.json"))
    known_fields(issue, ("schema_version", "id", "title", "summary", "quiz_url", "week_ending", "release_at", "feature_until", "content_cutoff", "question_count", "cover", "status", "questions", "related_articles", "review"), "Issue")
    require(type(issue.get("schema_version")) is int and issue["schema_version"] == 1, "Unsupported schema_version")
    issue_id = issue.get("id")
    require(isinstance(issue_id, str) and ISSUE_RE.fullmatch(issue_id), "Invalid weekly issue id")
    friday = calendar_date(issue.get("week_ending"), "week_ending")
    require(friday.weekday() == 4 and issue_id == "week-" + friday.isoformat(), "Issue id must match its Friday week_ending")
    saturday = datetime.combine(friday + timedelta(days=1), time(8), LONDON)
    monday = datetime.combine(friday + timedelta(days=3), time(), LONDON)
    require(instant(issue.get("release_at"), "release_at") == saturday, "Release must be Saturday 08:00 Europe/London")
    require(instant(issue.get("feature_until"), "feature_until") == monday, "Feature must end Monday 00:00 Europe/London")
    cutoff = instant(issue.get("content_cutoff"), "content_cutoff")
    require(cutoff <= now and cutoff < saturday, "content_cutoff must not be in the future or after release")
    require(cutoff.astimezone(LONDON).date() == friday, "content_cutoff must be on the Friday covered")
    require(issue.get("status") == "published", "Issue status must describe the released artifact as published; keep the package private until release")
    require(issue.get("quiz_url") == QUIZ_ROOT + issue_id, "Unexpected quiz_url")
    text(issue.get("title"), "title", 160)
    text(issue.get("summary"), "summary", 500)
    require(issue.get("question_count") == 10, "Weekly quizzes have ten questions")
    review = issue.get("review")
    require(isinstance(review, dict), "Missing editorial review")
    known_fields(review, ("reviewed_at", "reviewer", *REVIEW_CHECKS), "Review")
    reviewed = instant(review.get("reviewed_at"), "review.reviewed_at")
    require(cutoff <= reviewed <= now, "Review must follow the content cutoff and not be in the future")
    text(review.get("reviewer"), "review.reviewer", 120)
    require(all(review.get(k) is True for k in REVIEW_CHECKS), "All editorial checks must be recorded as passed")
    media, links = set(), set()

    def visual(value, *, cover=False):
        require(isinstance(value, dict), "Missing visual")
        known_fields(value, ("src", "alt", "caption") if cover else ("kind", "src", "alt", "caption", "generated", "source_urls", "data"), "Visual")
        name = image_name(value.get("src"), issue_id)
        check_image(safe_path(package, "media/" + name))
        media.add(name)
        text(value.get("alt"), "visual.alt", 600)
        if cover:
            if "caption" in value:
                text(value["caption"], "cover.caption", 1000)
            return
        kind = value.get("kind")
        require(kind in ("illustration", "photo", "chart"), "Unknown visual kind")
        require(isinstance(value.get("generated"), bool), "Visual must identify whether it is generated")
        text(value.get("caption"), "visual.caption", 1000)
        sources = value.get("source_urls", [])
        require(isinstance(sources, list), "visual.source_urls must be a list")
        for url in sources:
            links.add(public_url(url, "visual source"))
        if kind == "chart":
            require(value["generated"] is False, "Charts must be plotted from data, never generated artwork")
            require(bool(sources), "Chart needs source URLs")
            data = value.get("data")
            require(isinstance(data, dict), "Chart needs accessible underlying data")
            known_fields(data, ("x_label", "y_label", "unit", "points"), "Chart data")
            for field in ("x_label", "y_label", "unit"):
                text(data.get(field), "chart." + field, 120)
            points = data.get("points")
            require(isinstance(points, list) and 2 <= len(points) <= 200, "Chart needs 2–200 data points")
            for point in points:
                require(isinstance(point, dict), "Chart point must be an object")
                known_fields(point, ("label", "value"), "Chart point")
                text(point.get("label"), "chart point label", 160)
                v = point.get("value")
                require(type(v) in (float, int) and math.isfinite(v), "Chart values must be finite numbers")
        elif kind == "photo":
            require(value["generated"] is False and bool(sources), "Photos require a source; generated scenes are illustrations")
        if kind != "chart":
            require("data" not in value, "Only a chart may include chart data")

    visual(issue.get("cover"), cover=True)
    questions = issue.get("questions")
    require(isinstance(questions, list) and len(questions) == 10, "Exactly ten questions are required")
    ids = set()
    for q in questions:
        require(isinstance(q, dict), "Question must be an object")
        known_fields(q, ("id", "kind", "prompt", "options", "correct_option_id", "explanation", "sources", "visual", "follow_up_to", "attribution"), "Question")
        qid = q.get("id")
        require(isinstance(qid, str) and ID_RE.fullmatch(qid) and qid not in ids, "Question IDs must be valid and unique")
        if "follow_up_to" in q:
            require(isinstance(q["follow_up_to"], str) and q["follow_up_to"] in ids, "A follow-up must refer to an earlier question")
        ids.add(qid)
        text(q.get("prompt"), f"{qid}.prompt", 1600)
        text(q.get("explanation"), f"{qid}.explanation", 5000)
        kind = q.get("kind")
        require(kind in ("fact", "mechanism", "attributed_view"), "Question kind must be fact, mechanism or attributed_view")
        if kind == "attributed_view":
            attribution = q.get("attribution")
            require(isinstance(attribution, dict), "Attributed views must name their source")
            known_fields(attribution, ("name", "role", "statement_date"), "Attribution")
            for field in ("name", "role", "statement_date"):
                text(attribution.get(field), "attribution." + field, 200)
            require(attribution["name"].casefold() in q["prompt"].casefold(), "The prompt must name whose view is being tested")
            require(calendar_date(attribution["statement_date"], "statement_date") <= friday, "Attribution date is after the covered week")
        else:
            require("attribution" not in q, "Only an attributed-view question may contain attribution")
        options = q.get("options")
        require(isinstance(options, list) and len(options) == 4, "Every question needs four options")
        option_ids, option_texts = set(), set()
        for option in options:
            require(isinstance(option, dict), "Option must be an object")
            known_fields(option, ("id", "text", "feedback"), "Option")
            oid = option.get("id")
            require(isinstance(oid, str) and ID_RE.fullmatch(oid) and oid not in option_ids, "Option IDs must be valid and unique")
            wording = text(option.get("text"), "option.text", 1000).strip().casefold()
            require(wording not in option_texts, "Option wording must be distinct")
            option_ids.add(oid)
            option_texts.add(wording)
            if "feedback" in option:
                text(option["feedback"], "option.feedback", 2000)
        require(isinstance(q.get("correct_option_id"), str) and q["correct_option_id"] in option_ids, "Correct answer must identify exactly one existing option")
        sources = q.get("sources")
        require(isinstance(sources, list) and bool(sources), "Each question needs source coverage")
        for source in sources:
            require(isinstance(source, dict), "Source must be an object")
            known_fields(source, ("title", "url", "accessed_at", "published_at", "supports"), "Source")
            text(source.get("title"), "source.title", 300)
            text(source.get("supports"), "source.supports", 1500)
            links.add(public_url(source.get("url"), "source.url"))
            require(instant(source.get("accessed_at"), "source.accessed_at") <= reviewed, "Source access must precede review")
            if "published_at" in source:
                require(calendar_date(source["published_at"], "source.published_at") <= friday, "Source publication is after the covered week")
        visual(q.get("visual"))
    articles = issue.get("related_articles")
    require(isinstance(articles, list) and bool(articles), "At least one related article is required")
    for article in articles:
        require(isinstance(article, dict), "Related article must be an object")
        known_fields(article, ("title", "url", "metered"), "Related article")
        text(article.get("title"), "article.title", 250)
        url = public_url(article.get("url"), "article.url")
        require(urlsplit(url).hostname == "equityandmarketsinsight.com", "Related articles must open on the main site")
        require(isinstance(article.get("metered"), bool), "Article must identify whether reading allowance applies")
        links.add(url)
    encoded(issue)  # Normalized public JSON must fit the reader's byte limit too.
    return issue, media, links


def require_public_dns(url):
    host = urlsplit(public_url(url, "URL")).hostname
    addresses = socket.getaddrinfo(host, 443, type=socket.SOCK_STREAM)
    require(addresses and all(ipaddress.ip_address(item[4][0]).is_global for item in addresses), "URL resolves to a non-public address")


class SafeRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        require_public_dns(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def fetch_public(url, *, json_body=False):
    require_public_dns(url)
    req = Request(url, headers={"User-Agent": "EquityMarketsQuizValidation/1.0", "Accept": "application/json" if json_body else "text/html,*/*"})
    try:
        with build_opener(SafeRedirect()).open(req, timeout=25) as response:
            require(200 <= response.status < 300, f"URL did not return success: {url}")
            body = response.read(MAX_JSON_BYTES + 1 if json_body else 1)
            if json_body:
                require(len(body) <= MAX_JSON_BYTES, "Live JSON is too large")
                return json.loads(body)
    except Exception as exc:
        if isinstance(exc, QuizError):
            raise
        raise QuizError(f"Public link check failed: {url}: {exc}") from exc


def summary(issue):
    fields = ("id", "title", "summary", "quiz_url", "week_ending", "release_at", "feature_until", "question_count", "cover", "status")
    result = {key: issue[key] for key in fields}
    result["data_url"] = PUBLIC_ROOT + "issues/" + issue["id"] + ".json"
    return result


def write_atomic(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".quiz-", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def write_set(changes):
    """Rollback all files in this local transaction if any replacement fails."""
    originals = {path: path.read_bytes() if path.exists() else None for path in changes}
    written = []
    try:
        for path, data in changes.items():
            write_atomic(path, data)
            written.append(path)
    except Exception:
        for path in reversed(written):
            if originals[path] is None:
                path.unlink(missing_ok=True)
            else:
                write_atomic(path, originals[path])
        raise


def stage(package, staging_root, repo, *, now=None):
    assert_external(package, repo)
    assert_external(staging_root, repo)
    issue, media, _ = validate_package(package, now=now)
    target = safe_path(staging_root, issue["id"])
    require(not target.exists(), "Staged edition already exists; do not overwrite a reviewed package")
    changes = {safe_path(target, "issue.json"): encoded(issue)}
    for name in media:
        changes[safe_path(target, "media/" + name)] = safe_path(package, "media/" + name).read_bytes()
    write_set(changes)
    return {"status": "staged", "path": str(target), "issue_sha256": digest(issue)}


def publish_data(package, repo, *, now=None, link_checker=fetch_public):
    now = now or datetime.now(timezone.utc)
    assert_external(package, repo)
    issue, media, links = validate_package(package, now=now)
    dest = safe_path(repo, "knowledge-quizzes/issues/" + issue["id"] + ".json")
    index_path = safe_path(repo, "knowledge-quizzes/index.json")
    index = load_json(index_path)
    require(index.get("schema_version") == 1 and isinstance(index.get("issues"), list), "Invalid archive index")
    if dest.exists():
        require(load_json(dest) == issue, "A published edition cannot be silently overwritten; issue a dated correction")
        entries = [entry for entry in index["issues"] if isinstance(entry, dict) and entry.get("id") == issue["id"]]
        require(entries == [summary(issue)], "Published issue and archive index disagree; review and repair explicitly")
        for name in media:
            published = safe_path(repo, "knowledge-quizzes/media/" + issue["id"] + "/" + name)
            require(published.is_file() and published.read_bytes() == safe_path(package, "media/" + name).read_bytes(), "Published media cannot be silently overwritten")
        return {"status": "unchanged", "id": issue["id"], "issue_sha256": digest(issue)}
    require(instant(issue["release_at"], "release_at") <= now < instant(issue["feature_until"], "feature_until"), "Publishing data is allowed only during this edition's release weekend")
    for url in sorted(links):
        link_checker(url)
    require(all(isinstance(x, dict) and x.get("id") != issue["id"] for x in index["issues"]), "Archive index already contains this edition")
    index["issues"].append(summary(issue))
    index["issues"].sort(key=lambda x: x["week_ending"], reverse=True)
    changes = {}
    for name in sorted(media):
        out = safe_path(repo, "knowledge-quizzes/media/" + issue["id"] + "/" + name)
        require(not out.exists(), "Refusing to overwrite existing media")
        changes[out] = safe_path(package, "media/" + name).read_bytes()
    changes[dest] = encoded(issue)
    changes[index_path] = encoded(index)
    write_set(changes)
    return {"status": "data-published-locally", "id": issue["id"], "issue_sha256": digest(issue), "next": "Push data, verify the live quiz, then activate with the browser receipt"}


def activate(issue_id, repo, receipt_path, *, now=None, live_fetcher=fetch_public):
    now = now or datetime.now(timezone.utc)
    require(isinstance(issue_id, str) and ISSUE_RE.fullmatch(issue_id), "Invalid issue ID")
    assert_external(receipt_path, repo)
    issue = load_json(safe_path(repo, "knowledge-quizzes/issues/" + issue_id + ".json"))
    require(instant(issue["release_at"], "release_at") <= now < instant(issue["feature_until"], "feature_until"), "Activation is allowed only during this edition's release weekend")
    receipt = load_json(receipt_path)
    require(receipt.get("issue_id") == issue_id and receipt.get("issue_sha256") == digest(issue), "Receipt must identify the exact issue data")
    require(receipt.get("page_url") == issue["quiz_url"], "Receipt must verify the public direct quiz URL")
    verified = instant(receipt.get("verified_at"), "receipt.verified_at")
    require(instant(issue["release_at"], "release_at") <= verified <= now and now - verified <= timedelta(hours=2), "Live browser verification must be from this release and no more than two hours old")
    require(receipt.get("observed_question_ids") == [q["id"] for q in issue["questions"]], "Receipt must observe every question in order")
    require(receipt.get("observed_title") == issue["title"] and type(receipt.get("correct_run_score")) is int and receipt["correct_run_score"] == 10 and type(receipt.get("wrong_run_score")) is int and receipt["wrong_run_score"] == 0, "Receipt must verify the title and full correct/incorrect scoring")
    checks = receipt.get("checks", {})
    require(all(checks.get(k) is True for k in LIVE_CHECKS), "Live browser acceptance checks are incomplete")
    live = live_fetcher(PUBLIC_ROOT + "issues/" + issue_id + ".json", json_body=True)
    require(live == issue, "Public issue data does not match the tested local edition")
    path = safe_path(repo, "knowledge-quizzes/weekly.json")
    manifest = load_json(path)
    require(manifest.get("schema_version") == 1, "Invalid weekly manifest")
    current = manifest.get("issue")
    require(not current or current["week_ending"] <= issue["week_ending"], "Cannot replace a newer weekly edition")
    expected = {"schema_version": 1, "issue": summary(issue)}
    if manifest == expected:
        return {"status": "unchanged", "id": issue_id}
    write_atomic(path, encoded(expected))
    return {"status": "activated-locally", "id": issue_id, "next": "Push weekly.json and verify the homepage banner"}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    for name in ("validate", "stage", "publish-data"):
        cmd = commands.add_parser(name)
        cmd.add_argument("package", type=Path)
        cmd.add_argument("--now", help="Explicit zoned ISO time, for repeatable checks")
        if name != "validate":
            cmd.add_argument("--repo", type=Path, required=True)
        if name == "stage":
            cmd.add_argument("--staging-root", type=Path, required=True)
        if name == "validate":
            cmd.add_argument("--check-links", action="store_true")
    cmd = commands.add_parser("activate")
    cmd.add_argument("issue_id")
    cmd.add_argument("--repo", type=Path, required=True)
    cmd.add_argument("--receipt", type=Path, required=True)
    cmd.add_argument("--now")
    args = parser.parse_args(argv)
    try:
        now = instant(args.now, "now") if args.now else datetime.now(timezone.utc)
        if args.command == "validate":
            issue, media, links = validate_package(args.package, now=now)
            if args.check_links:
                for url in sorted(links):
                    fetch_public(url)
            result = {"status": "valid", "id": issue["id"], "media_count": len(media), "link_count": len(links), "links_checked": args.check_links, "issue_sha256": digest(issue)}
        elif args.command == "stage":
            result = stage(args.package, args.staging_root, args.repo, now=now)
        elif args.command == "publish-data":
            result = publish_data(args.package, args.repo, now=now)
        else:
            result = activate(args.issue_id, args.repo, args.receipt, now=now)
        print(json.dumps(result, ensure_ascii=False))
        return 0
    except (QuizError, OSError, KeyError, TypeError) as exc:
        print(json.dumps({"status": "failed", "error": str(exc)}), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
