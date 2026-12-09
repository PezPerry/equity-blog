"""Publication safety tests use temporary packages, no production data or HTTP."""
import base64
import copy
from datetime import datetime, date, time, timedelta, timezone
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

MODULE = Path(__file__).resolve().parents[1] / "scripts" / "quiz_pipeline.py"
spec = importlib.util.spec_from_file_location("quiz_pipeline", MODULE)
qp = importlib.util.module_from_spec(spec)
spec.loader.exec_module(qp)
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")


class PipelineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.repo = self.root / "repo"
        (self.repo / "knowledge-quizzes").mkdir(parents=True)
        self.write(self.repo / "knowledge-quizzes/index.json", {"schema_version": 1, "issues": []})
        self.write(self.repo / "knowledge-quizzes/weekly.json", {"schema_version": 1, "issue": None})
        self.package = self.root / "private" / "draft"
        (self.package / "media").mkdir(parents=True)
        (self.package / "media/cover.png").write_bytes(PNG)
        self.issue = self.make_issue("2026-12-11")
        self.save()

    def write(self, path, data):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(qp.encoded(data))

    def save(self):
        self.write(self.package / "issue.json", self.issue)

    def make_issue(self, friday):
        day = date.fromisoformat(friday)
        release = datetime.combine(day + timedelta(days=1), time(8), qp.LONDON)
        self.now = release + timedelta(minutes=10)
        cutoff = datetime.combine(day, time(16, 30), qp.LONDON).isoformat()
        reviewed = datetime.combine(day, time(17), qp.LONDON).isoformat()
        issue_id = "week-" + friday
        src = qp.PUBLIC_ROOT + "media/" + issue_id + "/cover.png"
        q = {
            "id": "q-01", "kind": "mechanism", "prompt": "Why could a higher saving rate reduce spending?",
            "options": [{"id": x, "text": t} for x, t in zip("abcd", ("Saving is more attractive", "Every shop closes", "Wages double", "All prices are fixed"))],
            "correct_option_id": "a", "explanation": "Saving can become more attractive, all else equal.",
            "sources": [{"title": "Rates explainer", "url": "https://www.bankofengland.co.uk/explainers/interest-rates-and-bank-rate", "accessed_at": cutoff, "supports": "The incentive to save"}],
            "visual": {"kind": "illustration", "src": src, "alt": "A savings jar and shopping basket", "caption": "Illustration of saving and spending choices", "generated": True},
        }
        questions = [dict(copy.deepcopy(q), id=f"q-{i:02}") for i in range(1, 11)]
        return {
            "schema_version": 1, "id": issue_id, "title": "The week in markets", "summary": "Ten questions about the ideas behind the news.",
            "quiz_url": qp.QUIZ_ROOT + issue_id, "week_ending": friday, "release_at": release.isoformat(),
            "feature_until": datetime.combine(day + timedelta(days=3), time(), qp.LONDON).isoformat(),
            "content_cutoff": cutoff, "question_count": 10, "cover": {"src": src, "alt": "Editorial illustration"}, "status": "published",
            "questions": questions, "related_articles": [{"title": "Rates and markets", "url": "https://equityandmarketsinsight.com/LongReads/rates", "metered": True}],
            "review": dict(reviewed_at=reviewed, reviewer="Test fixture", **{k: True for k in qp.REVIEW_CHECKS}),
        }

    def publish(self):
        return qp.publish_data(self.package, self.repo, now=self.now, link_checker=lambda url: None)

    def receipt(self):
        receipt = {"issue_id": self.issue["id"], "issue_sha256": qp.digest(self.issue), "page_url": self.issue["quiz_url"],
                   "verified_at": self.now.isoformat(), "observed_title": self.issue["title"],
                   "observed_question_ids": [q["id"] for q in self.issue["questions"]],
                   "correct_run_score": 10, "wrong_run_score": 0, "checks": {k: True for k in qp.LIVE_CHECKS}}
        path = self.root / "private/receipt.json"
        self.write(path, receipt)
        return path, receipt

    def test_valid_package_and_separate_activation(self):
        result = self.publish()
        self.assertEqual(result["status"], "data-published-locally")
        self.assertIsNone(qp.load_json(self.repo / "knowledge-quizzes/weekly.json")["issue"])
        path, _ = self.receipt()
        result = qp.activate(self.issue["id"], self.repo, path, now=self.now,
                             live_fetcher=lambda *a, **k: self.issue)
        self.assertEqual(result["status"], "activated-locally")
        self.assertEqual(qp.load_json(self.repo / "knowledge-quizzes/weekly.json")["issue"]["id"], self.issue["id"])

    def test_future_release_does_not_write_public_issue(self):
        with self.assertRaisesRegex(qp.QuizError, "release weekend"):
            qp.publish_data(self.package, self.repo, now=self.now - timedelta(hours=12), link_checker=lambda url: None)
        self.assertFalse((self.repo / "knowledge-quizzes/issues").exists())

    def test_dst_start_and_end_use_london_time(self):
        for friday in ("2026-03-27", "2026-10-23"):
            with self.subTest(friday=friday):
                self.issue = self.make_issue(friday)
                self.save()
                qp.validate_package(self.package, now=self.now)
                self.issue["feature_until"] = self.issue["feature_until"][:19] + ("+00:00" if friday == "2026-03-27" else "+01:00")
                self.save()
                with self.assertRaisesRegex(qp.QuizError, "Monday"):
                    qp.validate_package(self.package, now=self.now)

    def test_cutoff_release_and_review_require_full_iso_timestamps(self):
        for field in ("content_cutoff", "release_at", "reviewed_at"):
            target = self.issue["review"] if field == "reviewed_at" else self.issue
            original = target[field]
            for malformed in (original.replace("T", " "), original[:16] + original[19:]):
                with self.subTest(field=field, timestamp=malformed):
                    target[field] = malformed
                    self.save()
                    with self.assertRaisesRegex(qp.QuizError, "ISO timestamp"):
                        qp.validate_package(self.package, now=self.now)
            target[field] = original

    def test_full_iso_timestamps_accept_z_and_fractional_seconds(self):
        self.assertEqual(qp.instant("2026-12-11T17:00:00Z", "test"),
                         qp.instant("2026-12-11T17:00:00+00:00", "test"))
        self.assertEqual(qp.instant("2026-12-11T17:00:00.125+00:00", "test").microsecond, 125000)

    def test_week_and_source_dates_reject_compact_calendar_dates(self):
        self.issue["week_ending"] = "20261211"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "YYYY-MM-DD"):
            qp.validate_package(self.package, now=self.now)
        self.issue["week_ending"] = "2026-12-11"
        source = self.issue["questions"][0]["sources"][0]
        source["published_at"] = "20261211"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "YYYY-MM-DD"):
            qp.validate_package(self.package, now=self.now)
        source["published_at"] = "2026-12-11"
        question = self.issue["questions"][0]
        question.update(kind="attributed_view", prompt="According to An Analyst, why could spending slow?",
                        attribution={"name": "An Analyst", "role": "Economist", "statement_date": "20261211"})
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "YYYY-MM-DD"):
            qp.validate_package(self.package, now=self.now)

    def test_issue_size_checks_normalized_public_bytes_before_writing(self):
        source = copy.deepcopy(self.issue["questions"][0]["sources"][0])
        source["supports"] = "é" * 1500
        self.issue["questions"][0]["sources"] = [source]
        while len((json.dumps(self.issue, ensure_ascii=False, indent=2) + "\n").encode("utf-8")) <= qp.MAX_JSON_BYTES:
            self.issue["questions"][0]["sources"].append(source)
        compact = json.dumps(self.issue, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.assertLessEqual(len(compact), qp.MAX_JSON_BYTES)
        (self.package / "issue.json").write_bytes(compact)
        with self.assertRaisesRegex(qp.QuizError, "Encoded JSON exceeds"):
            self.publish()
        self.assertFalse((self.repo / "knowledge-quizzes/issues").exists())

    def test_archive_growth_beyond_reader_limit_does_not_publish_partial_issue(self):
        entry = qp.summary(self.issue)
        entry.update(title="A" * 160, summary="B" * 500)
        entry["cover"] = dict(entry["cover"], alt="C" * 600)
        index = {"schema_version": 1, "issues": []}
        # Put the archive just under the public limit. The next valid entry tips it over.
        ordinal = 1
        while True:
            old_friday = date(2026, 12, 11) - timedelta(weeks=ordinal)
            next_entry = dict(entry, id="week-" + old_friday.isoformat(), week_ending=old_friday.isoformat())
            candidate = {"schema_version": 1, "issues": index["issues"] + [next_entry]}
            if len((json.dumps(candidate, ensure_ascii=False, indent=2) + "\n").encode("utf-8")) > qp.MAX_JSON_BYTES:
                break
            index = candidate
            ordinal += 1
        remaining = qp.MAX_JSON_BYTES - len(qp.encoded(index))
        # Use the final existing summary to leave less room than the new summary needs.
        index["issues"][-1]["summary"] += "D" * max(0, remaining - 20)
        index_path = self.repo / "knowledge-quizzes/index.json"
        self.write(index_path, index)
        original = index_path.read_bytes()
        with self.assertRaisesRegex(qp.QuizError, "Encoded JSON exceeds"):
            self.publish()
        self.assertEqual(index_path.read_bytes(), original)
        self.assertFalse((self.repo / "knowledge-quizzes/issues").exists())

    def test_wrong_weekday_and_question_count_are_refused(self):
        for field, value in (("week_ending", "2026-12-10"), ("question_count", 5)):
            with self.subTest(field=field):
                old = self.issue[field]
                self.issue[field] = value
                self.save()
                with self.assertRaises(qp.QuizError):
                    qp.validate_package(self.package, now=self.now)
                self.issue[field] = old

    def test_private_notes_and_unknown_fields_cannot_leak_into_release(self):
        self.issue["private_editor_notes"] = "Private draft commentary"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "outside the public contract"):
            self.publish()
        self.assertFalse((self.repo / "knowledge-quizzes/issues").exists())

    def test_duplicate_question_and_missing_correct_answer(self):
        self.issue["questions"][1]["id"] = "q-01"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "unique"):
            qp.validate_package(self.package, now=self.now)
        self.issue["questions"][1]["id"] = "q-02"
        self.issue["questions"][0]["correct_option_id"] = "missing"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "Correct answer"):
            qp.validate_package(self.package, now=self.now)

    def test_missing_image_and_traversal_are_refused(self):
        self.issue["cover"]["src"] = qp.PUBLIC_ROOT + "media/" + self.issue["id"] + "/../secret.png"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "filename"):
            qp.validate_package(self.package, now=self.now)
        self.issue["cover"]["src"] = self.issue["questions"][0]["visual"]["src"]
        self.save()
        (self.package / "media/cover.png").unlink()
        with self.assertRaisesRegex(qp.QuizError, "Missing image"):
            self.publish()

    def test_private_urls_and_non_https_are_refused(self):
        for url in ("https://127.0.0.1/a", "https://192.168.1.1/a", "https://10.0.0.2/a", "http://example.com/a", "https://user:password@example.com/a"):
            with self.subTest(url=url), self.assertRaises(qp.QuizError):
                qp.public_url(url, "test source")

    def test_failed_source_check_does_not_write_data(self):
        def fail(url):
            raise qp.QuizError("Source unavailable")
        with self.assertRaisesRegex(qp.QuizError, "Source unavailable"):
            qp.publish_data(self.package, self.repo, now=self.now, link_checker=fail)
        self.assertEqual(qp.load_json(self.repo / "knowledge-quizzes/index.json")["issues"], [])

    def test_idempotence_requires_matching_archive_and_media(self):
        self.publish()
        self.assertEqual(self.publish()["status"], "unchanged")
        self.write(self.repo / "knowledge-quizzes/index.json", {"schema_version": 1, "issues": []})
        with self.assertRaisesRegex(qp.QuizError, "archive index disagree"):
            self.publish()

    def test_published_edition_cannot_be_rewritten(self):
        self.publish()
        self.issue["title"] = "Rewritten title"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "silently overwritten"):
            self.publish()

    def test_draft_and_receipt_must_stay_private(self):
        with self.assertRaisesRegex(qp.QuizError, "outside"):
            qp.stage(self.package, self.repo / "drafts", self.repo, now=self.now)
        self.publish()
        path, receipt = self.receipt()
        public_receipt = self.repo / "receipt.json"
        self.write(public_receipt, receipt)
        with self.assertRaisesRegex(qp.QuizError, "outside"):
            qp.activate(self.issue["id"], self.repo, public_receipt, now=self.now)

    def test_missing_live_app_proof_cannot_activate(self):
        self.publish()
        path, receipt = self.receipt()
        receipt["checks"]["anonymous"] = False
        self.write(path, receipt)
        with self.assertRaisesRegex(qp.QuizError, "acceptance checks"):
            qp.activate(self.issue["id"], self.repo, path, now=self.now,
                        live_fetcher=lambda *a, **k: self.issue)
        self.assertIsNone(qp.load_json(self.repo / "knowledge-quizzes/weekly.json")["issue"])

    def test_changed_live_data_or_stale_receipt_cannot_activate(self):
        self.publish()
        path, receipt = self.receipt()
        with self.assertRaisesRegex(qp.QuizError, "does not match"):
            qp.activate(self.issue["id"], self.repo, path, now=self.now,
                        live_fetcher=lambda *a, **k: dict(self.issue, title="Different"))
        with self.assertRaisesRegex(qp.QuizError, "two hours"):
            qp.activate(self.issue["id"], self.repo, path, now=self.now + timedelta(hours=3),
                        live_fetcher=lambda *a, **k: self.issue)

    def test_generated_chart_is_refused(self):
        visual = self.issue["questions"][0]["visual"]
        visual["kind"] = "chart"
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "never generated"):
            qp.validate_package(self.package, now=self.now)

    def test_attributed_view_must_name_the_source_in_question(self):
        question = self.issue["questions"][0]
        question["kind"] = "attributed_view"
        question["attribution"] = {"name": "An Analyst", "role": "Economist", "statement_date": "2026-12-11"}
        self.save()
        with self.assertRaisesRegex(qp.QuizError, "prompt must name"):
            qp.validate_package(self.package, now=self.now)


if __name__ == "__main__":
    unittest.main()
