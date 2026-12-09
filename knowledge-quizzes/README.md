# Weekly quiz content and publication

This directory contains **released content only**. No edition exists yet. `weekly.json` deliberately starts with `issue: null` and `index.json` with an empty archive. The homepage continues to show the weather until an edition passes the live checks.

The permanent app route is `https://equityandmarketsinsight.com/KnowledgeQuizzes?quiz=week-YYYY-MM-DD`, where the date is the Friday covered. Existing five-question quizzes and the separate `/Quizzes` tool are unaffected.

## Data contract

- `index.json`: `{ "schema_version": 1, "issues": [summary, ...] }`, newest Friday first.
- `weekly.json`: `{ "schema_version": 1, "issue": summary | null }`.
- `issues/week-YYYY-MM-DD.json`: the complete edition described by `issue.schema.json`.
- `media/week-YYYY-MM-DD/`: raster artwork referenced by that edition.
- A summary includes `id`, `title`, `summary`, `quiz_url`, `week_ending`, `release_at`, `feature_until`, `question_count`, `cover`, `status` and `data_url`.

Times include an offset. Release is Saturday **08:00 Europe/London**; the homepage feature ends Monday **00:00 Europe/London**. The IANA zone handles the clock changes. A December edition uses `+00:00`; a summer edition normally uses `+01:00`. Questions and artwork remain archived after the homepage feature ends.

Every weekly edition has ten questions. Each has four options with distinct stable IDs, exactly one `correct_option_id`, an explanation, dated public sources, and one relevant visual. Optional option-specific `feedback` explains a chosen distractor. `follow_up_to` may refer to an earlier question but does not branch the score or navigation. The result links use the edition's `related_articles` for every reader, regardless of score.

Question `kind` is `fact`, `mechanism`, or `attributed_view`. The last requires an `attribution` with `name`, `role` and ISO `statement_date`; the prompt must name whose view it asks about. Readers' own opinions are not scored. General mechanisms must state the necessary assumptions. `sources[].supports` explains what each source substantiates. Sources may have an ISO `published_at` date; all need an ISO zoned `accessed_at` timestamp.

Visual `kind` is `illustration`, `photo` or `chart`; `generated` is explicit. Generated scenes are illustrations, not documentary photographs. Charts must be plotted from real or clearly labelled hypothetical data, with `generated: false`, source URLs and accessible `data: {x_label, y_label, unit, points:[{label,value}]}`. Do not use image generation to invent chart geometry. A photo requires a source URL. Captions and alternative text remain necessary even when the image looks self-explanatory.

## Private Friday preparation

Use Python 3.11 or later. Windows needs the `tzdata` package if `ZoneInfo('Europe/London')` is unavailable. The validator otherwise uses the standard library.

Prepare a directory **outside every public checkout**, for example:

```
C:/MasterControl/output/weekly-quizzes/drafts/week-YYYY-MM-DD/
  issue.json
  media/
    cover.png
    question-01.png
    ...
```

Image URLs in `issue.json` already use their eventual public paths:
`https://pezperry.github.io/equity-blog/knowledge-quizzes/media/week-YYYY-MM-DD/cover.png`.
The validator maps these URLs to `media/<filename>` inside the private package. PNG, JPEG and WebP are accepted; SVG, remote media, nested filenames, traversal paths and symlinks are refused.

The package's `status: "published"` describes the final artifact; it does not publish anything. It stays private until Saturday. Record review booleans only after actually checking sources, the one-best-answer test, visual meaning and article links. The Friday content cutoff must precede the review.

```powershell
python scripts/quiz_pipeline.py validate PRIVATE_PACKAGE --check-links
python scripts/quiz_pipeline.py stage PRIVATE_PACKAGE --staging-root PRIVATE_STAGING_ROOT --repo CHECKOUT
```

`stage` copies only the reviewed JSON and referenced media. It refuses to overwrite a previously staged edition. To revise a Friday draft, prepare a new private package location, validate it again and retain the previous review trail. Do not store drafts under this repository's public directories.

## Saturday data publication

```powershell
python scripts/quiz_pipeline.py publish-data STAGED_PACKAGE --repo CHECKOUT
```

This validates every question, the time window, local images and public source/article URLs. It writes immutable issue data, media and the archive index locally. It **does not change `weekly.json`**, commit or push. The operator then commits and pushes those files using the established repository publication procedure, waits for the public data, and tests the app's direct quiz URL anonymously.

An identical rerun is a no-op. An existing issue or media file with different content is refused; use an explicit reviewed correction process rather than silently rewriting an archived edition. A new issue cannot be released before Saturday 08:00 or after its weekend. A failed public source link prevents release; correct the source rather than bypassing the check.

## Live verification and homepage activation

Do not activate while the Base44 page lacks weekly-format support. Produce a receipt from the **actual live browser test**, outside this checkout:

```json
{
  "issue_id": "week-YYYY-MM-DD",
  "issue_sha256": "SHA returned by publish-data",
  "page_url": "https://equityandmarketsinsight.com/KnowledgeQuizzes?quiz=week-YYYY-MM-DD",
  "verified_at": "zoned ISO timestamp",
  "observed_title": "exact edition title",
  "observed_question_ids": ["q-01", "q-02", "q-03", "q-04", "q-05", "q-06", "q-07", "q-08", "q-09", "q-10"],
  "correct_run_score": 10,
  "wrong_run_score": 0,
  "checks": {
    "anonymous": true,
    "explanations": true,
    "visuals": true,
    "related_links": true,
    "keyboard": true,
    "retry": true
  }
}
```

This is a format example, **not evidence**. Never fill it with expected results or infer a pass from a successful build. Run the correct and incorrect attempts, inspect every explanation/image, test the keyboard flow and retry, and follow related links. The receipt must be at most two hours old and match the exact canonical JSON digest returned by the tool.

```powershell
python scripts/quiz_pipeline.py activate week-YYYY-MM-DD --repo CHECKOUT --receipt PRIVATE_RECEIPT
```

Activation also fetches the public issue JSON and compares it with the tested version. Only then does it update `weekly.json` locally. Commit/push that manifest and verify the homepage banner. If a route, image, source, app access or check fails, leave the previous manifest unchanged and report the problem. The homepage independently rejects stale or incomplete editions and restores weather on Monday; no Monday deployment is required.

## Verification and maintenance

```powershell
python -m unittest discover -s tests -p "quiz_pipeline_test.py" -v
```

`--now ZONED_ISO_TIME` is available on commands solely for deterministic tests and rehearsals in disposable checkouts. **Do not supply it to scheduled production releases**: production uses the clock. No command pushes or deploys. `publish-data` and `activate` perform public read-only HTTP checks; neither uses credentials. Protect publication with the existing single-writer repository workflow; do not run two publishers concurrently.

The technical validator cannot decide whether a question is interesting, whether an explanation overstates a cause, or whether artwork misrepresents events. Those remain editorial review requirements, not boxes to auto-fill. See `OPERATIONS.md` for the authorised weekly process and scheduling.
