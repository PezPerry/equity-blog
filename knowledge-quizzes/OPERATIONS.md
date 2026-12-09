# Weekly market quiz: operating brief

Agreed with Mickey in the CW-04 chat on 9 December 2026. This brief supersedes the old requirement to invite readers to quizzes at the end of articles. The primary entry is the quiz section, with a weekend homepage feature. The purpose is enjoyable, exploratory learning for interested retail investors and a reason to return to the website.

## Reader experience

- Preserve the existing three five-question knowledge quizzes and their direct links. Preserve the separate company-data quiz at `/Quizzes`.
- One standard level, untimed, multiple choice, no text entry, no mandatory sign-in and no saved individual attempts. Original and weekly quizzes remain free.
- Weekly editions have ten questions. Ask about direction, mechanisms and plausible causes rather than obscure financial figures. A question may introduce a follow-up about the same story.
- Score each first submitted answer once. After each answer, show useful reasoning and a relevant visual. Explain why a selected distractor is wrong where that adds value.
- At the end show the score, all explanations, another-quiz choice and the same related reading for every reader. Scores never determine access or reading links. Mention that article allowances may apply beside reading links. Do not promise deeper member-only quizzes that do not exist.
- Questions and images must remain understandable using keyboard, screen reader, zoom and without colour. Numerical charts need accessible data and accurate axes/units; decorative art does not replace explanation text.

## Schedule and locations

Use Europe/London throughout, including British Summer Time. Friday preparation starts at 16:30. Saturday release starts at 08:00. The homepage feature ends at Monday 00:00; client-side date checks restore the existing weather automatically. Initial intended edition: week ending Friday 11 December 2026, released Saturday 12 December 2026.

The permanent source repository is `PezPerry/equity-blog`. The implementation checkout is `C:/Users/micke/.codex/worktrees/cw04-weekly-quizzes/equity-blog`. Find the current clean checkout and branch before every change; never reset or overwrite someone else's work. Read `C:/Master Control/System/AGENTS.md` and `C:/Master Control/System/Control/watcher.md`; respect a paused/stopped owner control. After committing only the intended quiz files, fetch `origin main`, rebase the local branch on `origin/main`, run the affected checks, then use `git push origin HEAD:main` without force. If another process pushes first, fetch/rebase and recheck the affected changes. Check live deployment and keep backups outside the public repository.

Keep drafts, source extracts, review notes and verification receipts outside the served repository at `C:/MasterControl/output/weekly-knowledge-quizzes/<Friday-date>/`. Use `draft/issue.json` and `draft/media/` for a complete publication package. Do not commit draft news questions, private research, credentials or test fixtures as published content. Public files are the checked issue, its media, the archive index and weekly homepage manifest.

The Base44 app is `69baa56bf9da52b99c1eca76`, serving `/KnowledgeQuizzes`. The revised app must be installed and tested before a weekly feature is activated. At setup, the Base44 connector required reauthentication and the CLI was signed out. Recheck access at execution time; never work around an authentication failure with copied tokens or credentials. If unavailable, preparation may continue, but release must report the concrete blocker and keep the last working homepage experience.

## Friday preparation

1. Check the edition date and whether a reviewed draft or released edition already exists. Resume that edition; do not generate or publish duplicates. Refresh the source repository and read this brief plus `README.md` for the content schema and CLI commands.
2. Use current public sources, prioritising issuer announcements, official releases and clearly attributed analysis. Review the site's relevant articles and actual graphics. Select several useful developments from the current week; the aim is understanding, not headline memorisation. Record a precise `content_cutoff` and source access/publication dates. Friday afternoon is a cutoff, not a claim to cover the later US close.
3. Write ten questions with four plausible choices and exactly one defensible correct answer under stated assumptions. Separate evidence, attributed forecasts and hypothetical examples. A person's opinion is not objectively correct; an attributed-view question must ask what the named source said or what reasoning follows from stated assumptions. Do not invent Mickey's opinions or an overall investment conclusion.
4. For each question include an explanation, source support and a visual that helps with that explanation. Reuse a relevant visual across a question/follow-up pair where appropriate. Use actual plotted data for charts, retaining units, labels, dates and sources. Do not present image-generated marks as chart data. Clearly label hypothetical examples, check arithmetic, and use each market's own currency.
5. Generate a coherent, layered editorial photo illustration for the week's cover, following the imagegen skill and built-in image tool. Base recognisable people, places, products and symbols on the selected sourced stories. Label it as an editorial illustration; do not imply it is a photograph of a real meeting, event or emotional reaction. Keep the focal subjects legible on mobile. Put live title/button text in HTML, not baked into the image. Save the final image in the edition package and inspect it. No stock-image purchasing, paid ads or extra API spend is authorised by this brief.
6. Link to relevant existing website articles that actually load. Do not invent article URLs or create an unrelated article just to fill a link. Use the same reading list for every score. Check whether the article is metered and show the appropriate note.
7. Validate the complete package with the repository CLI. Independently review one-best-answer wording, source support, arithmetic, alt text, image relevance and article links before setting review fields. Record what was checked; a successful schema check is not an editorial review. Prepare optional social wording locally only. Automatic social posting is not part of this schedule.
8. Save a concise preparation receipt recording the edition ID, content cutoff, source/visual checks, package hash and any unresolved issues. A draft remains private until the Saturday release.

## Saturday release

1. Read the preparation receipt and package. Verify the London date and release time, and check whether that exact edition has already been published. If the Friday job did not produce a valid complete package, finish the authorised preparation or report why it cannot safely be completed; do not publish placeholders or relabel an old quiz as this week's.
2. Check the existing Base44 knowledge quiz route supports weekly editions. If the new app patch still needs installation, complete and verify that authorised integration through a functioning authenticated connection first. Preserve app auth, account, subscription, routing and the company-data quiz.
3. Use the publication CLI to validate and publish the immutable issue data/media and archive index, then commit only the intended files, fetch/rebase and push normally. Wait for the public files to serve the expected content. Publishing data does not activate the homepage banner.
4. Open the real signed-out direct quiz URL. Complete all ten questions, checking explanations, image loading, retry and onward links; verify all-correct gives 10/10 and all-wrong gives 0/10. Inspect mobile widths, keyboard focus and screen-reader feedback. Record genuine observations in the private verification receipt tied to the exact issue hash; never manufacture a receipt from an expected result.
5. Only after the live app and issue checks pass, activate the weekly manifest using the CLI and verification receipt. Commit/push the manifest, verify its live contents and the actual homepage feature. Check a weekday/date-boundary test to confirm weather restoration. Do not bypass the activation checks because a schedule is running late.
6. Save a release receipt with source commit, issue URL, manifest state and checks. Report meaningful completion or a concrete failure in the CW-04 chat. Retries must be idempotent. If any dependency fails, preserve the existing weather and working quizzes; do not quietly mark the whole release successful.

## Maintenance

Keep dated editions accessible from the archive. Do not silently revise past questions when the world changes; add a visible correction with a new content revision if a factual error needs repair. No new analytics, email collection, score storage, paid promotion or automated outreach is implied. Use existing consented aggregate measures only if already available. The homepage independently rejects future, stale, invalid or missing issues and broken artwork.
