---
description: Draft a dated changelog entry from changes since the last release.
agent: agent
argument-hint: "[version]"
---

Prepare the next SpreadsheetGen changelog entry. This prompt only edits
`CHANGELOG.md`; it must never create or push a Git tag, publish a package, or
create a GitHub Release.

1. Establish the release range:
   - Find the latest released `vX.Y.Z` tag, checking local tags and `origin`.
   - If tags are unavailable, check GitHub Releases with `gh` when available.
   - If tags and GitHub Releases are unavailable, check the latest stable
     SpreadsheetGen version on NuGet and use its repository commit metadata
     as the baseline when available.
   - Do not assume the whole repository history is unreleased. If there is no
     trustworthy prior release boundary, ask the user which release or commit
     to use as the baseline before editing.
   - Review commit subjects and bodies from the baseline through `HEAD`.
     Inspect relevant diffs or pull request details only when needed to
     understand an ambiguous commit. Exclude changes that were later reverted
     or are not present in the current code. Do not include duplicate merge
     summaries.

2. Group verified changes under only the headings that have entries:
   - `Features & Improvements` for user-facing capabilities and improvements
   - `Bug Fixes` for corrected behavior
   - `Tests` for test-only work
   - `CI` for build, automation, pipeline behavior, and GitHub Actions dependency updates
   - `Chores` for maintenance and non-product dependency/tooling version bumps other than GitHub Actions
   Mark incompatible changes inline under the relevant category rather than
   creating a separate `Breaking Changes` section.
   Mark security-related changes inline under the relevant category rather
   than creating a separate `Security` section.
   Keep descriptions concise and user-facing. Do not invent behavior, issue
   numbers, or pull request references. Use the commit subject for a clear,
   single-change commit, lightly editing for readability if needed. Combine
   repeated version bumps for the same package into one bullet showing the
   overall version range and linking every update commit. Combine other commits
   only when they are closely related to the same topic; summarize them with
   one concise custom description rather than concatenating commit subjects,
   and link every included commit. Within each category, order entries by
   commit date from oldest to newest; place a grouped entry by its earliest
   included commit, and keep the commits within it chronological. Keep unrelated
   commits separate. Do not list routine commits that have no meaningful
   release note.
   Link each bullet to its supporting commit using a short commit hash, for
   example, ``[`abc1234`](https://github.com/Tsingis/spreadsheetgen/commit/abc1234)``.
   For grouped changes, link all directly relevant commits. Never invent a
   commit hash or link to uncommitted changes.

3. Choose the release version:
   - Use a version supplied by the user, normalizing an optional leading `v`.
   - Otherwise, recommend the next SemVer version from the latest released
     version and the changes found: major for breaking changes, minor for
     compatible features, patch for fixes or maintenance.
   - Show the proposed version, date, and grouped notes, then ask the user to
     confirm before editing when the version or release boundary is uncertain.
   - Use the actual release date in `YYYY-MM-DD` form. Ask rather than guess if
     the release date is not known.

4. After the version and date are confirmed, update `CHANGELOG.md`:
   - Reconcile the history summary with existing release entries so changes
     are represented once, not duplicated.
   - Insert the new release section after `# Changelog` and before older
     releases, using `## X.Y.Z (YYYY-MM-DD)`.
   - Add grouped notes as `###` sections with `-` bullets, and preserve older
     release sections and their wording.
   - Do not add an `Unreleased` section; the changelog contains released
     versions only.

5. Summarize the version/date used, the groups added, and the commits or pull
   requests covered. Do not stage or commit the changelog.
