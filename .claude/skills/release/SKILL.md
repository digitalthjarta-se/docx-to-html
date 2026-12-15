---
name: release
description: Create a new release of docx-to-html, with a version tag and user-friendly release notes. Publishing the GitHub release triggers the NuGet publish workflow. Use when asked to "make a release", "släpp en ny version", or /release.
argument-hint: "[major|minor|patch|x.y.z] [prerelease]"
disable-model-invocation: true
---

# Release docx-to-html

A release is a GitHub release with a tag `vX.Y.Z`. Publishing it runs `.github/workflows/release.yml`, which builds, tests, packs and pushes both packages to nuget.org with version `X.Y.Z`. Releases are only made on request, never automatically.

## 1. Check the state

```sh
git fetch origin --tags
git status --short
git rev-parse --abbrev-ref HEAD
git log -1 --format=%H origin/main
```

Stop and tell the user if there are uncommitted changes. The release is always cut from `origin/main`, whatever branch is checked out. Check that CI on the latest `main` commit passed:

```sh
gh run list --branch main --workflow ci.yml --limit 1
```

## 2. Find what is new

```sh
LAST=$(git describe --tags --abbrev=0 --match 'v*' origin/main 2>/dev/null)
git log --no-merges --format='%h %s%n%b' ${LAST:+$LAST..}origin/main
```

If there is no earlier tag this is the first release: summarize what the package does today, using `readme.md`, instead of listing commits.

For PRs since the last tag, read titles and bodies for context:

```sh
gh pr list --state merged --base main --limit 50 --json number,title,body,mergedAt,url
```

Keep only PRs merged after the last tag's date (`git log -1 --format=%cI $LAST`).

## 3. Choose the version

Use the argument if one was given (`major`, `minor`, `patch` or an explicit `x.y.z`). Otherwise propose one with SemVer:

- **major**: breaking changes to the public library API (`Converter`, `ConversionResult`, `ConversionOptions`, `Exporter`, `ExportOptions`), CLI options or exit codes, or HTML output that users rely on changes in an incompatible way.
- **minor**: new features, new options, new supported Word constructs.
- **patch**: bug fixes and internal changes only.

While the version is `0.x`, breaking changes bump minor. A prerelease (argument `prerelease`) gets a suffix such as `-beta.1` and is created with `--prerelease`.

## 4. Write the release notes

Write for people who use the package, not for the developers. Default language: English (nuget.org is public), unless the user asks for another.

- Start with one or two sentences on the main news.
- Then sections, only those that have content: **New**, **Improved**, **Fixed**, **Breaking changes** (with what users must change).
- One line per change, describing the effect for the user. Group several commits about the same thing into one line.
- Leave out refactoring, tests, CI and other internal work unless it changes behavior.
- Link PRs as `(#12)` at the end of a line.
- End with the install lines:

  ```
  dotnet add package <library package id> --version X.Y.Z
  dotnet tool install --global <CLI package id> --version X.Y.Z
  ```

  Read the package IDs from `<PackageId>` in `src/DocxToHtml/DocxToHtml.csproj` and `src/DocxToHtml.Cli/DocxToHtml.Cli.csproj`.

Save the notes to a temporary file, for example `/tmp/release-notes.md`.

## 5. Confirm, then create

Show the user the version, the tag and the full release notes, and wait for an explicit yes. Publishing to nuget.org cannot be undone (a version can only be unlisted).

Then create the release on `main`:

```sh
gh release create vX.Y.Z --target main --title "vX.Y.Z" --notes-file /tmp/release-notes.md
```

Add `--prerelease` for prereleases. Do not create the tag with `git tag`/`git push` separately: `gh release create` makes the tag.

## 6. Follow the publish

```sh
gh run list --workflow release.yml --limit 1
gh run watch <run-id> --exit-status
```

Report the release URL and whether the NuGet publish succeeded. If it failed, show the failing step's log (`gh run view <run-id> --log-failed`). A failed run can be re-run with `gh run rerun <run-id>`; the push uses `--skip-duplicate`, so packages already published are skipped.
