# Releasing

This repo can publish downloadable GitHub release packages from version tags.

## What The Workflow Builds

When you push a tag such as `v0.1.0`, GitHub Actions builds self-contained zip packages for:

- `win-x64`
- `osx-arm64`
- `linux-x64`

Each package includes:

- the published app binaries
- `LICENSE`
- the operator runbook as `RUNBOOK.md`
- sample config files

## Recommended Release Process

1. Make sure your latest docs and code are committed on `main`.
2. Create a version tag.
3. Push the tag to GitHub.
4. Wait for the `Build Release Packages` workflow to finish.
5. Open the GitHub release and review the generated assets.
6. Add short release notes describing what changed and who the build is for.

## Commands

Create and push a tag:

```bash
git checkout main
git pull
git tag v0.1.0
git push origin v0.1.0
```

If you need an annotated tag instead:

```bash
git tag -a v0.1.0 -m "First public release"
git push origin v0.1.0
```

## Suggested Release Notes Format

Use short notes like:

```text
Initial public release of SharePoint Page Migrator.

Includes:
- self-contained builds for Windows, macOS Apple Silicon, and Linux
- sanitized sample configuration files
- operator runbook and pilot checklist

Recommended usage:
- test only against a sandbox SharePoint Online destination first
- keep destination cleanup disabled for the first trial
```

## Important Notes

- The current workflow is intended for GitHub-hosted builds and downloadable zip artifacts.
- If you later want MSI, PKG, or signed installers, that is a separate packaging step.
- Before publishing releases broadly, make sure you are comfortable with the code/IP permissions for public distribution.
