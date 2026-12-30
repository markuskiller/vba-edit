# Contributing to vba-edit

Pull requests are welcome. **Always target [`dev`](https://github.com/markuskiller/vba-edit/tree/dev), never `main`.**

1. Start your branch from `dev`. When [forking on GitHub](https://github.com/markuskiller/vba-edit/fork), uncheck **Copy the `main` branch only** to include `dev`.
2. In the pull request, select **base repository** `markuskiller/vba-edit` and **base** `dev`. Already opened against `main`? We can retarget it. No need to open another PR.
3. Tell us what changed, why, and what you tried. A short example is enough. If you couldn't test it, say so.

## Keep reviews easy

Aim for one change per PR. For example, introduce a shared CLI helper first, then switch one Office app at a time. Sourcery reviews the whole PR, even across multiple commits.

AI-assisted changes are welcome. Review the diff and leave unrelated cleanup out. If splitting is awkward, open a draft and point us to the best place to start. We can help split it.

## What we handle

We can help with tests, Office checks and translations. We'll handle release notes, version numbers and packaging. You don't need to respond to every bot suggestion.

**Optional** — Run the unit tests on Windows without opening Office. From the repository root, use [uv](https://docs.astral.sh/uv/).

```powershell
uv run --locked --isolated --extra dev python -m pytest
```

For bigger ideas, an [issue](https://github.com/markuskiller/vba-edit/issues) can help us spot overlapping work. It's optional. Bug reports and examples are welcome too. Remove sensitive data and [report security issues privately](SECURITY.md).
