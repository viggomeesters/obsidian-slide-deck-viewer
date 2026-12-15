# Contributing

Keep changes aligned with the read-only inspection scope.

Before opening a pull request:

```bash
npm ci
./scripts/check.sh
```

`./scripts/check.sh` is the one local check: manifest and version rules, a clean `npm ci`, build, tests, Obsidian lint, bundle and privacy scans, and the type check. It needs Node with npm and `jq`, and checks the working tree, so commit or stash first. Enable the pre-push hook once per clone:

```bash
git config core.hooksPath .githooks
```

After publishing a release, `./scripts/check.sh --release` (needs `gh`) verifies it: tag without `v`, not a draft, the assets and the manifest version.

Before a community submission, also run `npm run community:check`.

Do not add network services, cloud conversion, external app launch, macro execution, or write-back support without a separate design review.

