# Publishing

Steps for publishing this package to npm / GitHub.

## 1. Checks that must pass before publishing

```sh
npm test           # unit tests (node --test "test/**/*.test.ts")
npm run compat     # compatibility check against the Excel oracle results
npm run audit      # commercial-compatibility audit (scripts/verify-commercial.ts)
npm pack --dry-run # confirm which files would actually be published
```

Publish only after all of them pass and the `npm pack --dry-run` file list is what you intend.

## 2. Bundled files and .gitignore

Which files are bundled is decided by the `files` field in `package.json`:

```json
"files": ["src", "bin", "README.md", "LICENSE", "docs"]
```

- `.npmignore` is not used; the `files` field acts as the allowlist.
- Anything not listed (`test/`, `oracle/`, `bench/`, `scripts/`, `tsconfig.json`, ...) is excluded from the published tarball.
- `oracle/` contains large xlsx / results JSON files, but it is not in `files`, so it stays out of the tarball.
- `.gitignore` (`node_modules/`, `*.log`, and build artifacts such as `bindings/rust/target/`) is for keeping things out of git; it is independent of what npm bundles. Still, `.gitignore`-style exclusions also apply inside directories listed in `files`, so do not put unintended files there.
- `package.json`, `README.md` and `LICENSE` are always included by npm regardless of the `files` field.

## 3. Versioning

Follow [Semantic Versioning](https://semver.org/) (`MAJOR.MINOR.PATCH`).

- 0.x (currently `0.1.0`): early development; breaking changes may ship in a MINOR.
- Breaking API changes / removing compatibility: MINOR (while 0.x) or MAJOR (from 1.0)
- Backward-compatible features: MINOR
- Bug fixes: PATCH

Bump the version:

```sh
npm version patch   # or minor / major
```

`npm version` updates `package.json`, commits, and creates a tag (`v0.1.1`).

## 4. Push to GitHub

```sh
git add -A
git commit -m "chore: prepare package for OSS release"
git remote add origin https://github.com/momomomotekito-byte/xlcompat.git   # first time only
git branch -M main
git push -u origin main
git push --tags
```

Update `repository` / `bugs` / `homepage` in `package.json` to match the real repository;
they currently use the `github.com/example/xlcompat` placeholder.

## 5. Publish to npm

```sh
npm login
npm publish --dry-run   # final check (optional)
npm publish             # publish (0.x goes to the latest tag by default)
```

- `--access public` is unnecessary unless the package is scoped (`@scope/xlcompat`).
- For pre-releases, use `npm publish --tag next` so `latest` is not polluted.

## 6. Checklist

- [ ] `npm test` / `npm run compat` / `npm run audit` pass
- [ ] `npm pack --dry-run` contains no `oracle/` or `node_modules/`
- [ ] `LICENSE` (Apache-2.0) and `README.md` are in the tarball
- [ ] `version` in `package.json` was bumped
- [ ] `repository` / `bugs` / `homepage` in `package.json` point at the real repository
- [ ] Pushed to GitHub
