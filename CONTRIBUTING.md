# Contributing

Thanks for wanting to help.

## Requirements

- Node.js 22.6 or newer (the code runs TypeScript natively through Node's type stripping).
- No other dependencies are needed for the tests.

## Development

```bash
git clone https://github.com/momomomotekito-byte/xlcompat.git
cd xlcompat
npm test
```

`npm test` runs the whole suite. It needs no `npm install`, because the library has zero runtime dependencies.

Useful scripts:

| Command | What it does |
|---|---|
| `npm test` | Run every test |
| `npm run cli -- eval "=SUM(1,2,3)"` | Run the CLI from source |
| `npm run audit` | Check that the documented commercial features work |
| `npm run bench` | Benchmark the hot paths |
| `npm run build` | Compile to `dist/` (only needed for publishing) |

## Guidelines

- Keep the zero-dependency policy in `src/`: only Node's standard library.
- Add a test for every behavior change. Tests use `node:test` and live in `test/`.
- The engine is verified against real Excel output (`oracle/`). If you change a calculation, explain in the PR why it matches Excel.
- Follow the existing style: `.ts` extensions in imports, `import type` for type-only imports, no `enum`/`namespace`/parameter properties.
- Do not commit generated files (`dist/`, `node_modules/`, build output).

## Pull requests

1. Describe the problem, not only the change.
2. Include the command output you used to verify it (`npm test`, and a snippet showing before/after if relevant).
3. Keep unrelated changes out of the PR.
