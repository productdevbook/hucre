# Contributing

Thanks for looking. This is a short page — most of what you need is in the
code, and the rest is here.

## Getting set up

Use Bun 1.4.2 and Node.js 24 or newer.

```bash
bun install
bun run test        # lint + typecheck + vitest
```

`bun run test` runs lint, typechecking and Vitest. CI also checks coverage,
package contents and bundle sizes. `bun run dev` starts Vitest in watch mode.
See the [v2 module map](docs/V2.md#where-a-change-belongs) for the source
and tests behind each operation.

## What a change looks like here

**A test that fails before your fix.** Not "a test that passes after" —
the two are different, and only the first proves the change does
something. Say so in the PR: _"three of the five fail against `main`"_ is
the most useful sentence you can write.

**Keep comments rare.** If the code cannot express a constraint, explain
it in one line. Keep change history in the PR.

**No silently accepted options.** A typed field that is discarded is worse
than no field at all — that is why `WriteSheet.threadedComments` and
`CsvReadOptions.schema` were removed rather than left in place. If the
code cannot honour something, do not accept it.

## The registers

Several tests exist to fail when someone adds a field and forgets a place
that has to carry it. If one of these breaks, it is doing its job — fix
the thing it points at rather than the test:

| test                                  | guards                                                                                                  |
| ------------------------------------- | ------------------------------------------------------------------------------------------------------- |
| `test/xlsx-write-read-parity.test.ts` | every `WriteSheet` / `WriteOptions` field either round-trips or is registered one-way **with a reason** |
| `test/parity-statement.test.ts`       | the documented model fields, chart counts, write paths and edit policy for every `Sheet` field          |
| `test/clone-sheet-coverage.test.ts`   | `cloneSheet`, `cloneCell` and the worker serializer carry every field of `Sheet`, `Cell` and `Workbook` |
| `test/write-model.test.ts`            | `toWriteOptions` names every read-model field that has no write counterpart                             |
| `test/exports.test.ts`                | the public surface of each entry point                                                                  |

## Read/write parity

`docs/PARITY.md` is the statement of what hucre reads versus what it
writes. Document any new loss in the same PR. Check both an authored
workbook and a saved edit when changing package preservation. Record
user-visible changes in the [migration checks](docs/V2.md#migration-checks).

## Node 24 is the floor

Do not write code that has to work below it — see CLAUDE.md. `engines`,
the CI matrix and the release workflow all say 24, and they have to stay
in step.

## Platform neutrality

The library core uses Web APIs only — no `node:` imports, no `process`, no
`Buffer`. `tsconfig.json` sets `"types": []` so reaching for one is a
compile error rather than something that quietly works on your machine.
The CLI is the exception and is checked by `tsconfig.cli.json`.

Tests that read from disk belong in `tsconfig.cli.json`'s include list for
the same reason.

## Commits and PRs

Conventional commits — `fix(xlsx):`, `feat:`, `docs:`, `perf(csv):`. The
scope is the format or the module.

For the PR body, the shape that works is: what was wrong, shown with real
input and output; why the tests did not catch it; what landed; and what
you did **not** verify. That last one matters more than it sounds — most
of this library's output cannot be checked without Excel, and saying "I
did not open this in Excel" is more useful than implying you did.

## Performance claims

If a change is about speed or memory, measure it and put the numbers in
the PR, with the shape of the input and how many runs. One process per
measurement if you are quoting peak RSS — `maxRSS` is a high-water mark
for the whole process, so a second measurement in the same run inherits
the first one's peak.
