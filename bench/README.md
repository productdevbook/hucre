# bench

Reproducible measurements for the claims in the README, and for anyone
changing a hot path.

```bash
bun run build     # bench runs against dist/, which is what users get
bun run bench     # XLSX scenarios in bench/index.mjs, one process each
```

Or one at a time:

```bash
node bench/write.mjs writeXlsxStream 300000
node bench/write.mjs writeOds 100000
node bench/write.mjs writeOdsStream 100000
node bench/write.mjs OdsStreamWriter 100000
node bench/read.mjs streamXlsxRows high-cardinality
node bench/read.mjs streamXlsxRowsMaxRows high-cardinality
node bench/read.mjs streamXlsxRowsSlow high-cardinality
node bench/read.mjs openXlsx low-cardinality 20000
node bench/read.mjs editXlsx low-cardinality 20000
node bench/read.mjs readOds low-cardinality 20000
node bench/read.mjs streamOdsRows low-cardinality 20000
node bench/read.mjs streamOdsRowsFile low-cardinality 20000
node bench/read.mjs streamXlsxRowsFile high-cardinality 100000
```

The read and write scripts report elapsed time, process CPU time and
peak resident memory in MiB. Streaming reads also report time to the
first row. The slow consumer pauses for 10 ms after every 1,000 rows.
`streamXlsxRowsMaxRows` stops after 1,000 yielded rows.
`editXlsx` opens a workbook, changes a styled date and saves the file.
A separate read verifies the saved date after all metrics have been sampled.
The two `File` scenarios time sequential input from disk in 64 KiB chunks.
Other read scenarios load the input bytes before starting the timer.

Use the same files for both revisions, alternate the order and compare
at least three samples. CPU time includes worker threads and can exceed
elapsed time. Shared host load can affect both.

## Why one process per measurement

`process.resourceUsage().maxRSS` is a high-water mark for the **whole
process**. Measure two things in one run and the second inherits the
first's peak — which is how a streaming writer can appear to use 800 MB.
`bun run bench` forks a child per scenario for that reason, and the numbers
below were taken that way.

## PR benchmarks

For PRs targeting `main` or `v2`, GitHub Actions compares the PR head with
`main` and refreshes one comment on the PR. The comment links to the run
and identifies both commits. Fork and Dependabot runs publish through a
separate workflow once it exists on the default branch.

Each workload runs three times per revision on the same runner with
100,000 rows. The benchmark alternates revision order and reports medians.
Changes are relative to main. Negative percentages mean less elapsed time
or lower peak RSS. Small differences can be noise, so they do not block
merging. Expand the comment for CPU and first-row timings.

To reproduce locally, build both checkouts and run
`node bench/compare.mjs ../hucre-main 100000 3` from the PR checkout.

## The scenarios

`write.mjs` — 12 columns of mixed text, number and date, through each of
the three XLSX and three ODS write paths.

`csv.mjs` — CSV and NDJSON reads and writes, 100,000 rows × 12 columns by
default. Each row has four text fields, four numbers and four UTC timestamps.
Timestamps advance by 61.234 seconds per row and differ by nine days between date columns.
Read fixtures use the same generator and are cached under `timestamps-*`.
`node bench/csv.mjs <scenario> <mixed|quoted> [rows]`, with
the scenarios `parseCsv`, `streamCsvRows`, `writeCsv`, `writeCsvStream`,
`streamNdjsonRows` and `writeNdjsonStream`. The `quoted` fixture puts commas,
quotes and a newline in every text field.

`binary.mjs` — `readXls`, `streamXlsRows` (60,000 rows) and `readXlsb`
(100,000 rows) on generated records, 12 columns of shared strings, numbers and
dates. `node bench/binary.mjs <scenario> [rows]`.

`read.mjs` — the same sheet read back in several modes, against **two** fixtures
that differ in one line:

```js
c % 3 === 0 ? `text ${i}-${c}`        // high cardinality: ~400k distinct strings
c % 3 === 0 ? WORDS[(i + c) % 10]     // low cardinality: 10 distinct strings
```

The shared string index grows with the number and size of **distinct
strings**. For the v2 changes and measured differences see
[the architecture notes](../docs/V2.md).

## Historical v1 measurements

Taken on Linux, Node 24, 100,000 rows × 12 columns. Yours will differ;
the ratios are the point.

| write              |     time |  peak RSS |
| ------------------ | -------: | --------: |
| `writeXlsxStream`  | 2,230 ms | **92 MB** |
| `XlsxStreamWriter` | 2,877 ms |    604 MB |
| `writeXlsx`        | 3,186 ms |    758 MB |

At 300,000 rows `writeXlsxStream` grows to 126 MB and `XlsxStreamWriter`
to 1,515 MB — flat against linear, which is the promise the README makes.

| read                         |      high cardinality |      low cardinality |
| ---------------------------- | --------------------: | -------------------: |
| `readXlsx`                   |     2,721 ms / 662 MB |    1,896 ms / 392 MB |
| `readXlsx` + `maxRows: 1000` |     1,953 ms / 656 MB |    1,150 ms / 221 MB |
| `streamXlsxRows`             | 2,446 ms / **556 MB** | 1,592 ms / **90 MB** |

These figures predate the incremental shared-string parser. The v2
stream still retains the string index and can buffer an archive when
sequential access fails. `maxRows` caps the workbook rows collected or
the stream rows yielded. Both paths still read the shared strings.
For comparisons use the [v2 measurements](../docs/V2.md#measurements).
