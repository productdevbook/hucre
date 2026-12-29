// A change is measured against main. Negative values mean less elapsed
// time or less resident memory. A rounded zero has no usable denominator.
export function change([base, candidate]) {
  if (!base) return "—"
  const percent = (100 * (candidate - base)) / base
  const rounded = Number(percent.toFixed(1))
  return (rounded > 0 ? "+" : "") + rounded.toFixed(1) + "%"
}

function pair(values) {
  return values ? values.join(" → ") : "—"
}

export function report(measurements, rows, samples) {
  const count = (index, direction) =>
    measurements.filter(
      ({ metrics }) => Math.sign(metrics[index][1] - metrics[index][0]) === direction,
    ).length
  const lines = [
    `**${count(0, -1)} faster, ${count(0, 1)} slower** out of ${measurements.length} workloads. Peak RSS fell in ${count(1, -1)} and rose in ${count(1, 1)}.`,
    "",
    `Node ${process.version}, ${rows} rows, ${samples} samples per build. Medians on the same runner. Negative deltas are improvements. Small changes can be noise.`,
    "",
    "| Workload | Wall ms | Change | Peak RSS MiB | Change |",
    "| --- | ---: | ---: | ---: | ---: |",
  ]
  for (const {
    name,
    metrics: [wall, rss],
  } of measurements) {
    lines.push(`| ${name} | ${pair(wall)} | ${change(wall)} | ${pair(rss)} | ${change(rss)} |`)
  }
  lines.push(
    "",
    "**CPU and first row**",
    "",
    "| Workload | CPU ms | First row ms |",
    "| --- | ---: | ---: |",
  )
  for (const {
    name,
    metrics: [, , cpu, first],
  } of measurements) {
    lines.push(`| ${name} | ${pair(cpu)} | ${pair(first)} |`)
  }
  return lines.join("\n")
}
