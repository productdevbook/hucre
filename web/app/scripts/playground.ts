import { startBench } from "#app/playground/bench"
import { startCharts } from "#app/playground/charts"
import { startRules } from "#app/playground/rules"
import { startStream } from "#app/playground/stream"

export default function playground() {
  const rules = startRules()
  startBench({ sheetChanged: rules.use, cellChanged: rules.check })
  startStream()
  startCharts()
}
