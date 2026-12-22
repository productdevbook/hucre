import { useHead } from "@hamur/adapter-react"
import script from "#app/scripts/parts.ts?script"
import { parts } from "#shared/parts"
import { Art } from "./Art.tsx"

export function Paths() {
  useHead({ script: [script] })
  return (
    <div className="seg" role="group" aria-label="Way through hucre" data-paths="">
      <button type="button" data-value="edit" aria-pressed="true">
        openXlsx, saveXlsx
      </button>
      <button type="button" data-value="rebuild" aria-pressed="false">
        readXlsx, writeXlsx
      </button>
    </div>
  )
}

export const Parts = ({ count }: { count: number }) => (
  <ul className="parts" data-parts="">
    {parts.slice(0, count).map(({ art, name, rebuilt }) => (
      <li key={art} data-rebuilt={rebuilt}>
        <span className="slot">
          <Art name={art} />
        </span>
        <span>
          {name}
          <span className="sr" data-state="">
            , kept
          </span>
        </span>
      </li>
    ))}
  </ul>
)
