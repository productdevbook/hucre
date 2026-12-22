import type { CSSProperties } from "react"
import { number } from "#shared/format"

export interface BarRow {
  name: string
  megabytes: [number, number | null]
  highlighted?: boolean
}

export function Bars({ columns, rows }: { columns: [string, string]; rows: BarRow[] }) {
  const most = Math.max(...rows.flatMap(({ megabytes }) => megabytes.map((value) => value ?? 0)))
  return (
    <table className="bars">
      <colgroup>
        <col style={{ width: "auto" }} />
        <col />
        <col />
      </colgroup>
      <thead>
        <tr>
          <th scope="col">Peak memory</th>
          {columns.map((name) => (
            <th key={name} scope="col">
              {name}
            </th>
          ))}
        </tr>
      </thead>
      <tbody>
        {rows.map(({ name, megabytes, highlighted }) => (
          <tr key={name} className={highlighted ? "us" : undefined}>
            <th scope="row">{name}</th>
            {megabytes.map((value, i) => {
              const share = (value ?? 0) / most
              return (
                <td key={columns[i]}>
                  <div
                    className={share > 0.5 ? "b in" : "b"}
                    style={{ "--w": `${share * 100}%` } as CSSProperties}
                  >
                    <i />
                    <span>
                      {value ? `${number(value)} MB` : <span className="none">not measured</span>}
                    </span>
                  </div>
                </td>
              )
            })}
          </tr>
        ))}
      </tbody>
    </table>
  )
}
