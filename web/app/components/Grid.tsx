import type { ReactNode } from "react"
import { columnName } from "#shared/format"

export const Grid = ({ columns, children }: { columns: number; children: ReactNode }) => (
  <table className="grid">
    <thead>
      <tr>
        <th />
        {Array.from({ length: columns }, (_, i) => (
          <th key={i}>{columnName(i)}</th>
        ))}
      </tr>
    </thead>
    <tbody>{children}</tbody>
  </table>
)

interface HeadRowProps {
  names: readonly string[]
  numeric: readonly number[]
}

export const HeadRow = ({ names, numeric }: HeadRowProps) => (
  <tr>
    <th>1</th>
    {names.map((name, column) => (
      <td key={name} className={numeric.includes(column) ? "f n" : "f"}>
        <b>{name}</b>
      </td>
    ))}
  </tr>
)

interface EditCellProps {
  row: number
  column: number
  value: string | number | boolean
  numeric?: boolean
}

export function EditCell({ row, column, value, numeric }: EditCellProps) {
  const shared = {
    "data-row": row,
    "data-column": column,
    "aria-label": `${columnName(column)}${row + 2}`,
    autoComplete: "off",
  }
  return typeof value === "boolean" ? (
    <td className="c">
      <input type="checkbox" defaultChecked={value} {...shared} />
    </td>
  ) : (
    <td className={numeric ? "n" : undefined}>
      <input type="text" defaultValue={value} {...shared} />
    </td>
  )
}
