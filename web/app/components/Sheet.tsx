import type { ReactNode } from "react"
import { columnName } from "#shared/format"
import type { Wall } from "#shared/site"
import { End } from "./End.tsx"
import { Header } from "./Header.tsx"
import { Tabs } from "./Tabs.tsx"

type Range = readonly [first: number, last: number]

const within = (n: number, range?: Range) =>
  range && n >= range[0] && n <= range[1] ? "on" : undefined

export const Letters = ({ on }: { on?: Range }) => (
  <div className="letters" aria-hidden="true">
    <span />
    {Array.from({ length: 13 }, (_, i) => (
      <span key={i} className={within(i + 1, on)}>
        {columnName(i)}
      </span>
    ))}
  </div>
)

export const Cells = ({ on, children, id }: { on?: Range; children: ReactNode; id?: string }) => (
  <div className="sheet">
    <div className="nums" aria-hidden="true">
      {Array.from({ length: 40 }, (_, i) => (
        <span key={i} className={within(i + 1, on)}>
          {i + 1}
        </span>
      ))}
    </div>
    <div className="cells" id={id}>
      {children}
    </div>
  </div>
)

interface SheetProps {
  wall?: Wall
  columns: Range
  rows: Range
  first: ReactNode
  firstId?: string
  children?: ReactNode
}

export const Sheet = ({ wall, columns, rows, first, firstId, children }: SheetProps) => (
  <>
    <main id="main" tabIndex={-1} data-wall={wall ?? "home"}>
      <div className="wall first">
        <Header />
        <Letters on={columns} />
        <Cells on={rows} id={firstId}>
          {first}
        </Cells>
      </div>
      {children}
    </main>
    <End wall={wall ?? "home"} />
    <Tabs current={wall} />
  </>
)
