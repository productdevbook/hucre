import type { CSSProperties } from "react"
import { pages, type Wall } from "#shared/site"

export const Tabs = ({ current }: { current?: Wall }) => (
  <nav className="tabs" aria-label="Pages">
    {pages.map(({ path, name, wall, color }) => (
      <a
        key={path}
        href={path}
        aria-current={wall === current ? "page" : undefined}
        style={{ "--t": color } as CSSProperties}
      >
        {name}
      </a>
    ))}
  </nav>
)
