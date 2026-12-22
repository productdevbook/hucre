import { install, links } from "#shared/site"

export const Install = ({ area }: { area: string }) => (
  <div className="acts" style={{ gridArea: area }}>
    <button type="button" className="btn" data-copy={install}>
      <code>{install}</code>
      <small>Copy</small>
    </button>
    <a className="btn line" href={links.docs}>
      Read the docs
    </a>
  </div>
)
