import { links } from "#shared/site"
import { Logo } from "./Art.tsx"

export const Header = () => (
  <header className="top">
    <a className="logo" href="/">
      <Logo />
      hucre
    </a>
    <nav aria-label="Project">
      <a href={links.docs}>Docs</a>
      <a href={links.npm}>npm</a>
      <a className="keep" href={links.repository}>
        GitHub
      </a>
    </nav>
  </header>
)
