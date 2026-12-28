import { links } from "#shared/site"
import sponsors from "#shared/sponsors.json"

export const Sponsors = () => (
  <section className="sec g" id="sponsors">
    <h2>Sponsors</h2>
    <p className="lead">hucre is free. These companies and people sponsor the work behind it.</p>
    <ul className="sponsors">
      <li className="wide">
        <a href={links.namespace} rel="sponsored">
          <img src="/namespace.svg" width="203" height="32" alt="CI powered by Namespace" />
        </a>
      </li>
      <li className="wide">
        <a href={links.neon} rel="sponsored">
          <img className="neon" src="/neon.svg" width="157" height="45" alt="Sponsored by Neon" />
        </a>
      </li>
      {sponsors.map(({ name, url, picture }) => (
        <li key={name}>
          <a href={url} rel="sponsored">
            <img src={picture} width="56" height="56" alt="" loading="lazy" />
            {name}
          </a>
        </li>
      ))}
      <li className="open">
        <a href={links.sponsor}>Add your name</a>
      </li>
    </ul>
  </section>
)
