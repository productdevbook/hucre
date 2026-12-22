import { links, pages } from "#shared/site"

const List = ({ title, items }: { title: string; items: [name: string, href: string][] }) => (
  <div>
    <h3>{title}</h3>
    <ul>
      {items.map(([name, href]) => (
        <li key={href}>
          <a href={href}>{name}</a>
        </li>
      ))}
    </ul>
  </div>
)

export const Footer = () => (
  <footer>
    <div>
      <p>hucre reads and writes spreadsheets in TypeScript.</p>
    </div>
    <List title="Sheets" items={pages.map(({ name, path }) => [name, path])} />
    <List
      title="Docs"
      items={[
        ["Guide", links.docs],
        ["Moving to v1", links.migration],
        ["Issues", links.issues],
      ]}
    />
    <List
      title="Project"
      items={[
        ["GitHub", links.repository],
        ["npm", links.npm],
        ["Sponsor", links.sponsor],
      ]}
    />
    <p className="fine-print">
      <span>© {new Date().getFullYear()} productdevbook</span>
      <span>
        This site is made with <a href={links.hamur}>Hamur</a>
      </span>
    </p>
  </footer>
)
