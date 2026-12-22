import type { Markup } from "#shared/html"

interface CodeProps {
  code: Markup
  id?: string
  label?: string
}

export const Code = ({ code, id, label }: CodeProps) => (
  <pre
    className="code"
    id={id}
    tabIndex={0}
    aria-label={label}
    dangerouslySetInnerHTML={{ __html: code.text }}
  />
)
