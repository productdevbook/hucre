import type { ReactNode } from "react"
import { useHead } from "@hamur/adapter-react"
import { Footer } from "#app/components/Footer"
import copy from "#app/scripts/copy.ts?script"
import "#app/assets/site.css"

export default function Layout({ children }: { children?: ReactNode }) {
  useHead({
    htmlAttrs: { lang: "en" },
    link: [{ rel: "icon", href: "/favicon.svg", type: "image/svg+xml" }],
    script: [copy],
  })
  return (
    <>
      <a href="#main" className="skip">
        Skip to the page
      </a>
      {children}
      <Footer />
    </>
  )
}
