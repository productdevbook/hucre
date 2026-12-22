import fonts from "@hamur/fonts"
import seo from "@hamur/seo"
import { defineConfig } from "hamur"

export default defineConfig(() => ({
  framework: "react",
  site: { url: "https://hucre.productdevbook.com", name: "hucre", env: "production" },
  app: { hydrate: "islands" },
  use: [
    seo({}),
    fonts({
      families: [
        {
          name: "Inter",
          provider: "npm",
          weights: ["100 900"],
          subsets: ["latin", "latin-ext"],
          preload: true,
        },
      ],
    }),
  ],
}))
