import { useHead } from "@hamur/adapter-react"

export function usePage(title: string, description: string) {
  useHead({
    title,
    meta: [
      { name: "description", content: description },
      { property: "og:title", content: title },
      { property: "og:description", content: description },
    ],
  })
}
