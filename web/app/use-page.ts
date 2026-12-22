import { useHead } from "@hamur/adapter-react"

interface Image {
  file: string
  alt: string
}

export function usePage(title: string, description: string, image?: Image) {
  useHead({
    title,
    meta: [
      { name: "description", content: description },
      { property: "og:title", content: title },
      { property: "og:description", content: description },
      ...(image
        ? [
            { property: "og:image", content: `/og/${image.file}.png` },
            { property: "og:image:type", content: "image/png" },
            { property: "og:image:width", content: "1200" },
            { property: "og:image:height", content: "630" },
            { property: "og:image:alt", content: image.alt },
          ]
        : []),
    ],
  })
}
