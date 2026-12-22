import { copyText } from "./dom.ts"

export default function copy() {
  const onClick = (event: MouseEvent) => {
    const button = (event.target as Element).closest<HTMLElement>("[data-copy]")
    if (button) void copyText(button, button.dataset.copy ?? "")
  }
  document.addEventListener("click", onClick)
  return () => document.removeEventListener("click", onClick)
}
