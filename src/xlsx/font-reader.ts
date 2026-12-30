import type { XmlElement } from "../xml/parser"
import type { Color, FontStyle } from "../_types"

export function parseColor(attrs: Record<string, string>): Color {
  const color: Color = {}
  if (attrs["rgb"]) {
    // Only eight-digit ARGB has an alpha channel. Six-digit FF0000 is already RGB.
    const rgb = attrs["rgb"]
    color.rgb = rgb.length === 8 ? rgb.slice(2) : rgb
  }
  if (attrs["theme"]) color.theme = Number(attrs["theme"])
  if (attrs["tint"]) color.tint = Number(attrs["tint"])
  if (attrs["indexed"]) color.indexed = Number(attrs["indexed"])
  return color
}

/** Styles, shared strings and inline runs share one property decoder. */
export function parseFont(el: XmlElement): FontStyle {
  const font: FontStyle = {}

  for (const child of el.children) {
    if (typeof child === "string") continue
    applyFontProp(font, child.local, child.attrs, el.local === "font" ? "name" : "rFont")
  }
  return font
}

/** Both shared and inline strings use the same rich-text run properties. */
export function applyFontProp(
  font: FontStyle,
  local: string,
  attrs: Record<string, string>,
  nameTag: "name" | "rFont" = "rFont",
): void {
  switch (local) {
    case "b":
      font.bold = attrs["val"] !== "0" && attrs["val"] !== "false"
      break
    case "i":
      font.italic = attrs["val"] !== "0" && attrs["val"] !== "false"
      break
    case "u": {
      const val = attrs["val"]
      if (val === "double") font.underline = "double"
      else if (val === "singleAccounting") font.underline = "singleAccounting"
      else if (val === "doubleAccounting") font.underline = "doubleAccounting"
      else font.underline = val !== "none"
      break
    }
    case "strike":
      font.strikethrough = attrs["val"] !== "0" && attrs["val"] !== "false"
      break
    case "sz":
      if (attrs["val"]) font.size = Number(attrs["val"])
      break
    case nameTag:
      if (attrs["val"]) font.name = attrs["val"]
      break
    case "color":
      font.color = parseColor(attrs)
      break
    case "vertAlign":
      if (attrs["val"] === "superscript" || attrs["val"] === "subscript") {
        font.vertAlign = attrs["val"]
      }
      break
    case "family":
      if (attrs["val"]) font.family = Number(attrs["val"])
      break
    case "charset":
      if (attrs["val"]) font.charset = Number(attrs["val"])
      break
    case "scheme":
      if (attrs["val"] === "major" || attrs["val"] === "minor" || attrs["val"] === "none") {
        font.scheme = attrs["val"]
      }
      break
  }
}
