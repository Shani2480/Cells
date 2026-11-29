import { at, type XNode } from "../xlsx/dom"

/** What the .ods reader and its drawing reader share: namespaces, lengths and style properties. */

export const NS = {
  office: "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  style: "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  table: "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  text: "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  fo: "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  number: "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
  svg: "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  xlink: "http://www.w3.org/1999/xlink",
  dc: "http://purl.org/dc/elements/1.1/",
  config: "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
  calcext: "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
  tableooo: "http://openoffice.org/2009/table",
  draw: "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  loext: "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
  drawooo: "http://openoffice.org/2010/draw",
  chart: "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
  chartooo: "http://openoffice.org/2010/chart",
  dr3d: "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
}

/** A length ("2.35cm", "0.889in", "18.75pt", "64px") in points. */
export function points(length: string | undefined): number | null {
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(length?.trim() ?? "")
  if (!m) return null
  const v = Number(m[1])
  switch (m[2]) {
    case "cm":
      return (v / 2.54) * 72
    case "mm":
      return (v / 25.4) * 72
    case "in":
      return v * 72
    case "pc":
      return v * 12
    case "px":
      return v * 0.75
    default:
      return v
  }
}

/** A cell style's properties, merged along its parents. */
export type Props = Record<string, string>

export function propsOf(style: XNode): Props {
  const out: Props = {}
  for (const c of style.children) {
    if (!/-properties$/.test(c.local)) continue
    for (const [k, v] of Object.entries(c.nsAttrs)) {
      const [uri, local] = k.includes("|") ? k.split("|") : ["", k]
      const prefix = Object.entries(NS).find(([, u]) => u === uri)?.[0] ?? ""
      out[`${prefix}:${local}`] = v
    }
  }
  const data = at(style, "data-style-name", NS.style)
  if (data) out["data-style"] = data
  return out
}
