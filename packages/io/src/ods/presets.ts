/**
 * Excel's preset shapes in an .ods: LibreOffice writes them as draw:type="ooxml-<preset>" with the adjust values as
 * draw:modifiers, in the preset's order. Their names: "adj" for one, adj1… for more, but for these.
 */
const NAMED: Record<string, string[]> = {
  decagon: ["vf"],
  heptagon: ["hf", "vf"],
  hexagon: ["adj", "vf"],
  pentagon: ["hf", "vf"],
  star10: ["adj", "hf"],
  star5: ["adj", "hf", "vf"],
  star6: ["adj", "hf"],
  star7: ["adj", "hf", "vf"],
}
const ONE_NUMBERED = new Set(["bentConnector3", "curvedConnector3", "frame", "mathMinus", "mathMultiply", "mathPlus"])

/** The names of a preset's first `count` adjust values. */
export function adjustNames(preset: string, count: number): string[] {
  const named = NAMED[preset]
  if (named) return named.slice(0, count)
  if (count === 1 && !ONE_NUMBERED.has(preset)) return ["adj"]
  return Array.from({ length: count }, (_, i) => `adj${i + 1}`)
}

/** A preset's adjust values in its order, as draw:modifiers (only up to the last one set). */
export function modifiersOf(preset: string, adjust: Record<string, number> | undefined): string {
  if (!adjust || !Object.keys(adjust).length) return ""
  const names = NAMED[preset] ?? (Object.keys(adjust).length === 1 && "adj" in adjust ? ["adj"] : [])
  const order = names.length
    ? names
    : Object.keys(adjust)
        .filter((k) => /^adj\d+$/.test(k))
        .sort((a, b) => Number(a.slice(3)) - Number(b.slice(3)))
  const cut = order.findIndex((k) => !(k in adjust))
  const used = cut < 0 ? order : order.slice(0, cut)
  return used.map((k) => String(Math.round(adjust[k]))).join(" ")
}

/**
 * LibreOffice's own shapes (draw:type) that are Excel's presets as they stand: used when the shape has no
 * modifiers (others are read from their outline).
 */
export const LO_PRESETS: Record<string, string> = {
  rectangle: "rect",
  ellipse: "ellipse",
  diamond: "diamond",
  "right-triangle": "rtTriangle",
  pentagon: "pentagon",
  heart: "heart",
  lightning: "lightningBolt",
  cloud: "cloud",
  "flowchart-process": "flowChartProcess",
  "flowchart-decision": "flowChartDecision",
  "flowchart-alternate-process": "flowChartAlternateProcess",
  "flowchart-terminator": "flowChartTerminator",
  "flowchart-data": "flowChartInputOutput",
  "flowchart-document": "flowChartDocument",
  "flowchart-connector": "flowChartConnector",
  "flowchart-manual-input": "flowChartManualInput",
  "flowchart-preparation": "flowChartPreparation",
}
