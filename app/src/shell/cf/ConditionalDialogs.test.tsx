import { parseCell, parseRange, selectRange, writeInputOp } from "@cells/core"
import { fireEvent, render, screen } from "@testing-library/react"
import { describe, expect, it } from "vitest"
import { SheetController } from "@/sheet/controller"
import { ManageRulesDialog, NewRuleDialog, QuickRuleDialog, valueFormula } from "./ConditionalDialogs"

function setup(cells: Record<string, string> = { A1: "3", A2: "10", A3: "7" }) {
  const c = new SheetController()
  for (const [ref, text] of Object.entries(cells)) {
    const { row, col } = parseCell(ref)!
    c.wb.transact([writeInputOp(0, c.sheet, c.wb.styles, row, col, text)], { label: "Typing" })
  }
  c.setSelection(selectRange(parseRange("A1:A3")!))
  return c
}

describe("conditional formatting dialogs", () => {
  it("values: formulas, numbers and dates as numbers, other text quoted", () => {
    expect(valueFormula("=$B$1")).toBe("$B$1")
    expect(valueFormula("12.5")).toBe("12.5")
    expect(valueFormula("1/2/2026")).toBe("46024")
    expect(valueFormula('say "hi"')).toBe('"say ""hi"""')
  })

  it("Greater Than previews while open and adds the rule on OK (one undo step)", () => {
    const c = setup()
    let closed = false
    render(<QuickRuleDialog controller={c} kind="greaterThan" onClose={() => (closed = true)} />)
    const box = screen.getByRole("textbox", { name: "Value" })
    // Excel suggests a value from the selection.
    expect((box as HTMLInputElement).value).toBe("7")
    fireEvent.change(box, { target: { value: "5" } })
    expect(c.conditional.preview?.rule).toMatchObject({ kind: "cellIs", operator: "greaterThan", values: ["5"] })
    expect(c.cfAt(1, 0)?.style?.fill).toBe("#FFC7CE")
    expect(c.sheet.conditional).toEqual([])
    fireEvent.change(screen.getByRole("combobox", { name: "Format with" }), { target: { value: "2" } })
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(closed).toBe(true)
    expect(c.conditional.preview).toBeNull()
    expect(c.sheet.conditional[0].rule).toMatchObject({ style: { fill: "#C6EFCE", fontColor: "#006100" } })
    expect(c.cfAt(0, 0)).toBeNull()
    expect(c.cfAt(1, 0)?.style?.fill).toBe("#C6EFCE")
    c.undo()
    expect(c.sheet.conditional).toEqual([])
  })

  it("Custom Format...: Format Cells for the rule (Number, Font, Border, Fill) gives the rule its own format", () => {
    const c = setup()
    render(<QuickRuleDialog controller={c} kind="greaterThan" onClose={() => {}} />)
    fireEvent.change(screen.getByRole("textbox", { name: "Value" }), { target: { value: "5" } })
    fireEvent.change(screen.getByRole("combobox", { name: "Format with" }), { target: { value: "custom" } })
    // Format Cells as Excel shows it for a rule: no Alignment or Protection, no font name or size.
    expect(screen.getAllByRole("tab").map((t) => t.textContent)).toEqual(["Number", "Font", "Border", "Fill"])
    fireEvent.click(screen.getByRole("option", { name: "Bold Italic" }))
    fireEvent.click(screen.getByRole("checkbox", { name: "Strikethrough" }))
    fireEvent.click(screen.getByRole("tab", { name: "Border" }))
    fireEvent.click(screen.getByRole("button", { name: "Outline" }))
    fireEvent.click(screen.getByRole("tab", { name: "Fill" }))
    fireEvent.click(screen.getByRole("menuitemradio", { name: "Yellow" }))
    fireEvent.click(screen.getAllByRole("button", { name: "OK" }).at(-1)!)
    expect(screen.queryAllByRole("tab")).toHaveLength(0)
    // The quick dialog now shows Custom Format, and its preview uses it.
    expect((screen.getByRole("combobox", { name: "Format with" }) as HTMLSelectElement).value).toBe("custom")
    expect(c.cfAt(1, 0)?.style).toMatchObject({ bold: true, italic: true, strike: true, fill: "#FFFF00" })
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    const style = (c.sheet.conditional[0].rule as { style: Record<string, unknown> }).style
    expect(style).toMatchObject({ bold: true, italic: true, strike: true, fill: "#FFFF00" })
    expect(Object.keys(style).filter((k) => k.startsWith("border"))).toEqual([
      "borderTop",
      "borderBottom",
      "borderLeft",
      "borderRight",
    ])
    expect(style.fontName).toBeUndefined()
  })

  it("New Formatting Rule's Format... edits the rule's format; Clear empties it", () => {
    const c = setup()
    render(<NewRuleDialog controller={c} start="formula" onClose={() => {}} />)
    fireEvent.change(screen.getByRole("textbox", { name: "Formula" }), { target: { value: "=A1>5" } })
    fireEvent.click(screen.getByRole("button", { name: "Format..." }))
    // It opens on the current format (Light Red Fill with Dark Red Text).
    fireEvent.click(screen.getByRole("tab", { name: "Fill" }))
    fireEvent.click(screen.getByRole("button", { name: "Clear" }))
    fireEvent.click(screen.getByRole("tab", { name: "Number" }))
    fireEvent.click(screen.getByRole("option", { name: "Percentage" }))
    fireEvent.click(screen.getAllByRole("button", { name: "OK" }).at(-1)!)
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(c.sheet.conditional[0].rule).toEqual({
      kind: "expression",
      formula: "A1>5",
      style: { numberFormat: "0.00%" },
    })
  })

  it("Cancel leaves nothing behind", () => {
    const c = setup()
    const { unmount } = render(<QuickRuleDialog controller={c} kind="top" onClose={() => undefined} />)
    expect(c.conditional.preview).not.toBeNull()
    fireEvent.click(screen.getByRole("button", { name: "Cancel" }))
    unmount()
    expect(c.conditional.preview).toBeNull()
    expect(c.sheet.conditional).toEqual([])
  })

  it("New Rule › Use a formula", () => {
    const c = setup()
    render(<NewRuleDialog controller={c} start="formula" onClose={() => undefined} />)
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(screen.getByRole("alert").textContent).toBe("Enter a formula.")
    fireEvent.change(screen.getByRole("textbox", { name: "Formula" }), { target: { value: "=A1>5" } })
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(c.sheet.conditional[0].rule).toMatchObject({ kind: "expression", formula: "A1>5" })
    expect(c.cfAt(1, 0)?.style).toBeTruthy()
    expect(c.cfAt(0, 0)).toBeNull()
  })

  it("Manage Rules: reorder, stop if true, change Applies to, delete; OK commits once", () => {
    const c = setup()
    c.conditional.add({ kind: "blanks", blank: false, style: { fill: "#FFC7CE" } })
    c.conditional.add({ kind: "top", bottom: false, percent: false, rank: 1, style: { fill: "#C6EFCE" } })
    render(<ManageRulesDialog controller={c} onClose={() => undefined} />)
    const rows = () => screen.getAllByRole("row").slice(1)
    expect(rows().map((r) => r.textContent?.split("AaBb")[0])).toEqual(["Top 1", "No Blanks"])
    fireEvent.click(rows()[1])
    fireEvent.click(screen.getByRole("button", { name: "Move Up" }))
    expect(rows()[0].textContent).toContain("No Blanks")
    const applies = screen.getAllByRole("textbox", { name: "Applies to" })[0]
    expect((applies as HTMLInputElement).value).toBe("=$A$1:$A$3")
    fireEvent.change(applies, { target: { value: "=$A$1:$A$2" } })
    fireEvent.blur(applies)
    fireEvent.click(screen.getAllByRole("checkbox", { name: "Stop If True" })[0])
    fireEvent.click(rows()[1])
    fireEvent.click(screen.getByRole("button", { name: "Delete Rule" }))
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(c.sheet.conditional).toHaveLength(1)
    expect(c.sheet.conditional[0]).toMatchObject({
      rule: { kind: "blanks" },
      stopIfTrue: true,
      ranges: [parseRange("A1:A2")],
    })
    c.undo()
    expect(c.sheet.conditional.map((e) => e.rule.kind)).toEqual(["top", "blanks"])
  })

  it("Clear Rules from Selected Cells and from the Entire Sheet", () => {
    const c = setup()
    c.conditional.add({ kind: "blanks", blank: false, style: { fill: "#FFC7CE" } })
    c.setSelection(selectRange(parseRange("A2")!))
    c.conditional.clearSelected()
    expect(c.sheet.conditional[0].ranges).toEqual([parseRange("A1"), parseRange("A3")])
    c.conditional.clearSheet()
    expect(c.sheet.conditional).toEqual([])
  })
})

describe("Format all cells based on their values", () => {
  const ok = () => fireEvent.click(screen.getAllByRole("button", { name: "OK" }).at(-1)!)

  it("a 3-color scale with a percent midpoint and its own colours", () => {
    const c = setup()
    render(<NewRuleDialog controller={c} start="values:scale3" onClose={() => {}} />)
    expect((screen.getByRole("combobox", { name: "Format Style" }) as HTMLSelectElement).value).toBe("scale3")
    expect((screen.getByRole("textbox", { name: "Minimum value" }) as HTMLInputElement).disabled).toBe(true)
    fireEvent.change(screen.getByRole("combobox", { name: "Midpoint type" }), { target: { value: "percent" } })
    fireEvent.change(screen.getByRole("textbox", { name: "Midpoint value" }), { target: { value: "40" } })
    ok()
    expect(c.sheet.conditional[0].rule).toEqual({
      kind: "colorScale",
      points: [
        { at: { type: "min" }, color: "#F8696B" },
        { at: { type: "percent", value: "40" }, color: "#FFEB84" },
        { at: { type: "max" }, color: "#63BE7B" },
      ],
    })
    expect(c.cfAt(0, 0)?.fill).toBe("#F8696B")
    expect(c.cfAt(1, 0)?.fill).toBe("#63BE7B")
  })

  it("refuses ends that don't rise, as Excel does", () => {
    const c = setup()
    render(<NewRuleDialog controller={c} start="values:scale2" onClose={() => {}} />)
    for (const end of ["Minimum", "Maximum"])
      fireEvent.change(screen.getByRole("combobox", { name: `${end} type` }), { target: { value: "num" } })
    fireEvent.change(screen.getByRole("textbox", { name: "Minimum value" }), { target: { value: "9" } })
    fireEvent.change(screen.getByRole("textbox", { name: "Maximum value" }), { target: { value: "2" } })
    ok()
    expect(screen.getByRole("alert").textContent).toBe("The Minimum value must be less than the Maximum value.")
    expect(c.sheet.conditional).toEqual([])
  })

  it("a solid data bar with no border, bar only, and its negative bars and axis", () => {
    const c = setup({ A1: "-4", A2: "10", A3: "7" })
    render(<NewRuleDialog controller={c} start="values:bar" onClose={() => {}} />)
    fireEvent.click(screen.getByRole("checkbox", { name: "Show Bar Only" }))
    fireEvent.change(screen.getByRole("combobox", { name: "Fill" }), { target: { value: "solid" } })
    fireEvent.change(screen.getByRole("combobox", { name: "Border" }), { target: { value: "none" } })
    fireEvent.click(screen.getByRole("button", { name: "Negative Value and Axis..." }))
    fireEvent.click(screen.getByRole("radio", { name: "Apply same fill color as positive bar" }))
    fireEvent.click(screen.getByRole("radio", { name: "Cell midpoint" }))
    ok()
    ok()
    expect(c.sheet.conditional[0].rule).toEqual({
      kind: "dataBar",
      min: { type: "automatic" },
      max: { type: "automatic" },
      color: "#638EC6",
      gradient: false,
      border: null,
      showValue: false,
      negative: "same",
      axis: "middle",
    })
    const look = c.cfAt(0, 0)
    expect(look?.hideValue).toBe(true)
    expect(look?.bar).toMatchObject({ axis: 0.5, negative: true, color: "#638EC6" })
  })

  it("icon sets: style, the rule per icon (> or >=), reversed and icon only", () => {
    const c = setup({ A1: "50", A2: "80", A3: "20" })
    c.setSelection(selectRange(parseRange("A1:A3")!))
    render(<NewRuleDialog controller={c} start="values:icons" onClose={() => {}} />)
    fireEvent.change(screen.getByRole("combobox", { name: "Icon Style" }), { target: { value: "3Arrows" } })
    // The top icon's row first: >= 67 Percent; then < 67 and >= 33.
    expect((screen.getByRole("textbox", { name: "Icon 1 value" }) as HTMLInputElement).value).toBe("67")
    fireEvent.change(screen.getByRole("combobox", { name: "Icon 1 type" }), { target: { value: "num" } })
    fireEvent.change(screen.getByRole("textbox", { name: "Icon 1 value" }), { target: { value: "50" } })
    fireEvent.change(screen.getByRole("combobox", { name: "Icon 1 operator" }), { target: { value: ">" } })
    expect(screen.getByText("when <= 50 and")).toBeTruthy()
    fireEvent.click(screen.getByRole("checkbox", { name: "Show Icon Only" }))
    ok()
    const rule = c.sheet.conditional[0].rule
    expect(rule).toMatchObject({ kind: "iconSet", set: "3Arrows", showValue: false, reverse: false })
    expect(rule.kind === "iconSet" && rule.thresholds[1]).toEqual({ type: "num", value: "50", gte: false })
  })

  it("Manage Rules › Edit Rule opens the rule as it is and keeps the change", () => {
    const c = setup()
    c.conditional.add({ kind: "cellIs", operator: "greaterThan", values: ["5"], style: { fill: "#FFC7CE" } })
    c.conditional.iconSet("3Flags")
    render(<ManageRulesDialog controller={c} onClose={() => {}} />)
    const rows = screen.getAllByRole("row").slice(1)
    fireEvent.click(rows[1])
    fireEvent.click(screen.getByRole("button", { name: "Edit Rule..." }))
    expect(screen.getByText("Edit Formatting Rule")).toBeTruthy()
    expect((screen.getByRole("textbox", { name: "Value" }) as HTMLInputElement).value).toBe("5")
    fireEvent.change(screen.getByRole("textbox", { name: "Value" }), { target: { value: "8" } })
    ok()
    fireEvent.doubleClick(screen.getAllByRole("row")[1])
    expect((screen.getByRole("combobox", { name: "Icon Style" }) as HTMLSelectElement).value).toBe("3Flags")
    fireEvent.click(screen.getAllByRole("button", { name: "Cancel" }).at(-1)!)
    ok()
    expect(c.sheet.conditional.map((e) => e.rule.kind)).toEqual(["iconSet", "cellIs"])
    expect(c.sheet.conditional[1].rule).toMatchObject({ values: ["8"] })
  })
})
