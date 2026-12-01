import { fireEvent, render, screen } from "@testing-library/react"
import { describe, expect, it } from "vitest"
import { SheetController } from "@/sheet/controller"
import { CropDialog, cropFields, fromCropFields, lengthText, parseLength } from "./CropDialog"

describe("Format Picture › Crop", () => {
  it("turns a crop into Excel's fields and back", () => {
    const frame = { x: 96, y: 48, w: 96, h: 96 }
    const crop = { l: 0.25, t: 0, r: 0.25, b: 0.5 }
    const f = cropFields(frame, crop)
    // The whole picture is 192 × 192; its middle is 0 across and 48 px down from the frame's.
    expect(f).toMatchObject({ pictureW: 192, pictureH: 192, offsetX: 0, offsetY: 48, cropW: 96, left: 96 })
    expect(fromCropFields(f)).toEqual({ frame, crop })
  })

  it("reads lengths in their own unit", () => {
    expect(lengthText(144, false)).toBe('1.5"')
    expect(lengthText(96 / 2.54, true)).toBe("1 cm")
    expect(lengthText(-0.1, false)).toBe('0"')
    expect(parseLength("2 cm", false)).toBeCloseTo(75.59, 1)
    expect(parseLength("1,5", false)).toBe(144)
    expect(parseLength("1in", true)).toBe(96)
    expect(parseLength("wide")).toBeNull()
  })

  it("crops the picture by its numbers, as one undo step, and says what's wrong with a bad one", () => {
    const c = new SheetController()
    const p = c.objects.insertPicture("data:image/png;base64,AAAA", { w: 192, h: 96 })
    c.objects.select(p.id)
    let closed = false
    render(<CropDialog controller={c} onClose={() => (closed = true)} />)
    const width = screen.getAllByLabelText("Width")[1] // Crop position
    fireEvent.change(width, { target: { value: "0" } })
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(screen.getByRole("alert").textContent).toMatch(/above 0/)
    expect(closed).toBe(false)
    fireEvent.change(width, { target: { value: '1"' } })
    fireEvent.click(screen.getByRole("button", { name: "OK" }))
    expect(closed).toBe(true)
    const cropped = c.objects.find(p.id)!
    expect(c.objects.box(cropped).w).toBeCloseTo(96, 0)
    // Offset X stays 0, so the picture stays centred: a quarter cut from each side.
    expect("crop" in cropped && cropped.crop).toEqual({ l: 0.25, t: 0, r: 0.25, b: 0 })
    c.undo()
    expect("crop" in c.objects.find(p.id)! && c.objects.find(p.id)!.crop).toBeFalsy()
  })
})
