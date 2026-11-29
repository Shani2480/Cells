import type { PathCommand, ShapePath } from "@cells/core"

/**
 * ODF's custom shapes (draw:enhanced-geometry): the outline as draw:enhanced-path, worked out from draw:equation
 * formulas and the shape's draw:modifiers (its handles), in a view box stretched over the shape. Read as Cells' own
 * outline (moves, lines and cubic curves); arcs, quarter ellipses and quadratic curves become cubic curves. Written
 * the other way: an outline in a 21600 grid, which every app reads.
 */

export type EnhancedGeometry = {
  /** svg:viewBox: left, top, width, height (0 width or height: the shape's size in 1/100 mm). */
  viewBox: [number, number, number, number]
  path: string
  equations: Map<string, string>
  modifiers: number[]
}

type Env = {
  left: number
  top: number
  width: number
  height: number
  logwidth: number
  logheight: number
  modifiers: number[]
  equation: (name: string) => number
}

const TOKEN = /\s*(\?[A-Za-z0-9_]+|\$\d+|(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z_][A-Za-z0-9_]*|[-+*/(),])/y

/** A draw:formula's value ("?f2 * $0 / 21600", "if(?f3, width, 0)", "sin(pi / 4)"). */
export function evaluateFormula(formula: string, env: Env): number {
  const tokens: string[] = []
  TOKEN.lastIndex = 0
  let m: RegExpExecArray | null
  while (TOKEN.lastIndex < formula.length && (m = TOKEN.exec(formula))) tokens.push(m[1])
  let i = 0
  const peek = () => tokens[i]
  const next = () => tokens[i++]
  const expr = (): number => {
    let v = term()
    while (peek() === "+" || peek() === "-") v = next() === "+" ? v + term() : v - term()
    return v
  }
  const term = (): number => {
    let v = unary()
    while (peek() === "*" || peek() === "/") {
      if (next() === "*") v *= unary()
      else {
        const d = unary()
        v = d === 0 ? 0 : v / d
      }
    }
    return v
  }
  const unary = (): number => {
    if (peek() === "-") {
      next()
      return -unary()
    }
    if (peek() === "+") next()
    return primary()
  }
  const args = (): number[] => {
    const list: number[] = []
    if (next() !== "(") return list
    if (peek() === ")") {
      next()
      return list
    }
    for (;;) {
      list.push(expr())
      const t = next()
      if (t !== ",") break
    }
    return list
  }
  const primary = (): number => {
    const t = next()
    if (t === undefined) return 0
    if (t === "(") {
      const v = expr()
      next()
      return v
    }
    if (/^[\d.]/.test(t)) return Number(t)
    if (t[0] === "?") return env.equation(t.slice(1))
    if (t[0] === "$") return env.modifiers[Number(t.slice(1))] ?? 0
    const fn = FUNCTIONS[t]
    if (fn && peek() === "(") return fn(...args())
    return value(t, env)
  }
  return expr()
}

const FUNCTIONS: Record<string, (...a: number[]) => number> = {
  abs: (a = 0) => Math.abs(a),
  sqrt: (a = 0) => Math.sqrt(Math.max(0, a)),
  sin: (a = 0) => Math.sin(a),
  cos: (a = 0) => Math.cos(a),
  tan: (a = 0) => Math.tan(a),
  atan: (a = 0) => Math.atan(a),
  atan2: (a = 0, b = 0) => Math.atan2(a, b),
  min: (a = 0, b = 0) => Math.min(a, b),
  max: (a = 0, b = 0) => Math.max(a, b),
  if: (c = 0, a = 0, b = 0) => (c > 0 ? a : b),
}

/** A named value in a formula or path ("width", "logheight", "pi"). */
function value(name: string, env: Env): number {
  switch (name) {
    case "pi":
      return Math.PI
    case "left":
      return env.left
    case "top":
      return env.top
    case "right":
      return env.left + env.width
    case "bottom":
      return env.top + env.height
    case "width":
      return env.width
    case "height":
      return env.height
    case "logwidth":
      return env.logwidth
    case "logheight":
      return env.logheight
    case "xstretch":
    case "ystretch":
      return 0
    case "hasstroke":
    case "hasfill":
      return 1
    default:
      return 0
  }
}

const KAPPA = 0.5522847498

/** An ellipse's arc as cubic curves: centre, radii, from angle a0 through `sweep` (radians, y down). */
function arc(cx: number, cy: number, rx: number, ry: number, a0: number, sweep: number): PathCommand[] {
  const out: PathCommand[] = []
  const n = Math.min(16, Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9)))
  const step = sweep / n
  const k = (4 / 3) * Math.tan(step / 4)
  let a = a0
  for (let i = 0; i < n; i++) {
    const b = a + step
    const [c0, s0, c1, s1] = [Math.cos(a), Math.sin(a), Math.cos(b), Math.sin(b)]
    out.push({
      t: "C",
      x1: cx + rx * (c0 - k * s0),
      y1: cy + ry * (s0 + k * c0),
      x2: cx + rx * (c1 + k * s1),
      y2: cy + ry * (s1 - k * c1),
      x: cx + rx * c1,
      y: cy + ry * s1,
    })
    a = b
  }
  return out
}

/** How many parameters each path command takes (repeated while more follow). */
const ARITY: Record<string, number> = {
  M: 2,
  L: 2,
  C: 6,
  Z: 0,
  N: 0,
  F: 0,
  S: 0,
  T: 6,
  U: 6,
  A: 8,
  B: 8,
  W: 8,
  V: 8,
  X: 2,
  Y: 2,
  Q: 4,
  G: 4,
  H: 0,
  I: 0,
  J: 0,
  K: 0,
}

/**
 * The outline as Cells' paths, in the view box's own units (each path's w × h is the box's), or null when there is
 * no path. `size` is the shape's size in 1/100 mm (what an empty view box stands for).
 */
export function enhancedPaths(g: EnhancedGeometry, size: { w: number; h: number }): ShapePath[] | null {
  if (!g.path.trim()) return null
  const [left, top, vw, vh] = g.viewBox
  const width = vw || size.w
  const height = vh || size.h
  if (!(width > 0) || !(height > 0)) return null
  const cache = new Map<string, number>()
  const busy = new Set<string>()
  const env: Env = {
    left,
    top,
    width,
    height,
    logwidth: size.w,
    logheight: size.h,
    modifiers: g.modifiers,
    equation(name) {
      const known = cache.get(name)
      if (known !== undefined) return known
      const f = g.equations.get(name)
      if (f === undefined || busy.has(name)) return 0
      busy.add(name)
      const v = evaluateFormula(f, env)
      busy.delete(name)
      const out = Number.isFinite(v) ? v : 0
      cache.set(name, out)
      return out
    },
  }
  const param = (t: string): number => {
    if (t[0] === "?") return env.equation(t.slice(1))
    if (t[0] === "$") return env.modifiers[Number(t.slice(1))] ?? 0
    if (/^[-+\d.]/.test(t)) return Number(t) || 0
    return value(t, env)
  }

  const tokens = g.path.match(/\?[A-Za-z0-9_]+|\$\d+|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z]+/g) ?? []
  const paths: ShapePath[] = []
  let commands: PathCommand[] = []
  let fill = true
  let cur: [number, number] | null = null
  let start: [number, number] | null = null
  // X and Y alternate the way each quarter ellipse starts.
  let quadrant: "x" | "y" = "x"
  const px = (v: number) => v - left
  const py = (v: number) => v - top
  const moveTo = (x: number, y: number) => {
    commands.push({ t: "M", x, y })
    cur = [x, y]
    start = [x, y]
  }
  const lineTo = (x: number, y: number) => {
    if (!cur) return moveTo(x, y)
    commands.push({ t: "L", x, y })
    cur = [x, y]
  }
  const endPath = () => {
    if (commands.some((c) => c.t !== "M"))
      paths.push({ w: width, h: height, commands, ...(fill ? {} : { fill: false }) })
    commands = []
    fill = true
    cur = null
    start = null
  }
  /** An arc of the ellipse in a box, from where a ray to (x3, y3) meets it to where one to (x4, y4) does. */
  const boxArc = (n: number[], clockwise: boolean, join: boolean) => {
    const [x1, y1, x2, y2, x3, y3, x4, y4] = n.map((v, i) => (i % 2 ? py(v) : px(v)))
    const cx = (x1 + x2) / 2
    const cy = (y1 + y2) / 2
    const rx = Math.abs(x2 - x1) / 2
    const ry = Math.abs(y2 - y1) / 2
    if (!rx || !ry) return lineTo(x4, y4)
    const a0 = Math.atan2((y3 - cy) / ry, (x3 - cx) / rx)
    const a1 = Math.atan2((y4 - cy) / ry, (x4 - cx) / rx)
    let sweep = a1 - a0
    // Clockwise on screen is a growing angle (y points down).
    if (clockwise) while (sweep <= 1e-9) sweep += 2 * Math.PI
    else while (sweep >= -1e-9) sweep -= 2 * Math.PI
    const sx = cx + rx * Math.cos(a0)
    const sy = cy + ry * Math.sin(a0)
    if (join && cur) lineTo(sx, sy)
    else moveTo(sx, sy)
    commands.push(...arc(cx, cy, rx, ry, a0, sweep))
    const last = commands[commands.length - 1] as { x: number; y: number }
    cur = [last.x, last.y]
  }

  let i = 0
  let command = ""
  while (i < tokens.length) {
    const t = tokens[i]
    if (/^[A-Z]$/.test(t)) {
      command = t
      i++
      quadrant = command === "Y" ? "y" : "x"
      if (!ARITY[command]) {
        if (command === "Z") {
          commands.push({ t: "Z" })
          cur = start
        } else if (command === "N") endPath()
        else if (command === "F") fill = false
        continue
      }
    } else if (!command || !ARITY[command]) {
      i++
      continue
    }
    const arity = ARITY[command]
    if (i + arity > tokens.length) break
    const n = tokens.slice(i, i + arity).map(param)
    i += arity
    switch (command) {
      case "M":
        moveTo(px(n[0]), py(n[1]))
        command = "L"
        break
      case "L":
        lineTo(px(n[0]), py(n[1]))
        break
      case "C":
        if (!cur) moveTo(px(n[0]), py(n[1]))
        commands.push({
          t: "C",
          x1: px(n[0]),
          y1: py(n[1]),
          x2: px(n[2]),
          y2: py(n[3]),
          x: px(n[4]),
          y: py(n[5]),
        })
        cur = [px(n[4]), py(n[5])]
        break
      case "Q": {
        const [x0, y0] = cur ?? [px(n[0]), py(n[1])]
        if (!cur) moveTo(x0, y0)
        const [qx, qy, x, y] = [px(n[0]), py(n[1]), px(n[2]), py(n[3])]
        commands.push({
          t: "C",
          x1: x0 + ((qx - x0) * 2) / 3,
          y1: y0 + ((qy - y0) * 2) / 3,
          x2: x + ((qx - x) * 2) / 3,
          y2: y + ((qy - y) * 2) / 3,
          x,
          y,
        })
        cur = [x, y]
        break
      }
      case "A":
      case "B":
        boxArc(n, false, command === "A")
        break
      case "W":
      case "V":
        boxArc(n, true, command === "W")
        break
      case "T":
      case "U": {
        // Centre, radii, then start and end angles in degrees, counter-clockwise.
        const [cx, cy, rx, ry] = [px(n[0]), py(n[1]), Math.abs(n[2]), Math.abs(n[3])]
        // Office writes the angles as 16.16 fixed-point degrees.
        const fixed = Math.abs(n[4]) >= 65536 || Math.abs(n[5]) >= 65536
        const t0 = fixed ? n[4] / 65536 : n[4]
        const t1 = fixed ? n[5] / 65536 : n[5]
        let sweep = t1 - t0
        if (sweep >= 360) sweep = 360
        else while (sweep <= 1e-9) sweep += 360
        const a0 = (-t0 * Math.PI) / 180
        const sx = cx + rx * Math.cos(a0)
        const sy = cy + ry * Math.sin(a0)
        if (command === "T" && cur) lineTo(sx, sy)
        else moveTo(sx, sy)
        commands.push(...arc(cx, cy, rx, ry, a0, (-sweep * Math.PI) / 180))
        const last = commands[commands.length - 1] as { x: number; y: number }
        cur = [last.x, last.y]
        break
      }
      case "X":
      case "Y": {
        const [x, y] = [px(n[0]), py(n[1])]
        if (!cur) {
          moveTo(x, y)
          break
        }
        const [x0, y0] = cur
        const c =
          quadrant === "x"
            ? { x1: x0 + (x - x0) * KAPPA, y1: y0, x2: x, y2: y - (y - y0) * KAPPA }
            : { x1: x0, y1: y0 + (y - y0) * KAPPA, x2: x - (x - x0) * KAPPA, y2: y }
        commands.push({ t: "C", ...c, x, y })
        cur = [x, y]
        quadrant = quadrant === "x" ? "y" : "x"
        break
      }
      case "G":
        // LibreOffice's arcangleto (in drawooo:enhanced-path only): not read; its draw:enhanced-path stands in.
        break
    }
  }
  endPath()
  return paths.length ? paths : null
}

/** The view box's grid for written outlines. */
const GRID = 21600

/**
 * Cells' outlines (in their own w × h) as draw:enhanced-path in a 21600 × 21600 view box. Unfilled outlines get F,
 * so they draw as lines.
 */
export function enhancedPath(paths: readonly ShapePath[]): string {
  const out: string[] = []
  for (const p of paths) {
    const sx = p.w ? GRID / p.w : 1
    const sy = p.h ? GRID / p.h : 1
    const X = (v: number) => Math.round(v * sx)
    const Y = (v: number) => Math.round(v * sy)
    const parts: string[] = []
    for (const c of p.commands) {
      if (c.t === "Z") parts.push("Z")
      else if (c.t === "C") parts.push(`C ${X(c.x1)} ${Y(c.y1)} ${X(c.x2)} ${Y(c.y2)} ${X(c.x)} ${Y(c.y)}`)
      else parts.push(`${c.t} ${X(c.x)} ${Y(c.y)}`)
    }
    if (p.fill === false) parts.push("F")
    parts.push("N")
    out.push(parts.join(" "))
  }
  return out.join(" ")
}

export const ENHANCED_GRID = GRID
