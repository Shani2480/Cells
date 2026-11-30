import { useSyncExternalStore } from "react"

/**
 * The bundled math font (STIX Two Math, app/public/fonts, SIL Open Font License) for equations where Cambria Math
 * isn't installed. Equations are measured on a canvas, which doesn't load a font by itself: the font is loaded at
 * start, and equations are drawn again once it's in.
 */

let ready = false
const listeners = new Set<() => void>()

function load() {
  if (typeof document === "undefined" || !document.fonts?.load) return
  document.fonts
    .load(`16px "STIX Two Math"`, "𝑥")
    .then(() => {
      ready = true
      for (const l of listeners) l()
    })
    .catch(() => {})
}
load()

const subscribe = (l: () => void) => {
  listeners.add(l)
  return () => listeners.delete(l)
}

/** Whether the bundled math font has loaded (changes once, so pictures that hold equations are drawn again). */
export const useMathFontReady = () => useSyncExternalStore(subscribe, () => ready)
