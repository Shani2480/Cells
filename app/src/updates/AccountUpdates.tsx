import { ChevronDown, RefreshCw } from "lucide-react"
import { useEffect, useRef, useState } from "react"
import type { FileCommands } from "@/file/commands"
import { usePlatform } from "@/platform/context"
import { updateSettings, useSettings } from "@/settings/settings"
import { restartToUpdate } from "./UpdateBar"
import { checkNow, downloadNow, progressText, statusText, useUpdates } from "./updates"

/**
 * File › Account › Cells Updates, as Office's "Office Updates": where updates stand, and Update Options (Update Now,
 * Disable or Enable Updates, View Updates). A downloaded update offers Restart now; one found on mobile data offers
 * Download. The new version's notes show below.
 */
export function AccountUpdates({ files }: { files?: FileCommands | null }) {
  const platform = usePlatform()
  const { info, state } = useUpdates()
  const auto = useSettings((s) => s.autoUpdate)
  const [open, setOpen] = useState(false)
  const [message, setMessage] = useState<string | null>(null)
  const menuRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!open) return
    const away = (event: PointerEvent) => {
      if (!menuRef.current?.contains(event.target as Node)) setOpen(false)
    }
    document.addEventListener("pointerdown", away)
    return () => document.removeEventListener("pointerdown", away)
  }, [open])
  if (!platform.updates || !info) return null
  const busy = state.phase === "checking" || state.phase === "downloading" || state.phase === "installing"
  const dev = info.install === "dev"
  const choose = (action: () => void) => {
    setOpen(false)
    setMessage(null)
    action()
  }
  return (
    <section className="about-card account-updates" aria-label="Cells Updates">
      <RefreshCw size={40} strokeWidth={1.5} className={busy ? "is-spinning" : undefined} aria-hidden />
      <div className="account-updates-body">
        <h2>Cells Updates</h2>
        <p className="about-text" role="status">
          {message ?? statusText(info, state, auto)}
        </p>
        {state.phase === "downloading" && state.size ? (
          <progress className="account-updates-progress" max={state.size} value={state.received ?? 0}>
            {progressText(state)}
          </progress>
        ) : null}
        <div className="account-updates-actions">
          {state.phase === "ready" ? (
            <button
              type="button"
              className="dialog-btn is-primary"
              onClick={() => void restartToUpdate(platform, files).then(setMessage)}
            >
              {platform.os === "android" ? "Install now" : "Restart now"}
            </button>
          ) : null}
          {state.phase === "available" && info.selfUpdates ? (
            <button type="button" className="dialog-btn is-primary" onClick={() => void downloadNow()}>
              Download{state.size ? ` (${Math.round(state.size / 1_000_000)} MB)` : ""}
            </button>
          ) : null}
          <div className="account-updates-menu" ref={menuRef}>
            <button
              type="button"
              className="dialog-btn"
              aria-haspopup="menu"
              aria-expanded={open}
              onClick={() => setOpen((o) => !o)}
            >
              Update Options <ChevronDown size={14} aria-hidden />
            </button>
            {open ? (
              <div className="account-updates-list" role="menu">
                <button
                  type="button"
                  role="menuitem"
                  disabled={dev || busy}
                  onClick={() => choose(() => void checkNow())}
                >
                  <strong>Update Now</strong>
                  <span>Look for updates{info.selfUpdates ? " and download them" : ""}</span>
                </button>
                {info.selfUpdates || info.install === "android" ? (
                  <button
                    type="button"
                    role="menuitem"
                    disabled={dev}
                    onClick={() => choose(() => void updateSettings({ autoUpdate: !auto }))}
                  >
                    <strong>{auto ? "Disable Updates" : "Enable Updates"}</strong>
                    <span>
                      {auto
                        ? "Don't look for updates by yourself"
                        : platform.os === "android"
                          ? "Look for updates and download them over Wi-Fi"
                          : "Look for updates and download them by yourself"}
                    </span>
                  </button>
                ) : null}
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => choose(() => void platform.opens.external(info.releasesUrl).catch(() => undefined))}
                >
                  <strong>View Updates</strong>
                  <span>Every version and its installers, on GitHub</span>
                </button>
              </div>
            ) : null}
          </div>
        </div>
        {state.notes && (state.phase === "available" || state.phase === "ready" || state.phase === "downloading") ? (
          <details className="account-updates-notes">
            <summary>What's new in Cells {state.version}</summary>
            <p>{state.notes}</p>
          </details>
        ) : null}
      </div>
    </section>
  )
}
