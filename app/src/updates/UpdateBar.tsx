import type { Platform } from "@cells/platform"
import { X } from "lucide-react"
import { useState } from "react"
import type { FileCommands } from "@/file/commands"
import type { RecoveredFile } from "@/file/recovery"
import { usePlatform } from "@/platform/context"
import { hideReadyBar, installNow, useUpdates } from "./updates"

/**
 * Restart now: asks about unsaved work as closing does, then installs the downloaded update and starts the new
 * version (Android closes Cells while its installer runs). Other windows must be closed first, since only this
 * window's workbooks can be asked about. Resolves with a message to show, or null.
 */
export async function restartToUpdate(
  platform: Platform,
  files: FileCommands | null | undefined,
): Promise<string | null> {
  const windows = (await platform.window.listWindows?.().catch(() => [])) ?? []
  if (windows.length > 1) return "Close your other Cells windows first, then choose Restart now."
  if (files) {
    if (!(await files.confirmCloseAll())) return null
    for (const doc of files.docs) await files.discardRecovered({ id: doc.id } as RecoveredFile)
  }
  try {
    await installNow()
    return null
  } catch (error) {
    return error instanceof Error ? error.message : String(error)
  }
}

/**
 * Excel's message bar, for an update that has been downloaded: "Cells 0.11.0 is ready", Restart now, and a close
 * button that hides it until the next start. On Linux and macOS it goes in by itself when Cells closes.
 */
export function UpdateBar({ files, onWhatsNew }: { files: FileCommands; onWhatsNew: () => void }) {
  const platform = usePlatform()
  const { state, info, hiddenFor } = useUpdates()
  const [message, setMessage] = useState<string | null>(null)
  if (state.phase !== "ready" || hiddenFor === state.version) return null
  const onQuit = info?.install === "appimage" || info?.install === "macos"
  return (
    <div className="message-bar" role="status">
      <strong className="message-bar-title">UPDATE READY</strong>
      <span className="message-bar-text">
        {message ??
          `Cells ${state.version} has been downloaded.${onQuit ? " It's installed when you close Cells, or now:" : ""}`}
      </span>
      <button
        type="button"
        className="dialog-btn"
        onClick={() => void restartToUpdate(platform, files).then(setMessage)}
      >
        {platform.os === "android" ? "Install now" : "Restart now"}
      </button>
      <button type="button" className="message-bar-link" onClick={onWhatsNew}>
        What's new
      </button>
      <button
        type="button"
        className="message-bar-close"
        aria-label="Close"
        title="Close"
        onClick={() => hideReadyBar(state.version)}
      >
        <X size={14} />
      </button>
    </div>
  )
}
