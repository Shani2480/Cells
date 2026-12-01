import type { LocalAiPort, LocalAiStatus } from "@cells/platform"
import { useEffect, useId } from "react"
import { installLocalModel, refreshLocalEngine, removeLocalModel, sizeText, useLocalEngine } from "@/ai/local-engine"

/** Where the engine runs, by its build: a PC's graphics card, a Mac's graphics chip, or the processor. */
const DEVICE: Record<LocalAiStatus["backend"], string> = {
  vulkan: "graphics card",
  metal: "graphics chip",
  cpu: "processor",
}

/**
 * The built-in model's part of File › Options › AI (and the setup's AI step): which of Inkspire's models, whether
 * it's downloaded (with the engine), the download's progress, Download, Cancel and Remove. The files are Inkspire's,
 * so a model downloaded in either app is ready in both.
 */
export function LocalAiFields({
  port,
  model,
  disabled,
  onModel,
}: {
  port: LocalAiPort
  /** The chosen model's id (blank: the default). */
  model: string
  disabled: boolean
  onModel: (id: string) => void
}) {
  const id = useId()
  const { status, progress, failed } = useLocalEngine()
  useEffect(() => {
    void refreshLocalEngine(port)
  }, [port])

  if (!status) return <p className="dialog-note">Looking for the built-in model…</p>
  if (!status.supported) return <p className="dialog-note">{status.reason}</p>

  const chosen = status.models.find((m) => m.id === model) ?? status.models.find((m) => m.default) ?? status.models[0]
  const ready = !!chosen && chosen.installed && status.engineInstalled
  const download = (chosen?.size ?? 0) + (status.engineInstalled ? 0 : status.engineSize)
  const device = DEVICE[status.backend]

  return (
    <div className="local-ai">
      <div className="settings-grid">
        <label className="dialog-label" htmlFor={`${id}-model`}>
          Model:
        </label>
        <select
          id={`${id}-model`}
          className="dialog-field"
          value={chosen?.id ?? ""}
          disabled={disabled || !!progress}
          onChange={(e) => onModel(e.target.value)}
        >
          {status.models.map((m) => (
            <option key={m.id} value={m.id}>
              {m.label} ({sizeText(m.size)}){m.installed ? ", downloaded" : ""}
            </option>
          ))}
        </select>
      </div>
      {progress ? (
        <div className="local-ai-status">
          <progress
            max={progress.total || 1}
            value={progress.received}
            aria-label={progress.stage === "engine" ? "Downloading the engine" : "Downloading the model"}
          />
          <span>
            {progress.stage === "engine" ? "Downloading the engine…" : `Downloading ${progress.label.split(":")[0]}…`}{" "}
            {Math.floor((progress.received / (progress.total || 1)) * 100)}%
          </span>
          <button type="button" className="dialog-btn" onClick={() => void port.cancelInstall()}>
            Cancel
          </button>
        </div>
      ) : ready ? (
        <div className="local-ai-status">
          <span>Downloaded. It runs on this computer's {device}; nothing leaves it.</span>
          <button
            type="button"
            className="dialog-btn"
            disabled={disabled}
            onClick={() => void removeLocalModel(port, chosen.id)}
          >
            Remove
          </button>
        </div>
      ) : (
        <div className="local-ai-status">
          <button
            type="button"
            className="dialog-btn"
            disabled={disabled || !chosen}
            onClick={() => chosen && void installLocalModel(port, chosen.id)}
          >
            Download ({sizeText(download)})
          </button>
          <span>Downloaded once, then it works offline on this computer's {device}.</span>
        </div>
      )}
      {failed ? (
        <p className="dialog-note is-error" role="alert">
          {failed}
        </p>
      ) : null}
      <p className="dialog-note">
        Shared with Inkspire: a model downloaded in either app is ready in both, and removing it removes it from both.
      </p>
    </div>
  )
}
