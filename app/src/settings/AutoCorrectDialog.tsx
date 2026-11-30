import { useMemo, useState } from "react"
import { autoCorrectEntries, BUILT_IN_ENTRIES, type AutoCorrectSettings } from "@/proofing/autocorrect"
import {
  BUILT_IN_MATH_ENTRIES,
  mathAutoCorrectEntries,
  type MathAutoCorrectSettings,
} from "@/proofing/math-autocorrect"
import { Dialog } from "@/shell/Dialog"

type Tab = "text" | "math"

/** A list of replacements as either tab keeps it: entries the person added, and built-in ones they deleted. */
type Edits = { added: [string, string][]; removed: string[] }

/**
 * Excel's AutoCorrect dialog (File › Options › Proofing › AutoCorrect Options…): its AutoCorrect tab (the four fixes,
 * Replace text as you type, and the list) and its Math AutoCorrect tab (the rules for equations, and whether they
 * work outside them). Typing in Replace finds the entry; Add puts a new one in (Replace when the name is in the
 * list), Delete takes the selected one out. OK hands both back to Excel Options.
 */
export function AutoCorrectDialog({
  value,
  math: mathValue,
  onDone,
  onCancel,
}: {
  value: AutoCorrectSettings
  math: MathAutoCorrectSettings
  onDone: (next: AutoCorrectSettings, math: MathAutoCorrectSettings) => void
  onCancel: () => void
}) {
  const [tab, setTab] = useState<Tab>("text")
  const [draft, setDraft] = useState<AutoCorrectSettings>(value)
  const [math, setMath] = useState<MathAutoCorrectSettings>(mathValue)
  const textEntries = useMemo(() => autoCorrectEntries(draft), [draft])
  const mathEntries = useMemo(() => mathAutoCorrectEntries(math), [math])

  const check = (key: "twoInitialCaps" | "sentenceCaps" | "dayNames" | "capsLock" | "replaceText", label: string) => (
    <label className="dialog-radio">
      <input type="checkbox" checked={draft[key]} onChange={(e) => setDraft({ ...draft, [key]: e.target.checked })} />
      <span>{label}</span>
    </label>
  )
  const mathCheck = (key: "outside" | "replaceText", label: string) => (
    <label className="dialog-radio">
      <input type="checkbox" checked={math[key]} onChange={(e) => setMath({ ...math, [key]: e.target.checked })} />
      <span>{label}</span>
    </label>
  )

  return (
    <Dialog
      title="AutoCorrect: English (United States)"
      width={480}
      onCancel={onCancel}
      onAccept={() => onDone(draft, math)}
    >
      <div className="fc-tabs" role="tablist">
        {(
          [
            ["text", "AutoCorrect"],
            ["math", "Math AutoCorrect"],
          ] as const
        ).map(([id, label]) => (
          <button
            key={id}
            type="button"
            role="tab"
            aria-selected={tab === id}
            className="fc-tab"
            onClick={() => setTab(id)}
          >
            {label}
          </button>
        ))}
      </div>
      {tab === "text" ? (
        <div className="autocorrect" role="tabpanel" aria-label="AutoCorrect">
          {check("twoInitialCaps", "Correct TWo INitial CApitals")}
          {check("sentenceCaps", "Capitalize first letter of sentences")}
          {check("dayNames", "Capitalize names of days")}
          {check("capsLock", "Correct accidental use of cAPS LOCK key")}
          {check("replaceText", "Replace text as you type")}
          <EntryList
            key="text"
            label="AutoCorrect entries"
            entries={textEntries}
            builtIn={BUILT_IN_ENTRIES}
            enabled={draft.replaceText}
            edits={draft}
            onEdit={(edits) => setDraft({ ...draft, ...edits })}
          />
        </div>
      ) : (
        <div className="autocorrect" role="tabpanel" aria-label="Math AutoCorrect">
          {mathCheck("outside", "Use Math AutoCorrect rules outside of math regions")}
          <p className="dialog-note">When used outside of math regions, the rules that start with \ are used.</p>
          {mathCheck("replaceText", "Replace text as you type")}
          <EntryList
            key="math"
            label="Math AutoCorrect entries"
            entries={mathEntries}
            builtIn={BUILT_IN_MATH_ENTRIES}
            enabled={math.replaceText}
            edits={math}
            onEdit={(edits) => setMath({ ...math, ...edits })}
          />
        </div>
      )}
    </Dialog>
  )
}

/** Replace and With, the list, and Add (or Replace) and Delete. */
function EntryList({
  label,
  entries,
  builtIn,
  enabled,
  edits,
  onEdit,
}: {
  label: string
  entries: Map<string, string>
  builtIn: [string, string][]
  enabled: boolean
  edits: Edits
  onEdit: (edits: Edits) => void
}) {
  const [from, setFrom] = useState("")
  const [to, setTo] = useState("")
  const sorted = useMemo(() => [...entries].sort(([a], [b]) => a.localeCompare(b)), [entries])
  const found = sorted.find(([f]) => f === from)
  const built = useMemo(() => new Set(builtIn.map(([f]) => f)), [builtIn])
  const add = () => {
    const name = from.trim()
    if (!name || !to) return
    onEdit({
      added: [...edits.added.filter(([f]) => f !== name), [name, to]],
      removed: edits.removed.filter((f) => f !== name),
    })
  }
  const remove = () => {
    if (!found) return
    onEdit({
      added: edits.added.filter(([f]) => f !== found[0]),
      removed: built.has(found[0]) ? [...edits.removed, found[0]] : edits.removed,
    })
    setFrom("")
    setTo("")
  }
  return (
    <>
      <div className="autocorrect-fields">
        <label className="dialog-label" htmlFor="autocorrect-from">
          Replace:
        </label>
        <label className="dialog-label" htmlFor="autocorrect-to">
          With:
        </label>
        <input
          id="autocorrect-from"
          className="dialog-field"
          value={from}
          disabled={!enabled}
          onChange={(e) => {
            setFrom(e.target.value)
            const hit = entries.get(e.target.value)
            if (hit !== undefined) setTo(hit)
          }}
        />
        <input
          id="autocorrect-to"
          className="dialog-field"
          value={to}
          disabled={!enabled}
          onChange={(e) => setTo(e.target.value)}
        />
      </div>
      <div className="dialog-list autocorrect-list" role="listbox" aria-label={label}>
        {sorted.map(([f, t]) => (
          <button
            key={f}
            type="button"
            role="option"
            aria-selected={f === from}
            aria-label={`${f}, ${t}`}
            className={`dialog-list-item autocorrect-row${f === from ? " is-selected" : ""}`}
            disabled={!enabled}
            onClick={() => {
              setFrom(f)
              setTo(t)
            }}
          >
            <span>{f}</span>
            <span>{t}</span>
          </button>
        ))}
      </div>
      <div className="autocorrect-buttons">
        <button
          type="button"
          className="dialog-btn"
          disabled={!enabled || !from.trim() || !to || (found && found[1] === to)}
          onClick={add}
        >
          {found ? "Replace" : "Add"}
        </button>
        <button type="button" className="dialog-btn" disabled={!enabled || !found} onClick={remove}>
          Delete
        </button>
      </div>
    </>
  )
}
