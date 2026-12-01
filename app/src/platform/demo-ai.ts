import type { AiPort, LocalAiPort, LocalAiStatus, Platform } from "@cells/platform"

/**
 * A stand-in AI for the browser dev build (`?ai=demo`), so the AI tools can be tried and pictured without a model:
 * canned answers, streamed slowly. Never part of a production build (main.tsx only uses it under `import.meta.env.DEV`).
 */
const demoAi: AiPort = {
  available: true,
  async generate(request, onText, signal) {
    const reply = request.system.includes('"group_dates"')
      ? demoPivot(request.context, request.prompt)
      : request.system.includes('"formula"')
        ? '{"formula": "=SUMIF(A2:A6,\\"Rent\\",B2:B6)", "explanation": "Adds the costs in column B on rows where column A says Rent."}'
        : request.system.includes('"chart"')
          ? '{"chart": "column", "title": "Costs by month", "why": "A few categories compared side by side read best as columns."}'
          : request.prompt.startsWith("Explain")
            ? "Works out the total cost for the quarter.\n- SUM adds every number in its range.\n- B2:B6 is the Cost column, January to May.\nIt will miss rows added below row 6."
            : "- Total costs are 6,130 over five months.\n- Rent is the largest cost every month (1,200).\n- Water is the smallest, between 38 and 52.\n- Costs rose 8% from January to May."
    let sent = ""
    for (const word of reply.split(/(?<= )/)) {
      if (signal?.aborted) throw new Error("Stopped.")
      await new Promise((resolve) => setTimeout(resolve, 40))
      sent += word
      onText(word)
    }
    return sent
  },
  test: async () => "Connected to the demo AI.",
  keyStatus: async () => ({ openai: "missing", anthropic: "saved", compatible: "missing", storage: "keyring" }),
  saveKey: async (_provider, key) => (key ? "keyring" : "none"),
  local: demoLocal(),
}

/** The built-in engine, pretended: Inkspire's three models, a download that takes a few seconds. */
function demoLocal(): LocalAiPort {
  const state: LocalAiStatus = {
    supported: true,
    reason: "",
    backend: "cpu",
    engineInstalled: false,
    engineSize: 17_711_083,
    models: [
      {
        id: "qwen2.5-1.5b",
        label: "Small: Qwen2.5 1.5B Instruct",
        size: 1_117_320_736,
        installed: false,
        default: false,
      },
      {
        id: "qwen2.5-3b",
        label: "Standard: Qwen2.5 3B Instruct",
        size: 2_104_932_768,
        installed: false,
        default: true,
      },
      {
        id: "qwen2.5-7b",
        label: "Best quality: Qwen2.5 7B Instruct",
        size: 4_683_074_240,
        installed: false,
        default: false,
      },
    ],
    running: false,
    installing: false,
  }
  let cancelled = false
  return {
    status: async () => structuredClone(state),
    async install(modelId, onProgress) {
      const model = state.models.find((m) => m.id === modelId)
      if (!model) throw new Error("Choose one of the built-in models.")
      cancelled = false
      state.installing = true
      try {
        const steps: [stage: "engine" | "model", label: string, total: number][] = state.engineInstalled
          ? [["model", model.label, model.size]]
          : [
              ["engine", "Engine (cpu)", state.engineSize],
              ["model", model.label, model.size],
            ]
        for (const [stage, label, total] of steps) {
          for (let i = 1; i <= 20; i++) {
            if (cancelled) throw new Error("Stopped.")
            await new Promise((resolve) => setTimeout(resolve, 60))
            onProgress({ stage, label, received: (total * i) / 20, total })
          }
          if (stage === "engine") state.engineInstalled = true
        }
        model.installed = true
      } finally {
        state.installing = false
      }
    },
    cancelInstall: async () => {
      cancelled = true
    },
    async remove(modelId, engine) {
      const model = state.models.find((m) => m.id === modelId)
      if (model) model.installed = false
      if (engine) state.engineInstalled = false
    },
  }
}

/** A PivotTable layout from the columns listed: the first text column by the first number, biggest first. */
function demoPivot(context: string, prompt: string): string {
  const columns = [...context.matchAll(/^- (.+?): (text|numbers|dates)/gm)].map((m) => ({ name: m[1], kind: m[2] }))
  const text = columns.find((c) => c.kind === "text")?.name
  const number = columns.find((c) => c.kind === "numbers")?.name
  const date = columns.find((c) => c.kind === "dates")?.name
  if (!text && !date) return '{"problem": "The data has no column to group by."}'
  const rows = text ? [text] : [date]
  const per = /quarter/i.test(prompt) ? "quarters" : /month/i.test(prompt) ? "months" : null
  return JSON.stringify({
    rows,
    columns: per && date && text ? [date] : [],
    values: number ? [{ field: number, summary: "sum" }] : [{ field: rows[0], summary: "count" }],
    ...(per && date ? { group_dates: { field: date, by: [per, "years"] } } : {}),
    sort: { field: rows[0], by: number ?? rows[0], order: "descending" },
  })
}

export const withDemoAi = (platform: Platform): Platform => ({ ...platform, ai: demoAi })
