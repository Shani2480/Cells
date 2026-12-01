# AI tools

Home › AI Tools, in the place Excel has Copilot (PLAN.md Phase 5, decided 2026-11-15: Cells uses Inkspire's AI
providers and keys, opt-in). Off until the person turns it on, in the first-run setup's last step or File › Options ›
AI.

## The tools

| Tool                | Sends                                              | Gives                                             |
| ------------------- | -------------------------------------------------- | ------------------------------------------------- |
| Formula from Words… | the description, the cells around the active cell  | a formula, checked to parse, inserted on Insert   |
| Explain Formula     | the active cell's formula and the cells around it  | a short explanation (Copy)                        |
| Suggest a Chart     | the selection (or the data around the active cell) | one of nine chart types and a title; Insert Chart |
| Summarize Data      | the selection (or the data around the active cell) | three to five lines (Copy)                        |
| Describe PivotTable | the data's column names, kinds and a few values    | a PivotTable layout, previewed; OK or Apply       |

Cells are sent as `A1: Item | B1: Cost` lines, at most 60 rows and 26 columns, with formulas as written and the value
they show. Every dialog says what it sends and where ("…to Anthropic, outside this computer" or "…on this computer"),
and nothing goes into the workbook until the person chooses Insert or Insert Chart (one Undo step). A reply that isn't
a formula Cells can read, or a chart Cells draws, is shown as a problem instead.

"Describe the PivotTable you want" lives in Recommended PivotTables and the PivotTable Fields pane, and only shows
while the AI tools are on and set up. It never sends rows: a text column is described by up to six of its values, a
number or date column by its smallest and largest. The model only picks the layout (`app/src/ai/pivot-prompt.ts`,
`DescribePivot.tsx`, `DescribePivotDialog.tsx`); Cells' PivotTable engine works out every number.

Code: `app/src/ai/prompts.ts` (requests and reading replies), `app/src/ai/AiDialog.tsx`, `app/src/ai/client.ts`
(where requests go), `app/src/settings/AiFields.tsx` (Options and setup), `src-tauri/src/ai.rs`.

## Providers and keys (shared with Inkspire)

- **Choice:** `ai.provider`, `ai.models.<provider>` and `ai.addresses.<provider>` in the shared settings file
  (`docs/shared-settings.md`), with Inkspire's names: `builtin`, `ollama`, `lmstudio`, `compatible`, `openai`,
  `anthropic`. Whether the tools are on is Cells' own (`apps.cells.ai`).
- **Keys:** the system keyring, service `com.aiword.app.ai`, account `openai`, `anthropic` or `compatible`, as
  Inkspire's `secrets.rs`. Without a keyring, Inkspire's owner-only file `<config dir>/com.aiword.app/ai-keys.json`.
  `OPENAI_API_KEY` and `ANTHROPIC_API_KEY` work too. Keys stay in the Rust process; the webview only learns whether
  one is saved.
- **Requests** go from Rust (`ai_generate`, streamed as `ai-chunk` events, `ai_cancel` stops one). Ollama only on this
  computer; an OpenAI-compatible endpoint (LM Studio) over https, or http on this computer or the local network.
- **Built-in engine** (`builtin`, Linux, Windows and macOS): Inkspire's, with Inkspire's files
  (`src-tauri/src/local_ai.rs`). Its pinned llama.cpp `llama-server` and the Qwen2.5 models (Small 1.5B, Standard 3B,
  Best quality 7B) download on first use into `<data dir>/com.aiword.app/local-ai`, each checked against its SHA-256,
  so a model either app downloaded serves both and either can remove it. Linux: the Vulkan build on a discrete
  graphics card, the CPU build otherwise. Windows (x64 and Arm): the Vulkan build where the graphics driver installed
  Vulkan (`vulkan-1.dll`), the CPU build otherwise; its `.zip` is unpacked by Windows' own `tar.exe`, and it runs
  without a console window. macOS: one build, on the graphics chip (Metal) on Apple silicon, on the processor on an
  Intel Mac. A GPU build that won't start leaves `vulkan-failed`, and the CPU build is used from then on. It starts on
  the first request on a random localhost port, and stops after ten quiet minutes and when Cells closes: on Linux a
  parent-death signal and on Windows a job object make sure even when Cells is killed; macOS has neither, so Cells
  notes the engine's process (`engine-cells.pid`) and stops a left-over one the next time it starts it. Opt-in,
  offered with its download size in the setup's AI step and File › Options › AI (`LocalAiFields.tsx`); Android says
  why it can't run there (no child processes) and points to a key or a computer on the network. The engine's tests
  and the live check run on Windows and a Mac in `.github/workflows/engine.yml`. A live check with a real model: `CELLS_LIVE_ROOT=/some/folder cargo test --lib
live_builtin_engine -- --ignored --nocapture` (downloads a model, a gigabyte or more).
- **Ink Equation** (Insert › Equation › Ink Equation) reads handwriting on the device, in every build (the browser
  one too): Pix2Text's formula recognizer (MFR 1.5, MIT, a TrOCR encoder/decoder exported to ONNX) run by
  onnxruntime-web in a worker (`app/src/ink/`), WebGPU on a real graphics card, WebAssembly on the processor
  otherwise (one thread unless the page is cross-origin isolated). Opt-in (`apps.cells.inkEquation`, the setup's AI
  step, File › Options › AI): the runtime's WebAssembly (jsDelivr, pinned to the npm version in package.json) and the
  model (Hugging Face, pinned to a commit) download once, 149 MB, each checked against its SHA-256 and kept in
  IndexedDB (`cells-models`); the build leaves the runtime's WebAssembly out (vite.config.ts). The model reads a
  384×384 picture of the ink and writes LaTeX, which `parseLatex` builds up. About 4 s on one processor thread.
- The browser build has no AI (it can't keep keys or reach local models). `?ai=demo` in the dev build gives canned
  answers, for trying the dialogs.
