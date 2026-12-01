/**
 * The settings Cells shares with Inkspire, and how they're read from and merged into the shared file
 * (`docs/shared-settings.md`). Pure functions only; the store that uses them is `settings.ts`.
 *
 * The file is written by two apps, so Cells never writes it from memory: it reads the latest text, puts its own
 * values in at their places and leaves every other key (Inkspire's, a later version's) as it found it.
 */
import type { Theme, ThemeSlot } from "@cells/core"
import type { SystemFacts } from "@cells/platform"
import { DEFAULT_AUTOCORRECT, type AutoCorrectSettings } from "@/proofing/autocorrect"
import { DEFAULT_MATH_AUTOCORRECT, type MathAutoCorrectSettings } from "@/proofing/math-autocorrect"

export type ThemeChoice = "system" | "light" | "dark"

/**
 * The AI providers, as Inkspire names them. `lmstudio` and `compatible` both talk to an OpenAI-compatible endpoint
 * (LM Studio just starts from its usual address); `builtin` is the engine the desktop app runs itself, Inkspire's,
 * with Inkspire's files (its model's id in `aiModels.builtin`).
 */
export type AiProviderName = "builtin" | "ollama" | "lmstudio" | "compatible" | "openai" | "anthropic"
export const AI_PROVIDERS: AiProviderName[] = ["builtin", "ollama", "lmstudio", "compatible", "openai", "anthropic"]
export type AddressedProvider = "ollama" | "lmstudio" | "compatible"
export const DEFAULT_ADDRESSES: Record<AddressedProvider, string> = {
  ollama: "http://127.0.0.1:11434",
  lmstudio: "http://127.0.0.1:1234/v1",
  compatible: "",
}

/** Page Layout › Colors › Customize Colors: a colour set the person made (Office keeps these for all its apps). */
export type CustomThemeColors = { name: string; colors: Record<ThemeSlot, string> }
/** Page Layout › Fonts › Customize Fonts: a headings and body font pair the person made. */
export type CustomThemeFonts = { name: string; major: string; minor: string }

export const THEME_SLOTS: ThemeSlot[] = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
]

export type SharedSettings = {
  /** The name notes and comments are signed with (File › Options › User name in Excel). */
  name: string
  initials: string
  /** A BCP 47 tag such as `en-GB`; blank: the system's. */
  locale: string
  /** A short date pattern such as `dd/MM/yyyy`; blank: the locale's. */
  dateFormat: string
  /** Blank: the locale's. */
  decimalSeparator: string
  groupSeparator: string
  theme: ThemeChoice
  /** Cells' own first-run setup has been finished or skipped (Inkspire keeps its own under `apps.inkspire`). */
  setupDone: boolean
  /** Cells' AI tools are turned on (opt-in, per app: `apps.cells.ai`). */
  aiEnabled: boolean
  /** Text recognition on this device reads scanned PDFs (opt-in: `apps.cells.ocr`). */
  ocrEnabled: boolean
  /** Flash Fill offers the rest of a column while an entry is typed (Excel's "Automatically Flash Fill", on: `apps.cells.autoFlashFill`). */
  autoFlashFill: boolean
  /** The provider both apps use (`ai.provider`); blank until one is chosen. */
  aiProvider: AiProviderName | ""
  /** A model per provider (`ai.models`); blank: the provider's default. */
  aiModels: Partial<Record<AiProviderName, string>>
  /** Addresses of local and compatible endpoints (`ai.addresses`); blank: the default. */
  aiAddresses: Partial<Record<AddressedProvider, string>>
  /** Words added to the dictionary (Spelling › Add to Dictionary), shared by both apps (`proofing.customWords`). */
  dictionaryWords: string[]
  /** The dictionary Spelling uses, as a BCP 47 tag (`proofing.language`); "en-US" comes with the apps. */
  spellLanguage: string
  /** File › Options › Proofing: words Spelling passes over (`proofing.ignoreUppercase` …); all on, as in Excel. */
  ignoreUppercase: boolean
  ignoreNumbers: boolean
  ignoreAddresses: boolean
  /** AutoCorrect's options and the person's changes to its list (`proofing.autoCorrect`), shared as Office's are. */
  autoCorrect: AutoCorrectSettings
  /** Math AutoCorrect's options and the person's changes to its list (`proofing.mathAutoCorrect`), shared as Office's are. */
  mathAutoCorrect: MathAutoCorrectSettings
  /** Equation › Unicode or LaTeX: the format equations are typed in (`apps.cells.equationInput`). */
  equationInput: "unicode" | "latex"
  /** Insert › Equation › Ink Equation: handwriting recognized on the device, by a model downloaded once (opt-in). */
  inkEquation: boolean
  /** Custom theme colours, fonts and saved themes (`themes.colors`, `themes.fonts`, `themes.saved`), shared as Office's are. */
  themeColors: CustomThemeColors[]
  themeFonts: CustomThemeFonts[]
  savedThemes: Theme[]
  /** Hints that introduce Cells' special features are shown (on by default; `apps.cells.hints`). */
  hintsEnabled: boolean
  /** The hints already dismissed, by id (`apps.cells.hintsDismissed`); emptied by Show hints again. */
  hintsDismissed: string[]
  /** Cells looks for updates and downloads them by itself (on by default; `apps.cells.autoUpdate`). */
  autoUpdate: boolean
}

export const SETTINGS_VERSION = 1

export const DEFAULT_SETTINGS: SharedSettings = {
  name: "",
  initials: "",
  locale: "",
  dateFormat: "",
  decimalSeparator: "",
  groupSeparator: "",
  theme: "system",
  setupDone: false,
  aiEnabled: false,
  ocrEnabled: false,
  autoFlashFill: true,
  aiProvider: "",
  aiModels: {},
  aiAddresses: {},
  dictionaryWords: [],
  spellLanguage: "en-US",
  ignoreUppercase: true,
  ignoreNumbers: true,
  ignoreAddresses: true,
  autoCorrect: DEFAULT_AUTOCORRECT,
  mathAutoCorrect: DEFAULT_MATH_AUTOCORRECT,
  equationInput: "unicode",
  inkEquation: false,
  themeColors: [],
  themeFonts: [],
  savedThemes: [],
  hintsEnabled: true,
  hintsDismissed: [],
  autoUpdate: true,
}

type Json = Record<string, unknown>

const isObject = (value: unknown): value is Json => typeof value === "object" && value !== null && !Array.isArray(value)

function parseObject(text: string | null): Json {
  if (!text) return {}
  try {
    const value = JSON.parse(text) as unknown
    return isObject(value) ? value : {}
  } catch {
    return {}
  }
}

const section = (root: Json, key: string): Json => (isObject(root[key]) ? root[key] : {})
const text = (value: unknown) => (typeof value === "string" ? value : "")

/** The settings in a shared file's text; anything missing or of the wrong type is the default. */
export function parseShared(source: string | null): SharedSettings {
  const root = parseObject(source)
  const user = section(root, "user")
  const regional = section(root, "regional")
  const appearance = section(root, "appearance")
  const cells = section(section(root, "apps"), "cells")
  const ai = section(root, "ai")
  const proofing = section(root, "proofing")
  const themes = section(root, "themes")
  const theme = appearance.theme
  const strings = (value: unknown, keys: readonly string[]) =>
    Object.fromEntries(
      keys.filter((k) => isObject(value) && typeof value[k] === "string").map((k) => [k, (value as Json)[k]]),
    )
  return {
    name: text(user.name),
    initials: text(user.initials),
    locale: text(regional.locale),
    dateFormat: text(regional.dateFormat),
    decimalSeparator: text(regional.decimalSeparator),
    groupSeparator: text(regional.groupSeparator),
    theme: theme === "light" || theme === "dark" ? theme : "system",
    setupDone: cells.setupDone === true,
    aiEnabled: cells.ai === true,
    ocrEnabled: cells.ocr === true,
    autoFlashFill: cells.autoFlashFill !== false,
    aiProvider: AI_PROVIDERS.includes(ai.provider as AiProviderName) ? (ai.provider as AiProviderName) : "",
    aiModels: strings(ai.models, AI_PROVIDERS),
    aiAddresses: strings(ai.addresses, Object.keys(DEFAULT_ADDRESSES)),
    dictionaryWords: Array.isArray(proofing.customWords)
      ? proofing.customWords.filter((w): w is string => typeof w === "string" && w.trim() !== "")
      : [],
    spellLanguage: text(proofing.language) || "en-US",
    ignoreUppercase: proofing.ignoreUppercase !== false,
    ignoreNumbers: proofing.ignoreNumbers !== false,
    ignoreAddresses: proofing.ignoreAddresses !== false,
    autoCorrect: parseAutoCorrect(proofing.autoCorrect),
    mathAutoCorrect: parseMathAutoCorrect(proofing.mathAutoCorrect),
    equationInput: cells.equationInput === "latex" ? "latex" : "unicode",
    inkEquation: cells.inkEquation === true,
    themeColors: list(themes.colors, parseColors),
    themeFonts: list(themes.fonts, parseFonts),
    savedThemes: list(themes.saved, parseSavedTheme),
    hintsEnabled: cells.hints !== false,
    hintsDismissed: Array.isArray(cells.hintsDismissed)
      ? cells.hintsDismissed.filter((id): id is string => typeof id === "string")
      : [],
    autoUpdate: cells.autoUpdate !== false,
  }
}

const HEX = /^[0-9A-Fa-f]{6}$/

/** A list's entries that read well, by name (the last of a name wins, as a list written whole has one of each). */
function list<T extends { name: string }>(value: unknown, parse: (v: Json) => T | null): T[] {
  if (!Array.isArray(value)) return []
  const byName = new Map<string, T>()
  for (const v of value) {
    const item = isObject(v) ? parse(v) : null
    if (item) byName.set(item.name, item)
  }
  return [...byName.values()]
}

function slotColors(value: unknown): Record<ThemeSlot, string> | null {
  if (!isObject(value) || !THEME_SLOTS.every((k) => typeof value[k] === "string" && HEX.test(value[k] as string)))
    return null
  return Object.fromEntries(THEME_SLOTS.map((k) => [k, (value[k] as string).toUpperCase()])) as Record<
    ThemeSlot,
    string
  >
}

function parseColors(v: Json): CustomThemeColors | null {
  const colors = slotColors(v.colors)
  return text(v.name).trim() && colors ? { name: text(v.name).trim(), colors } : null
}

function parseFonts(v: Json): CustomThemeFonts | null {
  const [name, major, minor] = [text(v.name).trim(), text(v.major).trim(), text(v.minor).trim()]
  return name && major && minor ? { name, major, minor } : null
}

function parseSavedTheme(v: Json): Theme | null {
  const colors = slotColors(v.colors)
  const fonts = isObject(v.fonts) ? parseFonts({ name: "x", ...v.fonts }) : null
  const name = text(v.name).trim()
  if (!name || !colors || !fonts) return null
  const theme: Theme = { name, colors, fonts: { major: fonts.major, minor: fonts.minor } }
  if (text(v.colorsName)) theme.colorsName = text(v.colorsName)
  if (text(v.fontsName)) theme.fontsName = text(v.fontsName)
  if (isObject(v.effects) && text(v.effects.name) && /^<a:fmtScheme\b/.test(text(v.effects.scheme)))
    theme.effects = { name: text(v.effects.name), scheme: text(v.effects.scheme) }
  return theme
}

/** AutoCorrect's settings in the file: each option on unless it says false; pairs and names of the right types. */
function parseAutoCorrect(value: unknown): AutoCorrectSettings {
  const v = isObject(value) ? value : {}
  const on = (key: string) => v[key] !== false
  return {
    twoInitialCaps: on("twoInitialCaps"),
    sentenceCaps: on("sentenceCaps"),
    dayNames: on("dayNames"),
    capsLock: on("capsLock"),
    replaceText: on("replaceText"),
    added: Array.isArray(v.added)
      ? v.added.filter(
          (p): p is [string, string] =>
            Array.isArray(p) && p.length === 2 && typeof p[0] === "string" && p[0] !== "" && typeof p[1] === "string",
        )
      : [],
    removed: Array.isArray(v.removed) ? v.removed.filter((x): x is string => typeof x === "string") : [],
  }
}

/** Math AutoCorrect's settings in the file: outside math regions off unless it says true; the list as AutoCorrect's. */
function parseMathAutoCorrect(value: unknown): MathAutoCorrectSettings {
  const v = isObject(value) ? value : {}
  const list = parseAutoCorrect(v)
  return { outside: v.outside === true, replaceText: v.replaceText !== false, added: list.added, removed: list.removed }
}

/** Whether the file holds anything a person set (Inkspire's setup, or Cells' own), to say so in the setup. */
export function hasSharedValues(source: string | null): boolean {
  const s = parseShared(source)
  return Boolean(s.name || s.locale || s.dateFormat)
}

/** Where each setting lives in the file: `[section, key]`, or `["apps", "cells", key]` for Cells' own. */
const PLACES: Record<keyof SharedSettings, string[]> = {
  name: ["user", "name"],
  initials: ["user", "initials"],
  locale: ["regional", "locale"],
  dateFormat: ["regional", "dateFormat"],
  decimalSeparator: ["regional", "decimalSeparator"],
  groupSeparator: ["regional", "groupSeparator"],
  theme: ["appearance", "theme"],
  setupDone: ["apps", "cells", "setupDone"],
  aiEnabled: ["apps", "cells", "ai"],
  ocrEnabled: ["apps", "cells", "ocr"],
  autoFlashFill: ["apps", "cells", "autoFlashFill"],
  aiProvider: ["ai", "provider"],
  aiModels: ["ai", "models"],
  aiAddresses: ["ai", "addresses"],
  dictionaryWords: ["proofing", "customWords"],
  spellLanguage: ["proofing", "language"],
  ignoreUppercase: ["proofing", "ignoreUppercase"],
  ignoreNumbers: ["proofing", "ignoreNumbers"],
  ignoreAddresses: ["proofing", "ignoreAddresses"],
  autoCorrect: ["proofing", "autoCorrect"],
  mathAutoCorrect: ["proofing", "mathAutoCorrect"],
  equationInput: ["apps", "cells", "equationInput"],
  inkEquation: ["apps", "cells", "inkEquation"],
  themeColors: ["themes", "colors"],
  themeFonts: ["themes", "fonts"],
  savedThemes: ["themes", "saved"],
  hintsEnabled: ["apps", "cells", "hints"],
  hintsDismissed: ["apps", "cells", "hintsDismissed"],
  autoUpdate: ["apps", "cells", "autoUpdate"],
}

/**
 * The file's text with the changed settings put in at their places. Only those: a value the other app changed since
 * Cells last read the file stays as that app wrote it. Every other key is kept too.
 */
export function mergeShared(source: string | null, changes: Partial<SharedSettings>): string {
  const root = parseObject(source)
  root.version = typeof root.version === "number" && root.version > SETTINGS_VERSION ? root.version : SETTINGS_VERSION
  for (const [key, value] of Object.entries(changes) as [keyof SharedSettings, unknown][]) {
    const path = PLACES[key]
    if (!path || value === undefined) continue
    let at = root
    for (const part of path.slice(0, -1)) {
      at[part] = isObject(at[part]) ? { ...at[part] } : {}
      at = at[part] as Json
    }
    const last = path[path.length - 1]
    // A map (models, addresses) is merged key by key, so the other app's entries for other providers stay.
    // Added words join the file's list, so a word the other app added meanwhile stays.
    if (key === "dictionaryWords" && Array.isArray(value)) {
      const had = Array.isArray(at[last]) ? (at[last] as unknown[]).filter((w) => typeof w === "string") : []
      at[last] = [...new Set([...had, ...value])]
      continue
    }
    at[last] = isObject(value) ? { ...(isObject(at[last]) ? at[last] : {}), ...value } : value
  }
  return JSON.stringify(root, null, 2) + "\n"
}

// What follows is taken from Inkspire (src/document/user-settings.ts), so both apps guess the same from the system.

/** `en_GB.UTF-8` → `en-GB`; `C`, `POSIX` and empty give "". */
export function localeFromEnvironment(value: string | undefined): string {
  const base = (value ?? "").trim().split(/[.@]/)[0]
  if (!base || base === "C" || base === "POSIX") return ""
  try {
    return Intl.getCanonicalLocales(base.replace(/_/g, "-"))[0] ?? ""
  } catch {
    return ""
  }
}

export function initialsOf(name: string): string {
  return name
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 3)
    .map((word) => Array.from(word)[0]?.toUpperCase() ?? "")
    .join("")
}

/** The short date pattern a locale uses, such as `dd/MM/yyyy`; "" when it cannot be worked out. */
export function datePatternFor(locale: string): string {
  if (!locale) return ""
  try {
    const parts = new Intl.DateTimeFormat(locale, { day: "2-digit", month: "2-digit", year: "numeric" }).formatToParts(
      new Date(2031, 10, 22),
    )
    return parts
      .map((part) =>
        part.type === "day" ? "dd" : part.type === "month" ? "MM" : part.type === "year" ? "yyyy" : part.value,
      )
      .join("")
  } catch {
    return ""
  }
}

export function separatorsFor(locale: string): { decimal: string; group: string } {
  if (!locale) return { decimal: "", group: "" }
  try {
    const parts = new Intl.NumberFormat(locale).formatToParts(1234567.5)
    return {
      decimal: parts.find((part) => part.type === "decimal")?.value ?? "",
      group: parts.find((part) => part.type === "group")?.value ?? "",
    }
  } catch {
    return { decimal: "", group: "" }
  }
}

/**
 * A name read from an account name such as `john.smith`, `jane_doe` or `MariaGarcia`: only when it falls apart into
 * two or more plain words. `alex99` or `admin` say nothing about a person, so they give "".
 */
export function nameFromAccount(account: string): string {
  const words = account
    .trim()
    .replace(/([\p{Ll}])(\p{Lu})/gu, "$1 $2")
    .split(/[\s._-]+/)
    .filter(Boolean)
  if (words.length < 2 || !words.every((word) => /^\p{L}{2,}$/u.test(word))) return ""
  return words.map((word) => word[0]!.toUpperCase() + word.slice(1).toLowerCase()).join(" ")
}

/**
 * The setup's starting values from the system. The environment wins (`LC_ALL`, then `LC_TIME`/`LC_NUMERIC` for the
 * date and number formats, then `LANG`), the browser's locale fills in only when it says nothing, and what isn't
 * known stays blank.
 */
export function detectSettings(facts: SystemFacts): SharedSettings {
  const general = localeFromEnvironment(facts.lc_all) || localeFromEnvironment(facts.lang)
  const locale = general || localeFromEnvironment(facts.intlLocale?.replace("-", "_"))
  const timeLocale = localeFromEnvironment(facts.lc_all) || localeFromEnvironment(facts.lc_time) || locale
  const numberLocale = localeFromEnvironment(facts.lc_all) || localeFromEnvironment(facts.lc_numeric) || locale
  const name = (facts.full_name ?? "").trim() || nameFromAccount(facts.user ?? "")
  const separators = separatorsFor(numberLocale)
  return {
    ...DEFAULT_SETTINGS,
    name,
    initials: initialsOf(name),
    locale,
    dateFormat: datePatternFor(timeLocale),
    decimalSeparator: separators.decimal,
    groupSeparator: separators.group,
  }
}

/** The languages and regions offered in the setup and Options; anything else is typed in. (Inkspire's list.) */
export const LOCALE_OPTIONS = [
  "en-US",
  "en-GB",
  "en-AU",
  "en-CA",
  "en-IN",
  "fr-FR",
  "fr-CA",
  "de-DE",
  "de-CH",
  "es-ES",
  "es-MX",
  "it-IT",
  "pt-BR",
  "pt-PT",
  "nl-NL",
  "sv-SE",
  "da-DK",
  "nb-NO",
  "fi-FI",
  "pl-PL",
  "cs-CZ",
  "ru-RU",
  "tr-TR",
  "ar-SA",
  "he-IL",
  "hi-IN",
  "ja-JP",
  "ko-KR",
  "zh-CN",
  "zh-TW",
]

export const DATE_FORMAT_OPTIONS = [
  "M/d/yyyy",
  "MM/dd/yyyy",
  "d/M/yyyy",
  "dd/MM/yyyy",
  "dd.MM.yyyy",
  "d.M.yyyy",
  "yyyy-MM-dd",
  "yyyy/MM/dd",
  "dd-MM-yyyy",
]

/** A locale's name in English for the lists ("English (United Kingdom)"); the tag itself when unknown. */
export function localeLabel(tag: string): string {
  try {
    return new Intl.DisplayNames(["en"], { type: "language" }).of(tag) ?? tag
  } catch {
    return tag
  }
}
