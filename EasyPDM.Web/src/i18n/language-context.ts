import { createContext } from "react"

import type { Language, TranslationKey } from "@/i18n/translations"

export interface LanguageContextValue {
  language: Language
  setLanguage: (language: Language) => void
  t: (key: TranslationKey, params?: Record<string, string | number>) => string
  // Слово поруч із числом у правильній формі множини (для "uk" — три форми, див. uk-plural.ts).
  tCount: (count: number, singularKey: TranslationKey, pluralKey: TranslationKey) => string
}

export const LanguageContext = createContext<LanguageContextValue | null>(null)
