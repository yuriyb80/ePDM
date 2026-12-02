import { useCallback, useEffect, useState, type ReactNode } from "react"

import { LanguageContext } from "@/i18n/language-context"
import { translations, type Language, type TranslationKey } from "@/i18n/translations"
import { ukPlural } from "@/i18n/uk-plural"

const STORAGE_KEY = "pdm_language"

function readStoredLanguage(): Language {
  const stored = localStorage.getItem(STORAGE_KEY)
  return stored !== null && stored in translations ? (stored as Language) : "uk"
}

function LanguageProvider({ children }: { children: ReactNode }) {
  const [language, setLanguageState] = useState<Language>(readStoredLanguage)

  // Атрибут lang сторінки слідує за мовою інтерфейсу (переноси слів, перевірка правопису, читачі екрана).
  useEffect(() => {
    document.documentElement.lang = language
  }, [language])

  const setLanguage = useCallback((next: Language) => {
    setLanguageState(next)
    localStorage.setItem(STORAGE_KEY, next)
  }, [])

  const t = useCallback(
    (key: TranslationKey, params?: Record<string, string | number>) => {
      const template = translations[language][key]
      if (!params) return template
      return Object.entries(params).reduce(
        (acc, [name, value]) => acc.replaceAll(`{${name}}`, String(value)),
        template
      )
    },
    [language]
  )

  const tCount = useCallback(
    (count: number, singularKey: TranslationKey, pluralKey: TranslationKey) =>
      (language === "uk" ? ukPlural(count, singularKey) : null) ??
      translations[language][count === 1 ? singularKey : pluralKey],
    [language]
  )

  return (
    <LanguageContext.Provider value={{ language, setLanguage, t, tCount }}>
      {children}
    </LanguageContext.Provider>
  )
}

export { LanguageProvider }
