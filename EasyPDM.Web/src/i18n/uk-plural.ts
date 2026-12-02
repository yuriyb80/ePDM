// Українська має три форми множини (1 елемент, 2–4 елементи, 5+ елементів), а словник
// translations.ts — лише дві (singular/plural, як pl/en/de). Для "uk" слова, що стоять поруч
// із числом, беруться звідси; для інших мов — як і раніше, з пари ключів словника.
import type { TranslationKey } from "@/i18n/translations"

const UK_FORMS: Partial<Record<TranslationKey, [string, string, string]>> = {
  "project.itemSingular": ["елемент", "елементи", "елементів"],
  "manufacturer.contactSingular": ["контакт", "контакти", "контактів"],
  "storage.fileSingular": ["файл", "файли", "файлів"],
}

export function ukPlural(n: number, singularKey: TranslationKey): string | null {
  const forms = UK_FORMS[singularKey]
  if (!forms) return null
  const mod10 = Math.abs(n) % 10
  const mod100 = Math.abs(n) % 100
  if (mod10 === 1 && mod100 !== 11) return forms[0]
  if (mod10 >= 2 && mod10 <= 4 && (mod100 < 12 || mod100 > 14)) return forms[1]
  return forms[2]
}
