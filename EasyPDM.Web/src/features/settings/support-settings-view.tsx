import { Coffee } from "lucide-react"

import { SectionLabel } from "@/components/ui/section-label"
import { useLanguage } from "@/i18n/use-language"

// Linki autora — stałe, wpisane wprost (nie ustawienia do zmiany przez użytkownika),
// zob. README.md dla tych samych linków po stronie GitHuba.
const BUY_ME_A_COFFEE_URL = "https://buymeacoffee.com/easypdm"

function SupportSettingsView() {
  const { t } = useLanguage()
  // ePDM: польську версію прибрано, тож лишилося одне посилання — Buy Me A Coffee.
  const url = BUY_ME_A_COFFEE_URL
  const label = t("support.buyMeACoffeeLabel")
  const domain = "buymeacoffee.com/easypdm"

  return (
    <div className="mx-auto max-w-2xl">
      <h2 className="mb-4 text-lg font-semibold tracking-tight">{t("support.title")}</h2>

      <div className="rounded-xl bg-card p-4 ring-1 ring-foreground/10">
        <SectionLabel>{t("support.heading")}</SectionLabel>
        <p className="text-sm text-muted-foreground">{t("support.description")}</p>

        <a
          href={url}
          target="_blank"
          rel="noreferrer"
          className="mt-3 flex items-center gap-3 rounded-xl bg-[#FFDD00] p-4 text-black
            transition-transform hover:scale-[1.01] hover:brightness-95 active:scale-[0.99]"
        >
          <Coffee className="size-8 shrink-0" strokeWidth={1.75} />
          <div className="flex flex-col">
            <span className="font-semibold">{label}</span>
            <span className="text-sm opacity-80">{domain}</span>
          </div>
        </a>
      </div>
    </div>
  )
}

export { SupportSettingsView }
