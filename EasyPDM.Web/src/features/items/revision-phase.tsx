import { useState } from "react"

import { api } from "@/api/client"
import {
  isFixedPhaseKind,
  type Item,
  PHASE_LABEL_KEYS,
  phaseOfLabel,
  phaseRank,
  REVISION_PHASES,
  type RevisionPhase,
} from "@/api/types"
import { Button } from "@/components/ui/button"
import { FormError } from "@/components/ui/form-error"
import { Hint } from "@/components/ui/hint"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { useAuth } from "@/features/auth/use-auth"
import { useLanguage } from "@/i18n/use-language"
import { cn } from "@/lib/utils"

// ePDM-uk: фази ревізій R / Y / G — кольори «світлофора» зі слайда структури ревізійності.
const PHASE_CLASSES: Record<RevisionPhase, string> = {
  R: "border-red-300 bg-red-50 text-red-700 dark:border-red-800 dark:bg-red-950/60 dark:text-red-300",
  Y: "border-amber-300 bg-amber-50 text-amber-700 dark:border-amber-700 dark:bg-amber-950/60 dark:text-amber-300",
  G: "border-green-300 bg-green-50 text-green-700 dark:border-green-800 dark:bg-green-950/60 dark:text-green-300",
}

// Мітка ревізії ("R3", "G1") у кольорі її фази.
function RevisionBadge({
  label,
  phase,
  className,
}: {
  label: string | null | undefined
  phase?: RevisionPhase | null
  className?: string
}) {
  const { t } = useLanguage()
  if (!label) return null
  const p = phase ?? phaseOfLabel(label)
  return (
    <span
      className={cn(
        "inline-flex items-center rounded border px-1.5 py-px font-mono text-[11px] font-semibold leading-4",
        p ? PHASE_CLASSES[p] : "border-border text-muted-foreground",
        className
      )}
      title={p ? t("phase.badgeTitle", { phase: p, name: t(PHASE_LABEL_KEYS[p]) }) : undefined}
    >
      {label}
    </span>
  )
}

// Вибір фази трьома кнопками. minPhase — нижче не можна (фаза лише підвищується); fixedG —
// купівельні / стандартні / давальницькі вироби, доступна лише G. allowKeep додає «без зміни».
function PhasePicker({
  value,
  onChange,
  minPhase = "R",
  fixedG = false,
  allowKeep = false,
  disabled = false,
}: {
  value: RevisionPhase | null
  onChange: (phase: RevisionPhase | null) => void
  minPhase?: RevisionPhase
  fixedG?: boolean
  allowKeep?: boolean
  disabled?: boolean
}) {
  const { t } = useLanguage()
  return (
    <div className="flex flex-wrap items-center gap-1.5">
      {allowKeep && (
        <button
          type="button"
          disabled={disabled}
          onClick={() => onChange(null)}
          className={cn(
            "rounded border px-2 py-0.5 text-xs",
            value === null ? "border-foreground font-medium" : "border-border text-muted-foreground",
            disabled && "opacity-50"
          )}
        >
          {t("phase.keep")}
        </button>
      )}
      {REVISION_PHASES.map((p) => {
        const off = disabled || phaseRank(p) < phaseRank(minPhase) || (fixedG && p !== "G")
        return (
          <button
            key={p}
            type="button"
            disabled={off}
            onClick={() => onChange(p)}
            title={t(PHASE_LABEL_KEYS[p])}
            className={cn(
              "rounded border px-2 py-0.5 text-xs font-semibold",
              PHASE_CLASSES[p],
              value === p ? "ring-2 ring-offset-1 ring-current" : "opacity-70",
              off && "cursor-not-allowed opacity-30"
            )}
          >
            {p} · {t(PHASE_LABEL_KEYS[p])}
          </button>
        )
      })}
    </div>
  )
}

// Фаза поточної ревізії в панелі елемента. У статусі «В роботі» той, хто може редагувати
// елемент, обирає фазу одним кліком (сервер не пустить нижче фази попередньої ревізії).
// Адміністратор додатково може скоригувати фазу й номер у будь-якому статусі — для даних,
// що існували до запровадження фаз (усі вони після міграції стали R).
function RevisionPhaseControl({
  item,
  disabled = false,
  onChanged,
}: {
  item: Item
  disabled?: boolean
  onChanged: () => void | Promise<void>
}) {
  const { t } = useLanguage()
  const { user } = useAuth()
  const isAdmin = user?.role === "admin"
  const currentPhase: RevisionPhase = item.revisionPhase ?? phaseOfLabel(item.revisionLabel) ?? "R"
  const editable = item.status === "w_pracy" && !disabled
  const fixedG = isFixedPhaseKind(item.properties?.rodzaj)
  const [correction, setCorrection] = useState(false)
  const [draft, setDraft] = useState<RevisionPhase>(currentPhase)
  const [seq, setSeq] = useState("")
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)

  if (!editable && !isAdmin) return null
  const correcting = isAdmin && (correction || !editable)

  async function apply(phase: RevisionPhase, asCorrection: boolean) {
    setBusy(true)
    setError(null)
    try {
      const n = Number.parseInt(seq, 10)
      await api.setRevisionPhase(item.id, phase, asCorrection, asCorrection && n > 0 ? n : undefined)
      setSeq("")
      await onChanged()
    } catch (err) {
      setError(err instanceof Error ? err.message : t("phase.changeFailed"))
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="mt-2 flex flex-col gap-1">
      <div className="flex flex-wrap items-center gap-2">
        <Label>{t("phase.label")}</Label>
        <RevisionBadge label={item.revisionLabel} phase={currentPhase} />
        {isAdmin && editable && (
          <label className="flex items-center gap-1 text-xs text-muted-foreground">
            <input type="checkbox" checked={correction} onChange={(e) => setCorrection(e.target.checked)} />
            {t("phase.correction")}
          </label>
        )}
      </div>
      {correcting ? (
        <div className="flex flex-wrap items-center gap-2">
          <PhasePicker value={draft} onChange={(p) => p && setDraft(p)} disabled={busy} />
          <Input
            className="h-7 w-20"
            inputMode="numeric"
            placeholder={t("phase.seqLabel")}
            title={t("phase.seqLabel")}
            value={seq}
            onChange={(e) => setSeq(e.target.value.replace(/[^0-9]/g, ""))}
          />
          <Button size="sm" variant="outline" disabled={busy} onClick={() => void apply(draft, true)}>
            {t("phase.apply")}
          </Button>
        </div>
      ) : (
        <PhasePicker
          value={currentPhase}
          onChange={(p) => p && p !== currentPhase && void apply(p, false)}
          fixedG={fixedG}
          disabled={busy}
        />
      )}
      <Hint>{correcting ? t("phase.correctionHint") : fixedG ? t("phase.fixedHint") : t("phase.forwardHint")}</Hint>
      <FormError>{error}</FormError>
    </div>
  )
}

export { PhasePicker, RevisionBadge, RevisionPhaseControl }
