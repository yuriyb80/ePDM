import { useCallback, useEffect, useMemo, useState } from "react"
import { ArrowRight, Trash2 } from "lucide-react"

import { api } from "@/api/client"
import type { PartNumberReservation, PartNumberType } from "@/api/types"
import { Button } from "@/components/ui/button"
import { ConfirmDialog } from "@/components/ui/confirm-dialog"
import { FormError } from "@/components/ui/form-error"
import { Hint } from "@/components/ui/hint"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select"
import { SuggestInput } from "@/components/ui/suggest-input"
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table"
import type { TranslationKey } from "@/i18n/translations"
import { useLanguage } from "@/i18n/use-language"
import { cn } from "@/lib/utils"

// "Призначення номерів": rezerwacja unikalnego, losowego 5-cyfrowego numeru części.
// Kod części pojawia się dopiero, gdy wypełniono typ, kod projektu, nazwę, inżyniera i datę;
// nie da się go edytować. Numer z podglądu pochodzi z serwera (GET /api/part-numbers/next),
// a rezerwacja zwraca numer faktycznie zapisany -- ten pokazuje się w komunikacie i na liście.

const TYPES: { value: PartNumberType; labelKey: TranslationKey; suffix: string }[] = [
  { value: "manufacturing", labelKey: "partNumbers.type.manufacturing", suffix: "" },
  { value: "electro", labelKey: "partNumbers.type.electro", suffix: "E" },
  { value: "purchased", labelKey: "partNumbers.type.purchased", suffix: "P" },
]

// To samo co PartNumberEndpoints.ProjectCodePattern po stronie serwera.
const PROJECT_CODE = /^[A-Z][A-Z0-9_-]{0,19}$/

function today(): string {
  const d = new Date()
  const pad = (n: number) => String(n).padStart(2, "0")
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
}

function formatDate(iso: string): string {
  const [y, m, d] = iso.split("-")
  return d ? `${d}.${m}.${y}` : iso
}

function PartNumbersView({ isAdmin }: { isAdmin: boolean }) {
  const { t } = useLanguage()

  const [reservations, setReservations] = useState<PartNumberReservation[]>([])
  const [projectCodes, setProjectCodes] = useState<string[]>([])

  const [type, setType] = useState<PartNumberType | "">("")
  const [projectCode, setProjectCode] = useState("")
  const [name, setName] = useState("")
  const [engineer, setEngineer] = useState("")
  const [date, setDate] = useState(today)
  const [note, setNote] = useState("")

  // Numer z podglądu (bez przyrostka). Trzymany między zmianami typu -- zmiana typu zmienia
  // tylko literę, nie losuje nowego numeru.
  const [previewNumber, setPreviewNumber] = useState<string | null>(null)
  const [pending, setPending] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [lastReserved, setLastReserved] = useState<PartNumberReservation | null>(null)
  const [search, setSearch] = useState("")

  const [confirmingDelete, setConfirmingDelete] = useState<PartNumberReservation | null>(null)
  const [deletePending, setDeletePending] = useState(false)
  const [deleteError, setDeleteError] = useState<string | null>(null)

  const refetch = useCallback(async () => {
    const [list, codes] = await Promise.all([api.getPartNumbers(), api.getPartNumberProjects()])
    setReservations(list)
    setProjectCodes(codes)
  }, [])

  useEffect(() => {
    refetch().catch((err) => setError(err instanceof Error ? err.message : String(err)))
  }, [refetch])

  const normalizedProject = projectCode.trim().toUpperCase()
  const projectInvalid = normalizedProject !== "" && !PROJECT_CODE.test(normalizedProject)
  const complete =
    type !== "" && PROJECT_CODE.test(normalizedProject) && name.trim() !== "" && engineer.trim() !== "" && date !== ""

  useEffect(() => {
    if (!complete || previewNumber) return
    let cancelled = false
    api
      .getNextPartNumber()
      .then((r) => {
        if (!cancelled) setPreviewNumber(r.number)
      })
      .catch((err) => {
        if (!cancelled) setError(err instanceof Error ? err.message : String(err))
      })
    return () => {
      cancelled = true
    }
  }, [complete, previewNumber])

  const suffix = TYPES.find((x) => x.value === type)?.suffix ?? ""
  const partCode = complete && previewNumber ? previewNumber + suffix : ""

  const engineerSuggestions = useMemo(
    () => Array.from(new Set(reservations.map((r) => r.engineer))).sort((a, b) => a.localeCompare(b)),
    [reservations]
  )

  const visible = useMemo(() => {
    const q = search.trim().toLocaleLowerCase()
    if (!q) return reservations
    return reservations.filter((r) =>
      [r.projectCode, r.partCode, r.name, r.engineer, r.note ?? "", formatDate(r.date)]
        .join(" ")
        .toLocaleLowerCase()
        .includes(q)
    )
  }, [reservations, search])

  async function reserve() {
    if (!complete) return
    setPending(true)
    setError(null)
    try {
      const created = await api.reservePartNumber({
        type,
        projectCode: normalizedProject,
        name: name.trim(),
        engineer: engineer.trim(),
        date,
        note: note.trim() || null,
        number: previewNumber,
      })
      setLastReserved(created)
      setType("")
      setProjectCode("")
      setName("")
      setEngineer("")
      setDate(today())
      setNote("")
      setPreviewNumber(null)
      await refetch()
    } catch (err) {
      setError(err instanceof Error ? err.message : t("partNumbers.reserveFailed"))
    } finally {
      setPending(false)
    }
  }

  async function confirmDelete() {
    if (!confirmingDelete) return
    setDeletePending(true)
    setDeleteError(null)
    try {
      await api.removePartNumber(confirmingDelete.id)
      setConfirmingDelete(null)
      if (lastReserved?.id === confirmingDelete.id) setLastReserved(null)
      await refetch()
    } catch (err) {
      setDeleteError(err instanceof Error ? err.message : t("partNumbers.deleteFailed"))
    } finally {
      setDeletePending(false)
    }
  }

  // Pole wyniku: bieżący podgląd, a po rezerwacji (gdy formularz już wyczyszczony) -- to, co
  // właśnie zapisano.
  const resultText = partCode
    ? t("partNumbers.result", { project: normalizedProject, code: partCode })
    : lastReserved
      ? t("partNumbers.result", { project: lastReserved.projectCode, code: lastReserved.partCode })
      : ""

  return (
    <div className="mx-auto max-w-5xl">
      <h2 className="mb-4 text-lg font-semibold tracking-tight">{t("nav.partNumbers")}</h2>

      <div className="rounded-xl bg-card p-4 ring-1 ring-foreground/10">
        <div className="mb-4 flex flex-wrap items-center gap-3">
          <Label className="whitespace-nowrap">{t("partNumbers.typeLabel")}</Label>
          <Select value={type || ""} onValueChange={(v) => setType((v as PartNumberType) ?? "")}>
            <SelectTrigger className="min-w-60" aria-label={t("partNumbers.typeLabel")}>
              <SelectValue>
                {(v: string) => {
                  const found = TYPES.find((x) => x.value === v)
                  return found ? t(found.labelKey) : t("partNumbers.typePlaceholder")
                }}
              </SelectValue>
            </SelectTrigger>
            <SelectContent>
              {TYPES.map((x) => (
                <SelectItem key={x.value} value={x.value}>
                  {t(x.labelKey)}
                </SelectItem>
              ))}
            </SelectContent>
          </Select>
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-[minmax(9rem,1fr)_minmax(8rem,0.9fr)_minmax(10rem,1.3fr)_minmax(9rem,1fr)_minmax(9rem,0.9fr)_minmax(10rem,1.4fr)]">
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-project">{t("partNumbers.projectCode")}</Label>
            <SuggestInput
              id="pn-project"
              value={projectCode}
              onChange={(v) => setProjectCode(v.toUpperCase())}
              suggestions={projectCodes}
              placeholder="BLB_1"
              newValueHint={projectInvalid ? undefined : t("partNumbers.projectCodeNew")}
              inputClassName={cn("uppercase", projectInvalid && "border-destructive")}
            />
            {projectInvalid && <p className="text-xs text-destructive">{t("partNumbers.projectCodeInvalid")}</p>}
          </div>

          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-code">{t("partNumbers.partCode")}</Label>
            <Input
              id="pn-code"
              value={partCode}
              readOnly
              tabIndex={-1}
              title={t("partNumbers.partCodeHint")}
              placeholder="—"
              className="cursor-not-allowed bg-sky-50 text-center font-semibold tracking-wider text-red-600 dark:bg-sky-950/40 dark:text-red-400"
            />
          </div>

          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-name">{t("partNumbers.name")}</Label>
            <Input id="pn-name" value={name} onChange={(e) => setName(e.target.value)} maxLength={200} />
          </div>

          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-engineer">{t("partNumbers.engineer")}</Label>
            <SuggestInput
              id="pn-engineer"
              value={engineer}
              onChange={setEngineer}
              suggestions={engineerSuggestions}
            />
          </div>

          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-date">{t("partNumbers.date")}</Label>
            <Input id="pn-date" type="date" value={date} onChange={(e) => setDate(e.target.value)} />
          </div>

          <div className="flex flex-col gap-1.5">
            <Label htmlFor="pn-note">{t("partNumbers.note")}</Label>
            <Input id="pn-note" value={note} onChange={(e) => setNote(e.target.value)} maxLength={500} />
          </div>
        </div>

        {!complete && <p className="mt-2 text-xs text-muted-foreground">{t("partNumbers.partCodeHint")}</p>}

        <div className="mt-5 flex flex-wrap items-center gap-3">
          <Button onClick={reserve} disabled={!complete || !previewNumber || pending}>
            {pending ? t("partNumbers.reserving") : t("partNumbers.reserve")}
          </Button>
          <ArrowRight className="size-5 text-primary" />
          <div
            className={cn(
              "flex h-8 min-w-72 items-center justify-center rounded-lg border px-3 text-sm",
              resultText ? "font-medium" : "text-muted-foreground"
            )}
            data-testid="part-number-result"
          >
            {resultText || "—"}
          </div>
        </div>

        {error && (
          <div className="mt-3">
            <FormError>{error}</FormError>
          </div>
        )}
        {!error && lastReserved && !partCode && (
          <p className="mt-3 text-sm text-emerald-600 dark:text-emerald-400">
            {t("partNumbers.reserved", { project: lastReserved.projectCode, code: lastReserved.partCode })}
          </p>
        )}
      </div>

      <div className="mt-6 rounded-xl bg-card p-4 ring-1 ring-foreground/10">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-3">
          <h3 className="text-sm font-semibold">{t("partNumbers.listTitle")}</h3>
          <Input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder={t("partNumbers.searchPlaceholder")}
            className="max-w-72"
          />
        </div>

        {reservations.length === 0 ? (
          <Hint>{t("partNumbers.empty")}</Hint>
        ) : (
          <div className="max-h-[28rem] overflow-y-auto">
            <Table>
              <TableHeader>
                <TableRow>
                  <TableHead>{t("partNumbers.projectCode")}</TableHead>
                  <TableHead>{t("partNumbers.number")}</TableHead>
                  <TableHead>{t("partNumbers.type")}</TableHead>
                  <TableHead>{t("partNumbers.name")}</TableHead>
                  <TableHead>{t("partNumbers.engineer")}</TableHead>
                  <TableHead>{t("partNumbers.date")}</TableHead>
                  <TableHead>{t("partNumbers.note")}</TableHead>
                  {isAdmin && <TableHead className="w-8" />}
                </TableRow>
              </TableHeader>
              <TableBody>
                {visible.map((r) => (
                  <TableRow key={r.id} className={cn(r.id === lastReserved?.id && "bg-primary/10")}>
                    <TableCell>{r.projectCode}</TableCell>
                    <TableCell className="font-mono font-medium">{r.partCode}</TableCell>
                    <TableCell>{t(TYPES.find((x) => x.value === r.type)?.labelKey ?? "partNumbers.type.manufacturing")}</TableCell>
                    <TableCell>{r.name}</TableCell>
                    <TableCell>{r.engineer}</TableCell>
                    <TableCell>{formatDate(r.date)}</TableCell>
                    <TableCell className="whitespace-normal">{r.note}</TableCell>
                    {isAdmin && (
                      <TableCell>
                        <Button
                          size="icon-xs"
                          variant="ghost"
                          aria-label={t("common.deleteNamed", { name: r.partCode })}
                          onClick={() => {
                            setDeleteError(null)
                            setConfirmingDelete(r)
                          }}
                        >
                          <Trash2 className="size-3.5" />
                        </Button>
                      </TableCell>
                    )}
                  </TableRow>
                ))}
              </TableBody>
            </Table>
          </div>
        )}
      </div>

      <ConfirmDialog
        open={confirmingDelete !== null}
        title={t("partNumbers.deleteTitle")}
        description={t("partNumbers.deleteConfirmDescription", { code: confirmingDelete?.partCode ?? "" })}
        confirmLabel={t("common.delete")}
        variant="destructive"
        pending={deletePending}
        error={deleteError}
        onConfirm={confirmDelete}
        onCancel={() => setConfirmingDelete(null)}
      />
    </div>
  )
}

export { PartNumbersView }
