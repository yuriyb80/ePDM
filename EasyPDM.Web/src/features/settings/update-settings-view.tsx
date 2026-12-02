import { useCallback, useEffect, useRef, useState } from "react"

import { api } from "@/api/client"
import type { UpdateStatus } from "@/api/types"
import { Button } from "@/components/ui/button"
import { FormError } from "@/components/ui/form-error"
import { Hint } from "@/components/ui/hint"
import { SectionLabel } from "@/components/ui/section-label"
import { ConfirmDialog } from "@/components/ui/confirm-dialog"
import { useLanguage } from "@/i18n/use-language"

// ePDM: Налаштування -> Оновлення. Сервер порівнює свою версію з останнім релізом на GitHub;
// кнопка «Оновити» робить резервну копію і просить Watchtower замінити контейнер api новим
// образом. Поки контейнер перезапускається, сторінка опитує /api/system/version і, щойно
// сервер повертається з іншою версією, перезавантажує себе (новий бандл інтерфейсу).
const POLL_MS = 5000
const GIVE_UP_MS = 15 * 60 * 1000

type Phase = "idle" | "starting" | "waiting" | "done" | "unchanged" | "timeout"

function UpdateSettingsView() {
  const { t, language } = useLanguage()
  const [status, setStatus] = useState<UpdateStatus | null>(null)
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [phase, setPhase] = useState<Phase>("idle")
  const [newVersion, setNewVersion] = useState<string | null>(null)
  const [backupFile, setBackupFile] = useState<string | null>(null)
  const [confirmOpen, setConfirmOpen] = useState(false)
  const pollRef = useRef<number | null>(null)

  const load = useCallback(async (refresh: boolean) => {
    setLoading(true)
    setError(null)
    try {
      setStatus(await api.getUpdateStatus(refresh))
    } catch (err) {
      setError(err instanceof Error ? err.message : t("updates.loadFailed"))
    } finally {
      setLoading(false)
    }
  }, [t])

  useEffect(() => {
    void load(false)
    return () => {
      if (pollRef.current !== null) window.clearInterval(pollRef.current)
    }
  }, [load])

  function startPolling(from: string) {
    const started = Date.now()
    setPhase("waiting")
    pollRef.current = window.setInterval(async () => {
      if (Date.now() - started > GIVE_UP_MS) {
        if (pollRef.current !== null) window.clearInterval(pollRef.current)
        setPhase("timeout")
        return
      }
      try {
        const { version } = await api.getServerVersion()
        if (version !== from) {
          if (pollRef.current !== null) window.clearInterval(pollRef.current)
          setNewVersion(version)
          setPhase("done")
          window.setTimeout(() => window.location.reload(), 3000)
          return
        }
        // Сервер ще старий: Watchtower міг уже закінчити без перезапуску (образ той самий).
        const s = await api.getUpdateStatus(false)
        if (s.applyState === "unchanged" || s.applyState === "failed") {
          if (pollRef.current !== null) window.clearInterval(pollRef.current)
          setStatus(s)
          setPhase(s.applyState === "unchanged" ? "unchanged" : "idle")
          if (s.applyState === "failed") setError(s.applyError ?? t("updates.failed"))
        }
      } catch {
        // Контейнер перезапускається — сервер тимчасово недоступний, чекаємо далі.
      }
    }, POLL_MS)
  }

  async function apply() {
    if (!status) return
    setConfirmOpen(false)
    setError(null)
    setPhase("starting")
    try {
      const result = await api.applyUpdate(true)
      setBackupFile(result.backupFile)
      startPolling(result.from)
    } catch (err) {
      setPhase("idle")
      setError(err instanceof Error ? err.message : t("updates.failed"))
    }
  }

  const busy = phase === "starting" || phase === "waiting"
  const published = status?.publishedAt ? new Date(status.publishedAt).toLocaleString(language) : null

  return (
    <div className="mx-auto max-w-2xl">
      <h2 className="mb-4 text-lg font-semibold tracking-tight">{t("updates.title")}</h2>

      <div className="flex flex-col gap-4 rounded-xl bg-card p-4 ring-1 ring-foreground/10">
        <div className="grid grid-cols-[auto_1fr] gap-x-4 gap-y-1 text-sm">
          <span className="text-muted-foreground">{t("updates.current")}</span>
          <span className="font-medium">{status?.current ?? "…"}</span>
          <span className="text-muted-foreground">{t("updates.latest")}</span>
          <span className="font-medium">
            {status?.latest ?? "—"}
            {published && <span className="ml-2 font-normal text-muted-foreground">({published})</span>}
          </span>
          <span className="text-muted-foreground">{t("updates.repository")}</span>
          <a
            className="text-primary hover:underline"
            href={`https://github.com/${status?.repository ?? ""}/releases`}
            target="_blank"
            rel="noreferrer"
          >
            github.com/{status?.repository ?? "…"}
          </a>
        </div>

        {status?.checkError && <Hint>{t("updates.checkError", { error: status.checkError })}</Hint>}
        {status && !status.checkError && status.latest && !status.updateAvailable && phase === "idle" && (
          <Hint>{status.current === "dev" ? t("updates.devBuild") : t("updates.upToDate")}</Hint>
        )}

        <div className="flex flex-wrap gap-2">
          <Button variant="outline" size="sm" disabled={loading || busy} onClick={() => void load(true)}>
            {loading ? t("updates.checking") : t("updates.checkNow")}
          </Button>
          {status?.updateAvailable && (
            <Button
              size="sm"
              disabled={!status.canApply || busy}
              onClick={() => setConfirmOpen(true)}
            >
              {t("updates.apply", { version: status.latest ?? "" })}
            </Button>
          )}
          {status?.releaseUrl && (
            <a
              className="inline-flex items-center px-2 text-sm text-primary hover:underline"
              href={status.releaseUrl}
              target="_blank"
              rel="noreferrer"
            >
              {t("updates.openRelease")}
            </a>
          )}
        </div>

        {status?.updateAvailable && !status.canApply && <Hint>{t("updates.notConfigured")}</Hint>}

        {phase === "starting" && <Hint>{t("updates.stateBackup")}</Hint>}
        {phase === "waiting" && (
          <Hint>
            {t("updates.stateWaiting")}
            {backupFile && <> {t("updates.backupSaved", { file: backupFile })}</>}
          </Hint>
        )}
        {phase === "done" && <Hint>{t("updates.stateDone", { version: newVersion ?? "" })}</Hint>}
        {phase === "unchanged" && <Hint>{t("updates.stateUnchanged")}</Hint>}
        {phase === "timeout" && <Hint>{t("updates.stateTimeout")}</Hint>}
        <FormError>{error}</FormError>

        {status?.updateAvailable && status.releaseNotes && (
          <div>
            <SectionLabel>{status.releaseName || t("updates.notes")}</SectionLabel>
            <pre className="max-h-80 overflow-auto rounded-md bg-muted p-3 font-sans text-[13px] whitespace-pre-wrap">
              {status.releaseNotes}
            </pre>
          </div>
        )}

        {status?.addinUrl && (
          <div>
            <SectionLabel>{t("updates.addinTitle")}</SectionLabel>
            <p className="text-sm text-muted-foreground">{t("updates.addinHint")}</p>
            <a className="text-sm text-primary hover:underline" href={status.addinUrl}>
              {t("updates.addinDownload", { version: status.latest ?? "" })}
            </a>
          </div>
        )}
      </div>

      <ConfirmDialog
        open={confirmOpen}
        onCancel={() => setConfirmOpen(false)}
        title={t("updates.confirmTitle", { version: status?.latest ?? "" })}
        description={t("updates.confirmDescription")}
        confirmLabel={t("updates.confirmButton")}
        onConfirm={() => void apply()}
      />
    </div>
  )
}

export { UpdateSettingsView }
