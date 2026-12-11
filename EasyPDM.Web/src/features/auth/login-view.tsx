import { useState } from "react"

import { api, ApiError } from "@/api/client"
import { Button } from "@/components/ui/button"
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card"
import { FormError } from "@/components/ui/form-error"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { useLanguage } from "@/i18n/use-language"

function LoginView({ onLoggedIn }: { onLoggedIn: () => void | Promise<void> }) {
  const { t } = useLanguage()
  const [username, setUsername] = useState("")
  const [password, setPassword] = useState("")
  const [error, setError] = useState("")
  const [submitting, setSubmitting] = useState(false)

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault()
    if (!username.trim() || !password) {
      setError(t("login.errorMissingFields"))
      return
    }

    setSubmitting(true)
    setError("")
    try {
      await api.login(username.trim(), password)
      await onLoggedIn()
    } catch (err) {
      setError(err instanceof ApiError ? err.message : t("login.errorGeneric"))
    } finally {
      setSubmitting(false)
    }
  }

  return (
    <div className="epdm-backdrop relative flex min-h-screen flex-col items-center justify-center gap-6 overflow-hidden px-4">
      <ShieldOutlines />
      <span className="epdm-logo relative h-12 w-[220px]" role="img" aria-label="Phantom Defense" />
      <Card className="relative w-full max-w-sm">
        <CardHeader>
          <CardTitle>{t("login.title")}</CardTitle>
          <CardDescription>{t("login.description")}</CardDescription>
        </CardHeader>
        <CardContent>
          <form className="flex flex-col gap-3" onSubmit={handleSubmit}>
            <div className="flex flex-col gap-1">
              <Label htmlFor="login-username">{t("login.username")}</Label>
              <Input
                id="login-username"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                autoFocus
              />
            </div>
            <div className="flex flex-col gap-1">
              <Label htmlFor="login-password">{t("login.password")}</Label>
              <Input
                id="login-password"
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
              />
            </div>
            <FormError>{error}</FormError>
            <Button type="submit" disabled={submitting} className="mt-1">
              {submitting ? t("login.submitting") : t("login.submit")}
            </Button>
          </form>
        </CardContent>
      </Card>
    </div>
  )
}

// v1.0.1: тонкі золоті контури щита на тлі, як у фірмовому шаблоні Phantom Defense.
function ShieldOutlines() {
  const shield = (inset: number) => {
    const l = 80 + inset
    const r = 1520 - inset
    const top = 40 + inset * 0.55
    const mid = 640 + inset * 0.2
    const bottom = 900 - inset * 0.6
    return `M ${l} ${top} Q 800 ${top - 60} ${r} ${top} C ${r - 40} ${mid - 200} ${r - 90} ${mid - 20} ${r - 220} ${mid + 40} L 800 ${bottom} L ${l + 220} ${mid + 40} C ${l + 90} ${mid - 20} ${l + 40} ${mid - 200} ${l} ${top} Z`
  }
  return (
    <svg
      className="pointer-events-none absolute inset-0 h-full w-full text-primary opacity-40"
      viewBox="0 0 1600 1000"
      preserveAspectRatio="xMidYMid slice"
      aria-hidden="true"
    >
      {[0, 180, 340].map((inset) => (
        <path key={inset} d={shield(inset)} fill="none" stroke="currentColor" strokeWidth="1.5" />
      ))}
    </svg>
  )
}

export { LoginView }
