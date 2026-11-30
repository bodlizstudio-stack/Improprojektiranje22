"use client";

import { Eye, EyeOff, Loader2, Lock, ShieldCheck } from "lucide-react";
import { useRouter } from "next/navigation";
import { useEffect, useState } from "react";
import { BrandLogo } from "@/components/brand-logo";
import { ThemeToggle } from "@/components/theme-toggle";
import type { AuthMode } from "@/lib/runtime-mode";

export default function LoginPage() {
  const router = useRouter();
  const [authMode, setAuthMode] = useState<AuthMode | null>(null);
  const [accessCode, setAccessCode] = useState("");
  const [email, setEmail] = useState("admin@inpro22.si");
  const [password, setPassword] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    let active = true;
    fetch("/api/auth/mode", { cache: "no-store" })
      .then((res) => (res.ok ? res.json() : null))
      .then((data: { authMode?: AuthMode } | null) => {
        if (!active) return;
        setAuthMode(data?.authMode === "code" ? "code" : "password");
      })
      .catch(() => {
        if (!active) return;
        setAuthMode("password");
      });
    return () => {
      active = false;
    };
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!authMode) return;
    setError(null);
    setLoading(true);

    try {
      const payload =
        authMode === "code"
          ? { code: accessCode }
          : { email: email.trim(), password };

      const response = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });

      const data = (await response.json().catch(() => ({}))) as {
        error?: string;
        ok?: boolean;
      };

      if (!response.ok) {
        setError(
          data.error ||
            (authMode === "code"
              ? "Dostopna koda ni pravilna."
              : "Prijava ni uspela. Preverite podatke.")
        );
        setLoading(false);
        return;
      }

      router.push("/dashboard");
      router.refresh();
    } catch {
      setError("Povezava s strežnikom ni uspela. Poskusite znova.");
      setLoading(false);
    }
  };

  return (
    <div className="architectural-grid relative flex min-h-screen flex-col justify-center bg-white px-4 py-12 dark:bg-[#09090B]">
      <div className="absolute right-4 top-4 sm:right-6 sm:top-6">
        <ThemeToggle />
      </div>

      <div className="mx-auto w-full max-w-md">
        <div className="rounded-2xl border border-slate-200 bg-[#F8FAFC]/90 p-8 shadow-sm backdrop-blur dark:border-[#27272A] dark:bg-[#18181B]/95">
          <div className="mb-6 flex items-center justify-between">
            <BrandLogo subtitle="Dokumentni center" />
          </div>

          <div className="mb-6 flex items-center gap-2 rounded-lg border border-teal-200/80 bg-teal-50/70 px-3 py-2 text-xs font-medium text-[#0F766E] dark:border-teal-900/60 dark:bg-teal-950/40 dark:text-[#2DD4BF]">
            <ShieldCheck className="h-4 w-4 shrink-0" />
            <span>Zaščiten dostop · Šifrirana seja (HTTP-only)</span>
          </div>

          {authMode === null ? (
            <div className="flex items-center justify-center gap-2 py-8 text-xs font-medium text-slate-500 dark:text-zinc-400">
              <Loader2 className="h-4 w-4 animate-spin text-[#0F766E] dark:text-[#2DD4BF]" />
              <span>Nalaganje prijave...</span>
            </div>
          ) : authMode === "code" ? (
            <form onSubmit={handleSubmit} className="space-y-4">
              <div>
                <label
                  htmlFor="login-access-code"
                  className="block text-xs font-semibold uppercase tracking-wider text-slate-600 dark:text-zinc-400"
                >
                  Dostopna koda
                </label>
                <div className="relative mt-1.5">
                  <input
                    id="login-access-code"
                    type={showPassword ? "text" : "password"}
                    autoComplete="current-password"
                    autoFocus
                    required
                    value={accessCode}
                    onChange={(e) => setAccessCode(e.target.value)}
                    placeholder="Vnesite dostopno kodo"
                    className="w-full rounded-lg border border-slate-200 bg-white py-2.5 pl-3.5 pr-10 text-sm text-[#0F172A] placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none focus:ring-2 focus:ring-[#0F766E]/15 dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:placeholder:text-zinc-500 dark:focus:border-[#14B8A6] dark:focus:ring-[#14B8A6]/20"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={
                      showPassword
                        ? "Skrij dostopno kodo"
                        : "Prikaži dostopno kodo"
                    }
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 rounded p-1 text-slate-400 hover:text-slate-600 dark:text-zinc-500 dark:hover:text-zinc-300"
                  >
                    {showPassword ? (
                      <EyeOff className="h-4 w-4" />
                    ) : (
                      <Eye className="h-4 w-4" />
                    )}
                  </button>
                </div>
              </div>

              {error && (
                <div
                  role="alert"
                  className="rounded-lg border border-red-200 bg-red-50 px-3 py-2.5 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
                >
                  {error}
                </div>
              )}

              <button
                type="submit"
                disabled={loading}
                className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-[#0F766E] px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-60 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                <Lock className="h-4 w-4" />
                <span>{loading ? "Preverjanje kode..." : "Vstopi"}</span>
              </button>
            </form>
          ) : (
            <form onSubmit={handleSubmit} className="space-y-4">
              <div>
                <label
                  htmlFor="login-email"
                  className="block text-xs font-semibold uppercase tracking-wider text-slate-600 dark:text-zinc-400"
                >
                  E-poštni naslov
                </label>
                <input
                  id="login-email"
                  type="email"
                  autoComplete="email"
                  required
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder="ime@inprogroup.si"
                  className="mt-1.5 w-full rounded-lg border border-slate-200 bg-white px-3.5 py-2.5 text-sm text-[#0F172A] placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none focus:ring-2 focus:ring-[#0F766E]/15 dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:placeholder:text-zinc-500 dark:focus:border-[#14B8A6] dark:focus:ring-[#14B8A6]/20"
                />
              </div>

              <div>
                <label
                  htmlFor="login-password"
                  className="block text-xs font-semibold uppercase tracking-wider text-slate-600 dark:text-zinc-400"
                >
                  Geslo
                </label>
                <div className="relative mt-1.5">
                  <input
                    id="login-password"
                    type={showPassword ? "text" : "password"}
                    autoComplete="current-password"
                    required
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Vnesite geslo"
                    className="w-full rounded-lg border border-slate-200 bg-white py-2.5 pl-3.5 pr-10 text-sm text-[#0F172A] placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none focus:ring-2 focus:ring-[#0F766E]/15 dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:placeholder:text-zinc-500 dark:focus:border-[#14B8A6] dark:focus:ring-[#14B8A6]/20"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={showPassword ? "Skrij geslo" : "Prikaži geslo"}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 rounded p-1 text-slate-400 hover:text-slate-600 dark:text-zinc-500 dark:hover:text-zinc-300"
                  >
                    {showPassword ? (
                      <EyeOff className="h-4 w-4" />
                    ) : (
                      <Eye className="h-4 w-4" />
                    )}
                  </button>
                </div>
              </div>

              {error && (
                <div
                  role="alert"
                  className="rounded-lg border border-red-200 bg-red-50 px-3 py-2.5 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
                >
                  {error}
                </div>
              )}

              <button
                type="submit"
                disabled={loading}
                className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-[#0F766E] px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-60 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                <Lock className="h-4 w-4" />
                <span>
                  {loading ? "Preverjanje dostopa..." : "Prijava v sistem"}
                </span>
              </button>
            </form>
          )}

          <p className="mt-6 text-center text-[11px] text-slate-500 dark:text-zinc-500">
            INPRO GROUP d.o.o. · Interni portal za evidenco dokumentacije
          </p>
        </div>
      </div>
    </div>
  );
}
