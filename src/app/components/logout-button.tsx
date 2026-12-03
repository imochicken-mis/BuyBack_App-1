"use client";

import { Check, LoaderCircle, LogOut } from "lucide-react";
import { useEffect, useState } from "react";
import { createPortal } from "react-dom";

type Stage = "idle" | "signing" | "done";

export default function LogoutButton() {
  const [stage, setStage] = useState<Stage>("idle");
  const isLoggingOut = stage !== "idle";

  useEffect(() => {
    if (!isLoggingOut) return;
    document.documentElement.classList.add("is-signing-out");
    return () => document.documentElement.classList.remove("is-signing-out");
  }, [isLoggingOut]);

  async function logout() {
    if (isLoggingOut) return;
    setStage("signing");
    try {
      const [response] = await Promise.all([
        fetch("/api/auth/logout", { method: "POST", cache: "no-store" }),
        new Promise((resolve) => setTimeout(resolve, 700)),
      ]);
      if (!response.ok) throw new Error("Sign out request failed.");
      setStage("done");
      await new Promise((resolve) => setTimeout(resolve, 900));
      window.location.replace("/login");
    } catch {
      setStage("idle");
    }
  }

  return <>
    <button className={`logout-button${isLoggingOut ? " logout-button-signing-out" : ""}`} type="button" onClick={logout} disabled={isLoggingOut} aria-busy={isLoggingOut}>
      {isLoggingOut ? <LoaderCircle className="icon logout-spinner" aria-hidden /> : <LogOut className="icon" aria-hidden />}
      <span className="logout-label">{isLoggingOut ? "Signing out…" : "Sign out"}</span>
    </button>
    {isLoggingOut && createPortal(
      <div className="so-overlay" role="status" aria-live="polite">
        <div className={`so-card${stage === "done" ? " so-card-done" : ""}`}>
          <div className="so-icon">
            <span className="so-ring" aria-hidden />
            {stage === "done" ? <Check className="so-check" aria-hidden /> : <LoaderCircle className="so-spinner" aria-hidden />}
          </div>
          <strong>{stage === "done" ? "You\u2019re signed out" : "Signing you out\u2026"}</strong>
          <span>{stage === "done" ? "See you soon!" : "Securing your session"}</span>
        </div>
      </div>,
      document.body,
    )}
  </>;
}
