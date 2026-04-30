"use client";

import { useCallback, useEffect, useState } from "react";
import { z } from "zod";
import type { Attempt, Progress } from "./types";

const KEY = "interview-prep:progress:v1";

const AttemptSchema = z.object({
  ts: z.number(),
  accuracy: z.number(),
  covered: z.number(),
  missed: z.number(),
  mistakes: z.number(),
});

const ProgressSchema = z.object({
  attempts: z.record(z.string(), z.array(AttemptSchema)),
  best: z.record(z.string(), z.number()),
  streak: z.object({
    current: z.number(),
    longest: z.number(),
    last_date: z.string(),
  }),
  prefs: z.object({
    theme: z.enum(["light", "dark", "system"]),
    mode: z.enum(["study", "practice"]),
  }),
});

const DEFAULT_PROGRESS: Progress = {
  attempts: {},
  best: {},
  streak: { current: 0, longest: 0, last_date: "" },
  prefs: { theme: "system", mode: "practice" },
};

function readProgress(): Progress {
  if (typeof window === "undefined") return DEFAULT_PROGRESS;
  const raw = window.localStorage.getItem(KEY);
  if (!raw) return DEFAULT_PROGRESS;
  try {
    const parsed = ProgressSchema.safeParse(JSON.parse(raw));
    if (parsed.success) return parsed.data;
  } catch {
    /* fallthrough */
  }
  return DEFAULT_PROGRESS;
}

function writeProgress(p: Progress) {
  if (typeof window === "undefined") return;
  window.localStorage.setItem(KEY, JSON.stringify(p));
  // Notify other tabs / hooks in the same tab.
  window.dispatchEvent(new StorageEvent("storage", { key: KEY }));
}

function todayISO(): string {
  return new Date().toISOString().slice(0, 10);
}

function bumpStreak(p: Progress): Progress {
  const today = todayISO();
  if (p.streak.last_date === today) return p;
  const yesterday = (() => {
    const d = new Date();
    d.setDate(d.getDate() - 1);
    return d.toISOString().slice(0, 10);
  })();
  const next: Progress = { ...p, streak: { ...p.streak } };
  if (p.streak.last_date === yesterday) {
    next.streak.current = p.streak.current + 1;
  } else {
    next.streak.current = 1;
  }
  next.streak.longest = Math.max(p.streak.longest, next.streak.current);
  next.streak.last_date = today;
  return next;
}

export function recordAttempt(
  questionId: string,
  attempt: Omit<Attempt, "ts">,
): Progress {
  const current = readProgress();
  const full: Attempt = { ...attempt, ts: Date.now() };
  const arr = current.attempts[questionId] ?? [];
  arr.push(full);
  const best = Math.max(current.best[questionId] ?? 0, attempt.accuracy);
  const updated: Progress = {
    ...current,
    attempts: { ...current.attempts, [questionId]: arr },
    best: { ...current.best, [questionId]: best },
  };
  const withStreak = bumpStreak(updated);
  writeProgress(withStreak);
  return withStreak;
}

export function setMode(mode: Progress["prefs"]["mode"]) {
  const p = readProgress();
  writeProgress({ ...p, prefs: { ...p.prefs, mode } });
}

export function clearProgress() {
  writeProgress(DEFAULT_PROGRESS);
}

export function useProgress(): Progress {
  const [progress, setProgress] = useState<Progress>(DEFAULT_PROGRESS);

  const sync = useCallback(() => setProgress(readProgress()), []);

  useEffect(() => {
    sync();
    function onStorage(e: StorageEvent) {
      if (e.key === KEY || e.key === null) sync();
    }
    window.addEventListener("storage", onStorage);
    return () => window.removeEventListener("storage", onStorage);
  }, [sync]);

  return progress;
}

export function useQuestionProgress(id: string) {
  const progress = useProgress();
  const attempts = progress.attempts[id] ?? [];
  const best = progress.best[id] ?? null;
  return { attempts, best };
}
