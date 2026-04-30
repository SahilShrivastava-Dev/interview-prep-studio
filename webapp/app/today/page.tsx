"use client";

import Link from "next/link";
import { useMemo } from "react";
import { ArrowRight, Clock, Target } from "lucide-react";
import {
  STUDY_PLAN,
  questionsForDay,
} from "@/lib/questions";
import { useProgress } from "@/lib/storage";
import { cn, difficultyClasses } from "@/lib/utils";
import type { StudyDay } from "@/lib/types";

export default function TodayPage() {
  return (
    <div className="mx-auto max-w-5xl px-4 py-6 flex flex-col gap-5">
      <div>
        <h1 className="text-2xl font-semibold tracking-tight">
          7-Day Bulletproof Plan
        </h1>
        <p className="text-sm text-(--muted-foreground) mt-1 max-w-2xl">
          Each day curates a focused question set drawn from the Google /
          Microsoft DS-AI track. Click any day to expand it and start
          practising.
        </p>
      </div>

      {STUDY_PLAN.length === 0 ? (
        <div className="rounded-xl border border-(--border) p-6 text-sm text-(--muted-foreground)">
          No study plan loaded.
        </div>
      ) : (
        <div className="grid gap-4">
          {STUDY_PLAN.map((day) => (
            <DayCard key={day.day} day={day} />
          ))}
        </div>
      )}
    </div>
  );
}

function DayCard({ day }: { day: StudyDay }) {
  const progress = useProgress();
  const questions = useMemo(() => questionsForDay(day), [day]);

  const completed = questions.filter((q) => (progress.best[q.id] ?? 0) >= 60).length;
  const pct =
    questions.length === 0 ? 0 : Math.round((completed / questions.length) * 100);

  return (
    <details className="group rounded-xl border border-(--border) bg-(--card) overflow-hidden">
      <summary className="cursor-pointer list-none p-4 flex items-center gap-4">
        <div className="flex flex-col items-center justify-center w-14 h-14 rounded-lg bg-(--primary)/10 text-(--primary) shrink-0">
          <span className="text-[10px] uppercase tracking-wider font-medium">
            {day.day.split(" ")[0]}
          </span>
          <span className="text-xl font-semibold leading-none">
            {day.day.split(" ")[1] ?? day.day}
          </span>
        </div>
        <div className="flex-1 min-w-0">
          <div className="flex items-center gap-2 flex-wrap">
            <h3 className="font-medium leading-snug">{day.theme}</h3>
            <span className="inline-flex items-center gap-1 text-[11px] text-(--muted-foreground)">
              <Target className="w-3 h-3" />
              {day.count}
            </span>
            <span className="inline-flex items-center gap-1 text-[11px] text-(--muted-foreground)">
              <Clock className="w-3 h-3" />
              {day.time}
            </span>
          </div>
          <div className="mt-2 flex items-center gap-2">
            <div className="flex-1 h-1.5 rounded-full bg-(--muted) overflow-hidden">
              <div
                className="h-full bg-(--primary) transition-all"
                style={{ width: `${pct}%` }}
              />
            </div>
            <span className="text-[11px] text-(--muted-foreground) tabular-nums w-14 text-right">
              {completed}/{questions.length}
            </span>
          </div>
        </div>
        <ArrowRight className="w-4 h-4 text-(--muted-foreground) group-open:rotate-90 transition" />
      </summary>

      <div className="border-t border-(--border) divide-y divide-(--border)">
        {questions.length === 0 ? (
          <p className="p-4 text-sm text-(--muted-foreground)">
            (No questions matched the references for this day.)
          </p>
        ) : (
          questions.map((q) => {
            const score = progress.best[q.id] ?? null;
            return (
              <Link
                key={q.id}
                href={`/practice/${q.id}`}
                className="flex items-center gap-3 px-4 py-3 hover:bg-(--accent)/40 transition"
              >
                <span className="text-[10px] uppercase tracking-wider text-(--muted-foreground) w-12 shrink-0">
                  S{q.section_idx} Q{q.q_idx}
                </span>
                {q.difficulty && (
                  <span
                    className={cn(
                      "px-1.5 py-0.5 rounded text-[10px] font-medium border shrink-0",
                      difficultyClasses(q.difficulty),
                    )}
                  >
                    {q.difficulty}
                  </span>
                )}
                <span className="flex-1 text-sm line-clamp-1">
                  {q.question}
                </span>
                {score !== null ? (
                  <span className="text-xs font-semibold tabular-nums text-emerald-500 shrink-0">
                    {score}%
                  </span>
                ) : (
                  <span className="text-xs text-(--muted-foreground) shrink-0">
                    not started
                  </span>
                )}
                <ArrowRight className="w-3.5 h-3.5 text-(--muted-foreground) shrink-0" />
              </Link>
            );
          })
        )}
      </div>
    </details>
  );
}
