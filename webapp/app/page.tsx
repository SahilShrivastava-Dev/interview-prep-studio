"use client";

import Link from "next/link";
import {
  ArrowRight,
  Award,
  BookOpen,
  Calendar,
  Flame,
  ListChecks,
  Sparkles,
  Trophy,
} from "lucide-react";
import { useMemo } from "react";
import { ALL_QUESTIONS, SOURCES, TOTALS, getQuestion } from "@/lib/questions";
import { useProgress } from "@/lib/storage";
import { StatTile } from "@/components/StatTile";
import { accuracyColor, formatRelative } from "@/lib/utils";

export default function Home() {
  const progress = useProgress();

  const stats = useMemo(() => {
    const attemptedIds = Object.keys(progress.best);
    const attempted = attemptedIds.length;
    const total = ALL_QUESTIONS.length;
    const avg =
      attempted === 0
        ? 0
        : Math.round(
            attemptedIds.reduce((s, id) => s + (progress.best[id] ?? 0), 0) /
              attempted,
          );
    return { attempted, total, avg };
  }, [progress]);

  const recent = useMemo(() => {
    const all: Array<{
      qid: string;
      ts: number;
      accuracy: number;
    }> = [];
    for (const [qid, attempts] of Object.entries(progress.attempts)) {
      for (const a of attempts) all.push({ qid, ts: a.ts, accuracy: a.accuracy });
    }
    all.sort((a, b) => b.ts - a.ts);
    return all.slice(0, 6);
  }, [progress]);

  return (
    <div className="mx-auto max-w-6xl px-4 py-8 flex flex-col gap-8">
      <section className="flex flex-col gap-3">
        <span className="text-xs uppercase tracking-wider text-(--muted-foreground) inline-flex items-center gap-1.5">
          <Sparkles className="w-3 h-3" />
          Sahil Shrivastava - Mid / Senior DS &amp; AI Engineer
        </span>
        <h1 className="text-3xl sm:text-4xl font-semibold tracking-tight">
          Be bulletproof for Google &amp; Microsoft.
        </h1>
        <p className="text-(--muted-foreground) max-w-2xl">
          {TOTALS.questions} curated questions across DSA, SQL, ML, Statistics,
          System Design and Cloud. Type your answer in the practice page; an AI
          interviewer scores it against the reference key points and asks you a
          drill-deeper follow-up.
        </p>
        <div className="flex flex-wrap gap-2 pt-1">
          <Link
            href="/today"
            className="inline-flex items-center gap-2 px-4 h-10 rounded-lg bg-(--primary) text-(--primary-foreground) text-sm font-medium hover:opacity-90 transition"
          >
            <Calendar className="w-4 h-4" />
            Continue today&apos;s plan
            <ArrowRight className="w-4 h-4" />
          </Link>
          <Link
            href="/browse"
            className="inline-flex items-center gap-2 px-4 h-10 rounded-lg border border-(--border) bg-(--card) text-sm hover:bg-(--accent) transition"
          >
            <BookOpen className="w-4 h-4" />
            Browse all {TOTALS.questions} questions
          </Link>
        </div>
      </section>

      <section className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        <StatTile
          label="Total Questions"
          value={stats.total}
          hint={`${TOTALS.by_source.dsa_sql} + ${TOTALS.by_source.interview_prep} + ${TOTALS.by_source.google_ms_ds_ai}`}
          icon={<ListChecks className="w-4 h-4" />}
        />
        <StatTile
          label="Attempted"
          value={stats.attempted}
          hint={`${stats.total - stats.attempted} remaining`}
          icon={<Award className="w-4 h-4" />}
        />
        <StatTile
          label="Avg accuracy"
          value={`${stats.avg}%`}
          hint="best score across attempts"
          icon={<Trophy className="w-4 h-4" />}
        />
        <StatTile
          label="Streak"
          value={progress.streak.current}
          hint={`longest ${progress.streak.longest} - last ${
            progress.streak.last_date || "—"
          }`}
          icon={<Flame className="w-4 h-4" />}
        />
      </section>

      <section className="grid lg:grid-cols-3 gap-4">
        <div className="lg:col-span-2 rounded-xl border border-(--border) bg-(--card) p-5 flex flex-col gap-3">
          <div className="flex items-center justify-between">
            <h2 className="text-base font-semibold">Tracks</h2>
            <Link
              href="/browse"
              className="text-xs text-(--muted-foreground) hover:underline"
            >
              See all
            </Link>
          </div>
          <div className="grid sm:grid-cols-3 gap-3">
            {(
              Object.entries(SOURCES) as Array<[keyof typeof SOURCES, string]>
            ).map(([key, label]) => {
              const count = TOTALS.by_source[key as keyof typeof TOTALS.by_source];
              return (
                <Link
                  key={key}
                  href={`/browse?source=${key}`}
                  className="rounded-lg border border-(--border) p-3 hover:border-(--primary)/50 hover:bg-(--accent)/40 transition flex flex-col gap-1.5"
                >
                  <span className="text-xs text-(--muted-foreground) uppercase tracking-wider">
                    {key.replace(/_/g, " ")}
                  </span>
                  <span className="text-sm font-medium">{label}</span>
                  <span className="text-xs text-(--muted-foreground)">
                    {count} questions
                  </span>
                </Link>
              );
            })}
          </div>
        </div>

        <div className="rounded-xl border border-(--border) bg-(--card) p-5 flex flex-col gap-3">
          <h2 className="text-base font-semibold">Recent attempts</h2>
          {recent.length === 0 ? (
            <p className="text-sm text-(--muted-foreground)">
              You haven&apos;t practised yet. Start with{" "}
              <Link href="/today" className="text-(--primary) hover:underline">
                today&apos;s plan
              </Link>
              .
            </p>
          ) : (
            <ul className="flex flex-col divide-y divide-(--border) -mx-2">
              {recent.map((r, i) => {
                const q = getQuestion(r.qid);
                return (
                  <li key={`${r.qid}-${i}`}>
                    <Link
                      href={`/practice/${r.qid}`}
                      className="flex items-center gap-3 px-2 py-2 hover:bg-(--accent)/40 transition"
                    >
                      <span
                        className={`text-xs font-semibold tabular-nums w-10 ${accuracyColor(r.accuracy)}`}
                      >
                        {r.accuracy}%
                      </span>
                      <span className="flex-1 text-sm line-clamp-1">
                        {q?.question ?? r.qid}
                      </span>
                      <span className="text-xs text-(--muted-foreground)">
                        {formatRelative(r.ts)}
                      </span>
                    </Link>
                  </li>
                );
              })}
            </ul>
          )}
        </div>
      </section>
    </div>
  );
}
