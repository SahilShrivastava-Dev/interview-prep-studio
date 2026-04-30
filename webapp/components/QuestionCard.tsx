"use client";

import Link from "next/link";
import { ArrowRight, CheckCircle2, ExternalLink } from "lucide-react";
import type { Question } from "@/lib/types";
import { useQuestionProgress } from "@/lib/storage";
import { cn, difficultyClasses, accuracyColor } from "@/lib/utils";

export function QuestionCard({ q }: { q: Question }) {
  const { best } = useQuestionProgress(q.id);

  return (
    <Link
      href={`/practice/${q.id}`}
      className="group rounded-xl border border-(--border) bg-(--card) p-4 hover:border-(--primary)/50 hover:shadow-sm transition flex flex-col gap-3"
    >
      <div className="flex items-center justify-between gap-2">
        <span className="text-[10px] uppercase tracking-wider font-medium text-(--muted-foreground)">
          {q.source_label} - S{q.section_idx} - Q{q.q_idx}
        </span>
        <div className="flex items-center gap-1.5">
          {q.difficulty && (
            <span
              className={cn(
                "px-2 py-0.5 rounded-full text-[10px] font-medium border",
                difficultyClasses(q.difficulty),
              )}
            >
              {q.difficulty}
            </span>
          )}
          {best !== null && (
            <span
              className={cn(
                "inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-[10px] font-semibold tabular-nums",
                accuracyColor(best),
              )}
              title={`Best score: ${best}%`}
            >
              <CheckCircle2 className="w-3 h-3" />
              {best}%
            </span>
          )}
        </div>
      </div>

      <h3 className="text-sm font-medium leading-snug line-clamp-3 text-(--foreground)">
        {q.question}
      </h3>

      <div className="mt-auto flex items-center justify-between">
        <div className="flex flex-wrap gap-1.5">
          {q.tags.slice(0, 3).map((t) => (
            <span
              key={t}
              className="text-[10px] px-1.5 py-0.5 rounded bg-(--muted) text-(--muted-foreground)"
            >
              {t}
            </span>
          ))}
        </div>
        <div className="flex items-center gap-2 text-(--muted-foreground) text-xs">
          {q.leetcode && (
            <ExternalLink
              className="w-3.5 h-3.5"
              aria-label="Has LeetCode link"
            />
          )}
          <ArrowRight className="w-4 h-4 opacity-0 group-hover:opacity-100 transition" />
        </div>
      </div>
    </Link>
  );
}
