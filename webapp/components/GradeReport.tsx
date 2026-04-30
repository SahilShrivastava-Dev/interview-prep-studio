"use client";

import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  CircleDot,
  XCircle,
} from "lucide-react";
import type { Grade } from "@/lib/types";
import { accuracyBgColor, accuracyColor, cn } from "@/lib/utils";

export function GradeReport({
  grade,
  onAskFollowUp,
}: {
  grade: Grade;
  onAskFollowUp?: () => void;
}) {
  return (
    <div className="rounded-xl border border-(--border) bg-(--card) p-5 flex flex-col gap-5">
      <div className="flex flex-col sm:flex-row sm:items-center gap-4">
        <div className="flex flex-col items-center justify-center min-w-[110px]">
          <span
            className={cn(
              "text-5xl font-semibold tabular-nums",
              accuracyColor(grade.accuracy),
            )}
          >
            {grade.accuracy}
          </span>
          <span className="text-xs text-(--muted-foreground) tracking-wider uppercase">
            Accuracy
          </span>
        </div>
        <div className="flex-1 flex flex-col gap-2">
          <div className="h-2.5 rounded-full bg-(--muted) overflow-hidden">
            <div
              className={cn("h-full transition-all", accuracyBgColor(grade.accuracy))}
              style={{ width: `${Math.max(2, grade.accuracy)}%` }}
            />
          </div>
          <p className="text-sm text-(--foreground) leading-relaxed">
            {grade.feedback}
          </p>
        </div>
      </div>

      <div className="grid sm:grid-cols-2 gap-4">
        <FeedbackList
          title="Covered well"
          items={grade.covered_points}
          icon={<CheckCircle2 className="w-4 h-4 text-emerald-500" />}
          tone="text-emerald-700 dark:text-emerald-300"
        />
        <FeedbackList
          title="Missed"
          items={grade.missed_points}
          icon={<CircleDot className="w-4 h-4 text-amber-500" />}
          tone="text-amber-700 dark:text-amber-300"
        />
      </div>

      {grade.mistakes.length > 0 && (
        <FeedbackList
          title="Factual mistakes"
          items={grade.mistakes}
          icon={<XCircle className="w-4 h-4 text-rose-500" />}
          tone="text-rose-700 dark:text-rose-300"
        />
      )}

      <div className="rounded-lg border border-(--border) bg-(--muted)/50 p-3.5 flex flex-col gap-2">
        <div className="flex items-center gap-1.5 text-xs uppercase tracking-wider text-(--muted-foreground)">
          <AlertTriangle className="w-3.5 h-3.5" />
          Interviewer follow-up
        </div>
        <p className="text-sm text-(--foreground) leading-relaxed">
          {grade.follow_up_question}
        </p>
        {onAskFollowUp && (
          <button
            type="button"
            onClick={onAskFollowUp}
            className="self-start mt-1 inline-flex items-center gap-1 text-xs text-(--primary) hover:underline"
          >
            Answer this follow-up <ArrowRight className="w-3 h-3" />
          </button>
        )}
      </div>
    </div>
  );
}

function FeedbackList({
  title,
  items,
  icon,
  tone,
}: {
  title: string;
  items: string[];
  icon: React.ReactNode;
  tone: string;
}) {
  if (items.length === 0) {
    return (
      <div className="rounded-lg border border-(--border) p-3">
        <div className="flex items-center gap-1.5 text-xs uppercase tracking-wider text-(--muted-foreground)">
          {icon}
          {title}
        </div>
        <p className="text-xs text-(--muted-foreground) mt-1">None.</p>
      </div>
    );
  }
  return (
    <div className="rounded-lg border border-(--border) p-3">
      <div className={cn("flex items-center gap-1.5 text-xs uppercase tracking-wider", tone)}>
        {icon}
        {title}
      </div>
      <ul className="mt-2 space-y-1.5 text-sm">
        {items.map((p, i) => (
          <li key={i} className="leading-snug">
            <span className="opacity-60 mr-1">-</span>
            {p}
          </li>
        ))}
      </ul>
    </div>
  );
}
