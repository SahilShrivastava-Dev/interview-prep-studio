"use client";

import Link from "next/link";
import { useParams, useRouter } from "next/navigation";
import { useMemo, useState } from "react";
import {
  ArrowLeft,
  ArrowRight,
  ExternalLink,
  Eye,
  EyeOff,
  RotateCcw,
} from "lucide-react";
import { toast } from "sonner";
import { ALL_QUESTIONS, getQuestion } from "@/lib/questions";
import { recordAttempt, useQuestionProgress } from "@/lib/storage";
import { AnswerInput } from "@/components/AnswerInput";
import { GradeReport } from "@/components/GradeReport";
import { SolutionPanel } from "@/components/SolutionPanel";
import type { Grade } from "@/lib/types";
import { cn, difficultyClasses } from "@/lib/utils";

export default function PracticePage() {
  const params = useParams<{ id: string }>();
  const router = useRouter();
  const id = decodeURIComponent(params.id);
  const q = useMemo(() => getQuestion(id), [id]);

  const [answer, setAnswer] = useState("");
  const [grade, setGrade] = useState<Grade | null>(null);
  const [loading, setLoading] = useState(false);
  const [showSolution, setShowSolution] = useState(false);
  const [followUpContext, setFollowUpContext] = useState<string | undefined>();

  const progress = useQuestionProgress(id);

  const navIndex = useMemo(() => {
    return ALL_QUESTIONS.findIndex((x) => x.id === id);
  }, [id]);
  const prevId =
    navIndex > 0 ? ALL_QUESTIONS[navIndex - 1].id : null;
  const nextId =
    navIndex >= 0 && navIndex < ALL_QUESTIONS.length - 1
      ? ALL_QUESTIONS[navIndex + 1].id
      : null;

  if (!q) {
    return (
      <div className="mx-auto max-w-3xl px-4 py-12 text-center">
        <h1 className="text-xl font-semibold mb-2">Question not found</h1>
        <p className="text-sm text-(--muted-foreground) mb-4">
          The question id <code>{id}</code> does not exist.
        </p>
        <Link
          href="/browse"
          className="text-sm text-(--primary) hover:underline"
        >
          Back to browse
        </Link>
      </div>
    );
  }

  async function submit() {
    if (!q) return;
    setLoading(true);
    try {
      const res = await fetch("/api/grade", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          question_id: q.id,
          user_answer: answer,
          follow_up: followUpContext,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        toast.error(data.error || `Grader failed (${res.status})`);
        return;
      }
      const g = data.grade as Grade;
      setGrade(g);
      recordAttempt(q.id, {
        accuracy: g.accuracy,
        covered: g.covered_points.length,
        missed: g.missed_points.length,
        mistakes: g.mistakes.length,
      });
      toast.success(`Graded: ${g.accuracy}% accuracy`);
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Network error");
    } finally {
      setLoading(false);
    }
  }

  function tryAgain() {
    setGrade(null);
    setAnswer("");
    setFollowUpContext(undefined);
  }

  function answerFollowUp() {
    if (!grade) return;
    setFollowUpContext(grade.follow_up_question);
    setGrade(null);
    setAnswer("");
    toast.message("Answer the follow-up", {
      description: grade.follow_up_question,
      duration: 6000,
    });
  }

  return (
    <div className="mx-auto max-w-4xl px-4 py-6 flex flex-col gap-5">
      <div className="flex items-center justify-between text-xs text-(--muted-foreground)">
        <Link
          href="/browse"
          className="inline-flex items-center gap-1 hover:text-(--foreground)"
        >
          <ArrowLeft className="w-3.5 h-3.5" />
          Browse
        </Link>
        <span>
          {q.source_label} - S{q.section_idx} - Q{q.q_idx}
          {progress.best != null && (
            <span className="ml-2">- Best {progress.best}%</span>
          )}
        </span>
      </div>

      <div className="rounded-xl border border-(--border) bg-(--card) p-5 flex flex-col gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {q.difficulty && (
            <span
              className={cn(
                "px-2 py-0.5 rounded-full text-[11px] font-medium border",
                difficultyClasses(q.difficulty),
              )}
            >
              {q.difficulty}
            </span>
          )}
          {q.pattern && (
            <span className="px-2 py-0.5 rounded-full text-[11px] bg-(--muted) text-(--muted-foreground)">
              Pattern: {q.pattern}
            </span>
          )}
          {q.importance && (
            <span className="px-2 py-0.5 rounded-full text-[11px] bg-(--muted) text-(--muted-foreground)">
              Importance: {q.importance}
            </span>
          )}
          {q.frequency && (
            <span className="px-2 py-0.5 rounded-full text-[11px] bg-(--muted) text-(--muted-foreground)">
              Frequency: {q.frequency}
            </span>
          )}
          {q.leetcode && (
            <a
              href={q.leetcode}
              target="_blank"
              rel="noopener noreferrer"
              className="ml-auto inline-flex items-center gap-1 text-xs text-(--primary) hover:underline"
            >
              LeetCode <ExternalLink className="w-3 h-3" />
            </a>
          )}
        </div>
        <h1 className="text-lg sm:text-xl font-semibold leading-snug">
          {q.question}
        </h1>
        {followUpContext && (
          <div className="rounded-lg border border-amber-500/30 bg-amber-500/10 p-3 text-sm">
            <strong className="block text-amber-700 dark:text-amber-300 text-xs uppercase tracking-wider mb-1">
              Follow-up
            </strong>
            {followUpContext}
          </div>
        )}
      </div>

      {!grade && (
        <AnswerInput
          value={answer}
          onChange={setAnswer}
          onSubmit={submit}
          loading={loading}
        />
      )}

      {grade && (
        <>
          <GradeReport grade={grade} onAskFollowUp={answerFollowUp} />
          <div className="flex flex-wrap gap-2">
            <button
              onClick={tryAgain}
              className="inline-flex items-center gap-1.5 px-3 h-9 rounded-lg border border-(--border) text-sm hover:bg-(--accent)"
            >
              <RotateCcw className="w-4 h-4" />
              Try again
            </button>
            <button
              onClick={() => setShowSolution((s) => !s)}
              className="inline-flex items-center gap-1.5 px-3 h-9 rounded-lg border border-(--border) text-sm hover:bg-(--accent)"
            >
              {showSolution ? (
                <>
                  <EyeOff className="w-4 h-4" /> Hide solution
                </>
              ) : (
                <>
                  <Eye className="w-4 h-4" /> Show reference solution
                </>
              )}
            </button>
            {nextId && (
              <button
                onClick={() => router.push(`/practice/${nextId}`)}
                className="ml-auto inline-flex items-center gap-1.5 px-3 h-9 rounded-lg bg-(--primary) text-(--primary-foreground) text-sm hover:opacity-90"
              >
                Next question
                <ArrowRight className="w-4 h-4" />
              </button>
            )}
          </div>
        </>
      )}

      <SolutionPanel q={q} defaultOpen={showSolution} />

      <div className="flex justify-between text-xs text-(--muted-foreground) pt-2">
        {prevId ? (
          <Link
            href={`/practice/${prevId}`}
            className="inline-flex items-center gap-1 hover:text-(--foreground)"
          >
            <ArrowLeft className="w-3.5 h-3.5" />
            Previous
          </Link>
        ) : (
          <span />
        )}
        {nextId ? (
          <Link
            href={`/practice/${nextId}`}
            className="inline-flex items-center gap-1 hover:text-(--foreground)"
          >
            Next
            <ArrowRight className="w-3.5 h-3.5" />
          </Link>
        ) : (
          <span />
        )}
      </div>
    </div>
  );
}
