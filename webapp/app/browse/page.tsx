"use client";

import { Suspense, useMemo, useState, useEffect } from "react";
import { useSearchParams } from "next/navigation";
import { ALL_QUESTIONS, filterQuestions, type FilterState } from "@/lib/questions";
import { QuestionCard } from "@/components/QuestionCard";
import { Filters } from "@/components/Filters";
import type { Source } from "@/lib/types";

const DEFAULT_STATE: FilterState = {
  search: "",
  source: "all",
  sectionIdx: "all",
  difficulty: "all",
  tag: "all",
};

export default function BrowsePage() {
  return (
    <Suspense fallback={<div className="p-6 text-sm text-(--muted-foreground)">Loading...</div>}>
      <BrowseInner />
    </Suspense>
  );
}

function BrowseInner() {
  const params = useSearchParams();
  const initialSource = (params.get("source") as Source | null) ?? null;
  const [state, setState] = useState<FilterState>({
    ...DEFAULT_STATE,
    source: initialSource ?? "all",
  });

  useEffect(() => {
    const tag = params.get("tag");
    if (tag) setState((s) => ({ ...s, tag }));
  }, [params]);

  const filtered = useMemo(
    () => filterQuestions(ALL_QUESTIONS, state),
    [state],
  );

  return (
    <div className="mx-auto max-w-6xl px-4 py-6 flex flex-col gap-4">
      <div className="flex items-end justify-between flex-wrap gap-2">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Browse</h1>
          <p className="text-sm text-(--muted-foreground)">
            {filtered.length} of {ALL_QUESTIONS.length} questions
          </p>
        </div>
      </div>

      <div className="sticky top-14 z-20 -mx-4 px-4 py-2 bg-(--background)/90 backdrop-blur">
        <Filters state={state} onChange={setState} />
      </div>

      {filtered.length === 0 ? (
        <div className="rounded-xl border border-(--border) p-10 text-center text-sm text-(--muted-foreground)">
          No questions match your filters.
        </div>
      ) : (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
          {filtered.map((q) => (
            <QuestionCard key={q.id} q={q} />
          ))}
        </div>
      )}
    </div>
  );
}
