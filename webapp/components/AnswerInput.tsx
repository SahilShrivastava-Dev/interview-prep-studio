"use client";

import { Loader2, Send } from "lucide-react";
import { useEffect, useRef } from "react";

export function AnswerInput({
  value,
  onChange,
  onSubmit,
  loading,
  placeholder = "Type your answer here as if you were in the interview. Use bullet points or prose. Cmd/Ctrl+Enter to submit.",
}: {
  value: string;
  onChange: (next: string) => void;
  onSubmit: () => void;
  loading: boolean;
  placeholder?: string;
}) {
  const wordCount = value.trim() ? value.trim().split(/\s+/).length : 0;
  const ref = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    function onKey(e: KeyboardEvent) {
      if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
        if (document.activeElement === ref.current) {
          e.preventDefault();
          onSubmit();
        }
      }
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onSubmit]);

  return (
    <div className="flex flex-col gap-2">
      <textarea
        ref={ref}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        rows={10}
        className="w-full rounded-xl border border-(--border) bg-(--card) p-3 text-sm font-mono leading-relaxed outline-none focus:border-(--primary) resize-y min-h-[200px]"
      />
      <div className="flex items-center justify-between text-xs text-(--muted-foreground)">
        <span>{wordCount} words</span>
        <button
          type="button"
          onClick={onSubmit}
          disabled={loading || value.trim().length < 10}
          className="inline-flex items-center gap-1.5 px-4 h-9 rounded-lg bg-(--primary) text-(--primary-foreground) text-sm font-medium hover:opacity-90 disabled:opacity-40 disabled:cursor-not-allowed transition"
        >
          {loading ? (
            <Loader2 className="w-4 h-4 animate-spin" />
          ) : (
            <Send className="w-4 h-4" />
          )}
          {loading ? "Grading..." : "Grade my answer"}
        </button>
      </div>
    </div>
  );
}
