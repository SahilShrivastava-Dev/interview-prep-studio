"use client";

import { useState } from "react";
import { Check, ChevronDown, ChevronUp, Copy, ExternalLink } from "lucide-react";
import { Prism as SyntaxHighlighter } from "react-syntax-highlighter";
import { vscDarkPlus } from "react-syntax-highlighter/dist/esm/styles/prism";
import type { Question } from "@/lib/types";
import { cn } from "@/lib/utils";

function detectLanguage(code: string | null): string {
  if (!code) return "text";
  const lower = code.toLowerCase();
  if (
    lower.includes("select ") ||
    lower.includes("with ") ||
    lower.includes("group by") ||
    lower.includes("where ") && !lower.includes("def ")
  )
    return "sql";
  if (lower.includes("def ") || lower.includes("import ")) return "python";
  return "python";
}

export function SolutionPanel({
  q,
  defaultOpen = false,
}: {
  q: Question;
  defaultOpen?: boolean;
}) {
  const [open, setOpen] = useState(defaultOpen);
  const [copied, setCopied] = useState(false);

  async function copy() {
    if (!q.code) return;
    try {
      await navigator.clipboard.writeText(q.code);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      /* ignore */
    }
  }

  const language = detectLanguage(q.code);

  return (
    <div className="rounded-xl border border-(--border) bg-(--card)">
      <button
        type="button"
        onClick={() => setOpen((s) => !s)}
        className="w-full flex items-center justify-between gap-2 p-4 text-left hover:bg-(--accent)/40 transition rounded-xl"
      >
        <div className="flex flex-col gap-1">
          <span className="text-sm font-medium">Reference solution</span>
          <span className="text-xs text-(--muted-foreground)">
            {q.key_points.length} key points{q.code ? " - code provided" : ""}
            {q.leetcode ? " - LeetCode link" : ""}
          </span>
        </div>
        {open ? (
          <ChevronUp className="w-4 h-4 text-(--muted-foreground)" />
        ) : (
          <ChevronDown className="w-4 h-4 text-(--muted-foreground)" />
        )}
      </button>

      {open && (
        <div className="border-t border-(--border) p-4 flex flex-col gap-4">
          {q.why && (
            <div className="text-sm">
              <div className="text-xs uppercase tracking-wider text-(--muted-foreground) mb-1">
                Why interviewers ask this
              </div>
              <p className="leading-relaxed text-(--foreground)/90 italic">
                {q.why}
              </p>
            </div>
          )}

          <div>
            <div className="text-xs uppercase tracking-wider text-(--muted-foreground) mb-2">
              Key points
            </div>
            <ul className="space-y-1.5 text-sm">
              {q.key_points.map((kp, i) => (
                <li key={i} className="flex gap-2 leading-snug">
                  <span className="text-(--muted-foreground) tabular-nums shrink-0">
                    {i + 1}.
                  </span>
                  <span>{kp}</span>
                </li>
              ))}
            </ul>
          </div>

          {q.code && (
            <div>
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs uppercase tracking-wider text-(--muted-foreground)">
                  Solution code
                </span>
                <button
                  type="button"
                  onClick={copy}
                  className={cn(
                    "inline-flex items-center gap-1 text-xs px-2 h-7 rounded-md border border-(--border)",
                    "hover:bg-(--accent) text-(--muted-foreground)",
                  )}
                >
                  {copied ? (
                    <>
                      <Check className="w-3.5 h-3.5" />
                      Copied
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" />
                      Copy
                    </>
                  )}
                </button>
              </div>
              <div className="overflow-hidden rounded-lg border border-(--border)">
                <SyntaxHighlighter
                  language={language}
                  style={vscDarkPlus}
                  customStyle={{ margin: 0, padding: "12px 16px" }}
                  wrapLongLines
                >
                  {q.code}
                </SyntaxHighlighter>
              </div>
            </div>
          )}

          {q.leetcode && (
            <a
              href={q.leetcode}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 text-xs text-(--primary) hover:underline self-start"
            >
              Open in LeetCode
              <ExternalLink className="w-3 h-3" />
            </a>
          )}
        </div>
      )}
    </div>
  );
}
