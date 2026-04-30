"use client";

import { Search, X } from "lucide-react";
import type { FilterState } from "@/lib/questions";
import {
  ALL_DIFFICULTIES,
  ALL_SECTIONS,
  ALL_TAGS,
  SOURCES,
} from "@/lib/questions";
import type { Source } from "@/lib/types";
import { cn } from "@/lib/utils";

const SOURCE_KEYS = Object.keys(SOURCES) as Source[];

export function Filters({
  state,
  onChange,
}: {
  state: FilterState;
  onChange: (next: FilterState) => void;
}) {
  function update<K extends keyof FilterState>(key: K, value: FilterState[K]) {
    onChange({ ...state, [key]: value });
  }
  function reset() {
    onChange({
      search: "",
      source: "all",
      sectionIdx: "all",
      difficulty: "all",
      tag: "all",
    });
  }

  const sectionsForSource =
    state.source === "all"
      ? ALL_SECTIONS
      : ALL_SECTIONS.filter((s) => s.source === state.source);

  return (
    <div className="rounded-xl border border-(--border) bg-(--card) p-3 flex flex-col gap-3 sm:flex-row sm:flex-wrap sm:items-center">
      <div className="flex items-center gap-2 flex-1 min-w-[200px]">
        <Search className="w-4 h-4 text-(--muted-foreground)" />
        <input
          value={state.search}
          onChange={(e) => update("search", e.target.value)}
          placeholder="Search questions, sections, tags..."
          className="flex-1 bg-transparent outline-none text-sm placeholder:text-(--muted-foreground)"
        />
      </div>

      <Select
        label="Source"
        value={state.source}
        onChange={(v) => {
          update("source", v as FilterState["source"]);
          update("sectionIdx", "all");
        }}
        options={[
          { value: "all", label: `All sources` },
          ...SOURCE_KEYS.map((s) => ({ value: s, label: SOURCES[s] })),
        ]}
      />

      <Select
        label="Section"
        value={state.sectionIdx === "all" ? "all" : String(state.sectionIdx)}
        onChange={(v) =>
          update("sectionIdx", v === "all" ? "all" : Number(v))
        }
        options={[
          { value: "all", label: "All sections" },
          ...sectionsForSource.map((s) => ({
            value: String(s.section_idx),
            label: `S${s.section_idx} - ${s.title.replace(/^Section \d+\s*[--:]?\s*/i, "")}`,
          })),
        ]}
      />

      <Select
        label="Difficulty"
        value={state.difficulty}
        onChange={(v) => update("difficulty", v)}
        options={[
          { value: "all", label: "Any difficulty" },
          ...ALL_DIFFICULTIES.map((d) => ({ value: d, label: d })),
        ]}
      />

      <Select
        label="Tag"
        value={state.tag}
        onChange={(v) => update("tag", v)}
        options={[
          { value: "all", label: "Any tag" },
          ...ALL_TAGS.map((t) => ({ value: t, label: t })),
        ]}
      />

      <button
        type="button"
        onClick={reset}
        className={cn(
          "h-9 px-3 inline-flex items-center gap-1.5 rounded-lg border border-(--border) text-sm",
          "hover:bg-(--accent) text-(--muted-foreground)",
        )}
      >
        <X className="w-3.5 h-3.5" />
        Reset
      </button>
    </div>
  );
}

function Select({
  label,
  value,
  onChange,
  options,
}: {
  label: string;
  value: string;
  onChange: (v: string) => void;
  options: Array<{ value: string; label: string }>;
}) {
  return (
    <label className="inline-flex items-center gap-2 text-sm">
      <span className="sr-only">{label}</span>
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="h-9 rounded-lg border border-(--border) bg-(--card) px-2 pr-8 text-sm outline-none focus:border-(--primary)"
      >
        {options.map((o) => (
          <option key={o.value} value={o.value}>
            {o.label}
          </option>
        ))}
      </select>
    </label>
  );
}
