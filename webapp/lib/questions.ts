import data from "../public/data/questions.json";
import type {
  Question,
  QuestionsPayload,
  SectionInfo,
  Source,
  StudyDay,
} from "./types";

const payload = data as unknown as QuestionsPayload;

export const ALL_QUESTIONS: Question[] = payload.questions;
export const ALL_SECTIONS: SectionInfo[] = payload.sections;
export const STUDY_PLAN: StudyDay[] = payload.study_plan;
export const SOURCES = payload.sources;
export const TOTALS = payload.totals;

const byId = new Map<string, Question>();
for (const q of ALL_QUESTIONS) byId.set(q.id, q);

export function getQuestion(id: string): Question | undefined {
  return byId.get(id);
}

export function questionsBySource(source: Source): Question[] {
  return ALL_QUESTIONS.filter((q) => q.source === source);
}

export function questionsBySection(
  source: Source,
  sectionIdx: number,
): Question[] {
  return ALL_QUESTIONS.filter(
    (q) => q.source === source && q.section_idx === sectionIdx,
  );
}

export const ALL_TAGS: string[] = Array.from(
  new Set(ALL_QUESTIONS.flatMap((q) => q.tags)),
).sort();

export const ALL_DIFFICULTIES = [
  "Easy",
  "Medium",
  "Hard",
  "Intermediate",
  "Advanced",
] as const;

export type FilterState = {
  search: string;
  source: Source | "all";
  sectionIdx: number | "all";
  difficulty: string | "all";
  tag: string | "all";
};

export function filterQuestions(
  questions: Question[],
  state: FilterState,
): Question[] {
  const term = state.search.trim().toLowerCase();
  return questions.filter((q) => {
    if (state.source !== "all" && q.source !== state.source) return false;
    if (state.sectionIdx !== "all" && q.section_idx !== state.sectionIdx)
      return false;
    if (state.difficulty !== "all" && q.difficulty !== state.difficulty)
      return false;
    if (state.tag !== "all" && !q.tags.includes(state.tag)) return false;
    if (term) {
      const hay = (
        q.question +
        " " +
        q.section_title +
        " " +
        (q.pattern ?? "") +
        " " +
        q.tags.join(" ")
      ).toLowerCase();
      if (!hay.includes(term)) return false;
    }
    return true;
  });
}

export function parseQuestionRefs(refs: string): {
  source: Source | null;
  sectionIdx: number | null;
  ranges: Array<[number, number]>;
}[] {
  // Parses strings like:
  //   "S1: Q11-Q15, Q2, Q6  |  S3: Q11-Q15"
  // Returns one entry per S<idx>: block. The current 7-day plan only references
  // sections inside the google_ms_ds_ai source, so source is hard-coded there.
  const blocks = refs.split("|").map((b) => b.trim());
  const out = [];
  for (const block of blocks) {
    const m = block.match(/^S(\d+)\s*:\s*(.+)$/i);
    if (!m) continue;
    const sectionIdx = Number(m[1]);
    const tail = m[2];
    const ranges: Array<[number, number]> = [];
    for (const part of tail.split(",").map((p) => p.trim())) {
      const r = part.match(/^Q(\d+)\s*[-\u2013\u2014]\s*Q(\d+)$/i);
      if (r) {
        ranges.push([Number(r[1]), Number(r[2])]);
        continue;
      }
      const s = part.match(/^Q(\d+)$/i);
      if (s) {
        const n = Number(s[1]);
        ranges.push([n, n]);
      }
    }
    out.push({
      source: "google_ms_ds_ai" as Source,
      sectionIdx,
      ranges,
    });
  }
  return out;
}

export function questionsForDay(day: StudyDay): Question[] {
  const blocks = parseQuestionRefs(day.questions);
  const result: Question[] = [];
  const seen = new Set<string>();
  for (const block of blocks) {
    if (block.source == null || block.sectionIdx == null) continue;
    const inSection = questionsBySection(block.source, block.sectionIdx);
    for (const [lo, hi] of block.ranges) {
      for (const q of inSection) {
        if (q.q_idx >= lo && q.q_idx <= hi && !seen.has(q.id)) {
          result.push(q);
          seen.add(q.id);
        }
      }
    }
  }
  return result;
}
