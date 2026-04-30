export type Source = "dsa_sql" | "interview_prep" | "google_ms_ds_ai";

export type Difficulty =
  | "Easy"
  | "Medium"
  | "Hard"
  | "Intermediate"
  | "Advanced";

export type Question = {
  id: string;
  source: Source;
  source_label: string;
  section_idx: number;
  q_idx: number;
  section_title: string;
  section_subtitle: string;
  question: string;
  difficulty: Difficulty | null;
  pattern: string | null;
  importance: string | null;
  frequency: string | null;
  why: string;
  key_points: string[];
  code: string | null;
  leetcode: string | null;
  tags: string[];
};

export type SectionInfo = {
  source: Source;
  source_label: string;
  section_idx: number;
  title: string;
  subtitle: string;
  count: number;
  tags: string[];
};

export type StudyDay = {
  day: string;
  theme: string;
  questions: string;
  count: string;
  time: string;
};

export type QuestionsPayload = {
  version: number;
  generated: string;
  totals: {
    questions: number;
    sections: number;
    by_source: Record<Source, number>;
  };
  sources: Record<Source, string>;
  sections: SectionInfo[];
  study_plan: StudyDay[];
  questions: Question[];
};

export type Grade = {
  accuracy: number;
  covered_points: string[];
  missed_points: string[];
  mistakes: string[];
  feedback: string;
  follow_up_question: string;
};

export type Attempt = {
  ts: number;
  accuracy: number;
  covered: number;
  missed: number;
  mistakes: number;
};

export type Progress = {
  attempts: Record<string, Attempt[]>;
  best: Record<string, number>;
  streak: { current: number; longest: number; last_date: string };
  prefs: { theme: "light" | "dark" | "system"; mode: "study" | "practice" };
};
