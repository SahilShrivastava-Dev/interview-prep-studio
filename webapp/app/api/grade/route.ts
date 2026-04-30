import { NextResponse } from "next/server";
import Groq from "groq-sdk";
import { z } from "zod";
import { getQuestion } from "@/lib/questions";

export const runtime = "nodejs";

const RequestSchema = z.object({
  question_id: z.string().min(1),
  user_answer: z.string().min(1).max(20000),
  follow_up: z.string().optional(),
});

const GradeSchema = z.object({
  accuracy: z.number().min(0).max(100),
  covered_points: z.array(z.string()),
  missed_points: z.array(z.string()),
  mistakes: z.array(z.string()),
  feedback: z.string(),
  follow_up_question: z.string(),
});

const SYSTEM_PROMPT = `You are a senior interviewer at Google and Microsoft for Mid/Senior \
Data Scientist & AI Engineer roles. You grade an interview candidate's typed answer \
fairly but strictly. Reward partial credit. Identify factual mistakes carefully. \
Always reply with VALID JSON ONLY (no prose, no markdown fences) matching this schema:
{
  "accuracy": integer 0-100,
  "covered_points": [string],
  "missed_points":  [string],
  "mistakes":       [string],
  "feedback":       string (2-4 sentences, constructive, concrete),
  "follow_up_question": string (one sharp follow-up an interviewer would ask next)
}

Rules:
- Score by how many reference key points the answer covers, the depth, and correctness.
- Do not invent facts about the candidate; ground every comment in their text.
- "covered_points" / "missed_points" must each be drawn from the reference key points (rephrased is fine).
- "mistakes" lists only confirmed factual errors in the candidate's answer.
- "follow_up_question" must drill deeper into the same topic, not introduce a new one.`;

function buildUserPrompt(opts: {
  question: string;
  keyPoints: string[];
  code: string | null;
  userAnswer: string;
  followUp?: string;
}) {
  const lines: string[] = [];
  lines.push(`QUESTION:\n${opts.question}`);
  lines.push("");
  lines.push("REFERENCE KEY POINTS:");
  opts.keyPoints.forEach((kp, i) => lines.push(`  ${i + 1}. ${kp}`));
  if (opts.code) {
    lines.push("");
    lines.push("REFERENCE CODE / SOLUTION:");
    lines.push("```");
    lines.push(opts.code);
    lines.push("```");
  }
  if (opts.followUp) {
    lines.push("");
    lines.push(`PRIOR FOLLOW-UP FROM INTERVIEWER:\n${opts.followUp}`);
  }
  lines.push("");
  lines.push("CANDIDATE ANSWER:");
  lines.push(opts.userAnswer);
  return lines.join("\n");
}

export async function POST(req: Request) {
  const apiKey = process.env.GROQ_API_KEY;
  if (!apiKey) {
    return NextResponse.json(
      { error: "GROQ_API_KEY is not configured on the server." },
      { status: 500 },
    );
  }

  let body: unknown;
  try {
    body = await req.json();
  } catch {
    return NextResponse.json({ error: "Invalid JSON body." }, { status: 400 });
  }

  const parsed = RequestSchema.safeParse(body);
  if (!parsed.success) {
    return NextResponse.json(
      { error: "Bad request", details: parsed.error.flatten() },
      { status: 400 },
    );
  }

  const { question_id, user_answer, follow_up } = parsed.data;
  const question = getQuestion(question_id);
  if (!question) {
    return NextResponse.json(
      { error: `Unknown question id: ${question_id}` },
      { status: 404 },
    );
  }

  const groq = new Groq({ apiKey });
  const model = process.env.GROQ_MODEL || "llama-3.3-70b-versatile";

  const userPrompt = buildUserPrompt({
    question: question.question,
    keyPoints: question.key_points,
    code: question.code,
    userAnswer: user_answer,
    followUp: follow_up,
  });

  try {
    const completion = await groq.chat.completions.create({
      model,
      response_format: { type: "json_object" },
      temperature: 0.2,
      max_tokens: 1500,
      messages: [
        { role: "system", content: SYSTEM_PROMPT },
        { role: "user", content: userPrompt },
      ],
    });

    const content = completion.choices[0]?.message?.content ?? "{}";
    let parsedJson: unknown;
    try {
      parsedJson = JSON.parse(content);
    } catch {
      return NextResponse.json(
        { error: "LLM returned non-JSON output", raw: content },
        { status: 502 },
      );
    }

    const grade = GradeSchema.safeParse(parsedJson);
    if (!grade.success) {
      return NextResponse.json(
        {
          error: "LLM output failed schema validation",
          details: grade.error.flatten(),
          raw: parsedJson,
        },
        { status: 502 },
      );
    }

    return NextResponse.json({
      grade: grade.data,
      model,
      question_id,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : "Unknown error";
    return NextResponse.json(
      { error: `Groq request failed: ${message}` },
      { status: 502 },
    );
  }
}
