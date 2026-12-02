import { randomUUID } from "node:crypto";
import { ObjectId } from "mongodb";
import { NextResponse } from "next/server";
import { handle, readJson } from "@/lib/api";
import { logAudit } from "@/lib/audit";
import { HttpError, requireUser } from "@/lib/auth";
import { FormatInputError } from "@/lib/formatter";
import { jobsCollection, toJobView, type JobDoc } from "@/lib/jobs";
import { llmErrorMessage } from "@/lib/llm";
import { buildQuarterly, type SourceFile } from "@/lib/quarterly/build";
import { claudeNarrator } from "@/lib/quarterly/narrative-ai";
import { claudePdfReader } from "@/lib/quarterly/pdf-ai";
import type { Discipline } from "@/lib/quarterly/parse";
import { DOCX_TYPE, KEY_PREFIX, MAX_PDF_BYTES, MAX_UPLOAD_BYTES, getObjectBuffer, getObjectSize, isOwnUpload, putObject } from "@/lib/s3";

export const maxDuration = 300;

const MAX_PER_DISCIPLINE = 4;
type Upload = { key?: string; filename?: string };

/** Combines uploaded monthly mechanical and/or electrical reports into one TMG quarterly report. */
export const POST = handle(async (req: Request) => {
  const user = await requireUser();
  const body = await readJson<{ quarter?: number; year?: number; name?: string; title?: string; propertyManager?: string; mechanical?: Upload[]; electrical?: Upload[] }>(req);
  const quarter = Number(body.quarter);
  const year = Number(body.year);
  if (![1, 2, 3, 4].includes(quarter) || !Number.isInteger(year) || year < 2000 || year > 2100) throw new HttpError(400, "Choose the quarter and year.");

  const preparedBy = { name: String(body.name ?? "").trim().slice(0, 100), title: String(body.title ?? "").trim().slice(0, 100) };
  if (!preparedBy.name) throw new HttpError(400, "Enter who the report is prepared by.");
  const propertyManager = String(body.propertyManager ?? "").trim().slice(0, 100);
  if (!propertyManager) throw new HttpError(400, "Enter the property manager's name for the distribution list.");

  const uploads = (["mechanical", "electrical"] as Discipline[]).flatMap((discipline) => {
    const list = body[discipline] ?? [];
    if (!Array.isArray(list)) throw new HttpError(400, "Invalid upload.");
    if (list.length > MAX_PER_DISCIPLINE) throw new HttpError(400, `Add at most ${MAX_PER_DISCIPLINE} ${discipline} reports.`);
    return list.map((u) => {
      const key = u?.key;
      if (!isOwnUpload(user.id, key, ["docx", "pdf"])) throw new HttpError(400, "Invalid upload.");
      return { key, discipline, filename: String(u.filename ?? "report.docx").slice(0, 200) };
    });
  });
  if (!uploads.length) throw new HttpError(400, "Add at least one report.");
  for (const u of uploads) {
    const size = await getObjectSize(u.key).catch(() => 0);
    if (!size) throw new HttpError(400, `“${u.filename}” could not be found. Please upload it again.`);
    if (size > (u.key.endsWith(".pdf") ? MAX_PDF_BYTES : MAX_UPLOAD_BYTES)) throw new HttpError(400, `“${u.filename}” is too large.`);
  }

  const _id = new ObjectId();
  const started = Date.now();
  const base = {
    _id,
    kind: "quarterly" as const,
    userId: user.id,
    userEmail: user.email,
    userName: user.name,
    inputKey: null,
    inputs: uploads,
    summary: null,
    changes: [],
    createdAt: new Date(),
  };
  const jobs = await jobsCollection();

  try {
    const files: SourceFile[] = await Promise.all(
      uploads.map(async (u) => ({ data: await getObjectBuffer(u.key), filename: u.filename, discipline: u.discipline }))
    );
    const who = { userId: user.id, email: user.email, jobId: _id.toHexString() };
    const result = await buildQuarterly(files, { quarter, year, preparedBy, propertyManager }, claudeNarrator(who), claudePdfReader(who));
    const outputKey = `${KEY_PREFIX}/${user.id}/${randomUUID()}/quarterly.docx`;
    await putObject(outputKey, result.buffer, DOCX_TYPE);
    const job: JobDoc = {
      ...base,
      filename: result.filename,
      outputKey,
      status: "done",
      error: null,
      warnings: result.warnings,
      classifiedBy: "claude",
      model: result.model,
      durationMs: Date.now() - started,
    };
    await jobs.insertOne(job);
    await logAudit(user.email, "quarterly_created", { jobId: _id.toHexString(), filename: result.filename, inputs: uploads.map((u) => u.filename) });
    return NextResponse.json({ job: toJobView(job) });
  } catch (err) {
    console.error("Quarterly report failed:", err);
    const message = err instanceof FormatInputError ? err.message : llmErrorMessage(err, "Something went wrong while creating the quarterly report.");
    await jobs.insertOne({
      ...base,
      filename: `TMG Quarterly Report - Q${quarter} ${year}.docx`,
      outputKey: null,
      status: "failed",
      error: message,
      warnings: [],
      classifiedBy: null,
      model: null,
      durationMs: Date.now() - started,
    });
    throw new HttpError(422, message);
  }
});
