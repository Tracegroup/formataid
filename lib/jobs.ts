import "server-only";
import type { ObjectId } from "mongodb";
import type { ChangeEntry, FormatSummary } from "@/lib/formatter/apply";
import { getDb } from "@/lib/mongodb";

export interface JobDoc {
  _id: ObjectId;
  /** Absent on format jobs. */
  kind?: "quarterly";
  userId: string;
  userEmail: string;
  userName: string;
  filename: string;
  /** Null for quarterly jobs, whose sources are in `inputs`. */
  inputKey: string | null;
  inputs?: { key: string; filename: string; discipline: string }[];
  outputKey: string | null;
  status: "done" | "failed";
  error: string | null;
  summary: FormatSummary | null;
  changes: ChangeEntry[];
  warnings: string[];
  classifiedBy: "claude" | "heuristic" | null;
  model: string | null;
  durationMs: number;
  createdAt: Date;
}

/** Shape sent to the browser — never includes S3 keys. */
export interface JobView {
  id: string;
  kind: "format" | "quarterly";
  filename: string;
  formattedFilename: string;
  status: JobDoc["status"];
  error: string | null;
  summary: FormatSummary | null;
  /** Omitted from history listings; load the job by id to get it. */
  changes?: ChangeEntry[];
  warnings: string[];
  classifiedBy: JobDoc["classifiedBy"];
  model: string | null;
  durationMs: number;
  createdAt: string;
  user: { email: string; name: string };
}

let indexed = false;
export async function jobsCollection() {
  const col = (await getDb()).collection<JobDoc>("jobs");
  if (!indexed) {
    indexed = true;
    col.createIndex({ userId: 1, createdAt: -1 }).catch(() => {});
    col.createIndex({ createdAt: -1 }).catch(() => {});
  }
  return col;
}

export function formattedFilename({ filename, kind }: Pick<JobDoc, "filename" | "kind">): string {
  return kind === "quarterly" ? filename : `${filename.replace(/\.docx$/i, "")} - Formatted.docx`;
}

export function toJobView(job: JobDoc | Omit<JobDoc, "changes">): JobView {
  return {
    id: job._id.toHexString(),
    kind: job.kind ?? "format",
    filename: job.filename,
    formattedFilename: formattedFilename(job),
    status: job.status,
    error: job.error,
    summary: job.summary,
    ...("changes" in job ? { changes: job.changes ?? [] } : {}),
    warnings: job.warnings,
    classifiedBy: job.classifiedBy,
    model: job.model,
    durationMs: job.durationMs,
    createdAt: job.createdAt.toISOString(),
    user: { email: job.userEmail, name: job.userName },
  };
}
