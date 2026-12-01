import { randomUUID } from "node:crypto";
import { NextResponse } from "next/server";
import { handle, readJson } from "@/lib/api";
import { HttpError, requireUser } from "@/lib/auth";
import { DOCX_TYPE, KEY_PREFIX, MAX_PDF_BYTES, MAX_UPLOAD_BYTES, PDF_TYPE, createUploadUrl } from "@/lib/s3";

/** Returns a presigned S3 PUT URL for one .docx or .pdf upload. Each feature decides which it accepts. */
export const POST = handle(async (req: Request) => {
  const user = await requireUser();
  const { filename, size } = await readJson<{ filename?: string; size?: number }>(req);
  if (!filename || !/\.(docx|pdf)$/i.test(filename)) throw new HttpError(400, "Please upload a Word document (.docx) or PDF.");
  const pdf = /\.pdf$/i.test(filename);
  const max = pdf ? MAX_PDF_BYTES : MAX_UPLOAD_BYTES;
  const contentType = pdf ? PDF_TYPE : DOCX_TYPE;
  if (typeof size !== "number" || size <= 0) throw new HttpError(400, "The file is empty.");
  if (size > max) throw new HttpError(400, `The file is larger than ${max / 1024 / 1024} MB.`);

  const key = `${KEY_PREFIX}/${user.id}/${randomUUID()}/original.${pdf ? "pdf" : "docx"}`;
  return NextResponse.json({ key, uploadUrl: await createUploadUrl(key, contentType), contentType });
});
