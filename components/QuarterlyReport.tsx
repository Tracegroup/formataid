"use client";

import { useRef, useState } from "react";
import { FileUp, Loader2, RotateCcw, X, XCircle } from "lucide-react";
import { Elapsed, MAX_MB, uploadReport } from "@/components/FormatReport";
import JobResult from "@/components/JobResult";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Select } from "@/components/ui/select";
import { api, errorMessage } from "@/lib/client";
import type { JobView } from "@/lib/jobs";

const MAX_FILES = 4;
const MAX_PDF_MB = 20;

type Phase = { name: "idle" } | { name: "uploading"; done: number; total: number } | { name: "building"; startedAt: number } | { name: "done"; job: JobView };

function ReportPicker({ label, files, onChange, onError }: { label: string; files: File[]; onChange: (files: File[]) => void; onError: (message: string) => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);

  function add(list: FileList | null) {
    const next = [...files, ...(list ?? [])];
    const bad = next.find((f) => !/\.(docx|pdf)$/i.test(f.name) || f.size > (/\.pdf$/i.test(f.name) ? MAX_PDF_MB : MAX_MB) * 1024 * 1024);
    if (bad) return onError(`“${bad.name}” must be a Word document (.docx) up to ${MAX_MB} MB or a PDF up to ${MAX_PDF_MB} MB.`);
    if (next.length > MAX_FILES) return onError(`Add at most ${MAX_FILES} ${label.toLowerCase()} reports.`);
    onError("");
    onChange(next);
  }

  return (
    <section className="space-y-2">
      <button
        type="button"
        onClick={() => input.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragging(false);
          add(e.dataTransfer.files);
        }}
        className={`flex w-full flex-col items-center gap-2 rounded-xl border-2 border-dashed px-4 py-8 text-center transition-colors ${
          dragging ? "border-[#1B3566] bg-blue-50" : "border-slate-300 bg-white hover:border-[#1B3566]/60 hover:bg-slate-50"
        }`}
      >
        <FileUp className="size-6 text-[#1B3566]" />
        <span className="text-sm font-medium text-slate-900">{label} maintenance review reports</span>
        <span className="text-xs text-muted-foreground">Drop here or click · .docx or .pdf · up to {MAX_FILES} monthly reports</span>
      </button>
      <input
        ref={input}
        type="file"
        multiple
        accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        className="hidden"
        onChange={(e) => {
          add(e.target.files);
          // So the same file can be picked again after being removed.
          e.target.value = "";
        }}
      />
      <ul className="space-y-1">
        {files.map((f, i) => (
          <li key={i} className="flex items-center justify-between gap-2 rounded-lg border bg-white px-3 py-1.5 text-xs text-slate-700">
            <span className="truncate">{f.name}</span>
            <button type="button" aria-label={`Remove ${f.name}`} onClick={() => onChange(files.filter((_, j) => j !== i))} className="text-slate-400 hover:text-red-600">
              <X className="size-3.5" />
            </button>
          </li>
        ))}
      </ul>
    </section>
  );
}

export default function QuarterlyReport() {
  const [phase, setPhase] = useState<Phase>({ name: "idle" });
  const [error, setError] = useState("");
  const [mechanical, setMechanical] = useState<File[]>([]);
  const [electrical, setElectrical] = useState<File[]>([]);
  const [quarter, setQuarter] = useState("");
  const [name, setName] = useState("");
  const [title, setTitle] = useState("");
  const [manager, setManager] = useState("");
  const [year, setYear] = useState(() => String(new Date().getFullYear()));

  async function create() {
    setError("");
    try {
      const total = mechanical.length + electrical.length;
      let done = 0;
      setPhase({ name: "uploading", done, total });
      const upload = async (file: File) => {
        const key = await uploadReport(file);
        setPhase({ name: "uploading", done: ++done, total });
        return { key, filename: file.name };
      };
      const uploaded = { mechanical: await Promise.all(mechanical.map(upload)), electrical: await Promise.all(electrical.map(upload)) };
      setPhase({ name: "building", startedAt: Date.now() });
      const { job } = await api<{ job: JobView }>("/api/quarterly", { method: "POST", json: { quarter: Number(quarter), year: Number(year), name, title, propertyManager: manager, ...uploaded } });
      setPhase({ name: "done", job });
    } catch (err) {
      setError(errorMessage(err));
      setPhase({ name: "idle" });
    }
  }

  if (phase.name === "done") {
    return (
      <div className="max-w-3xl rounded-xl border bg-white p-5">
        <JobResult job={phase.job} />
        <div className="mt-5 border-t pt-4">
          <Button
            variant="outline"
            onClick={() => {
              setMechanical([]);
              setElectrical([]);
              setQuarter("");
              setPhase({ name: "idle" });
            }}
          >
            <RotateCcw /> Create another report
          </Button>
        </div>
      </div>
    );
  }

  if (phase.name !== "idle") {
    return (
      <div className="max-w-3xl rounded-xl border bg-white p-5">
        <p className="flex items-center gap-2 text-sm text-slate-700">
          <Loader2 className="size-4 animate-spin text-[#1B3566]" />
          {phase.name === "uploading" ? (
            `Uploading… ${phase.done} of ${phase.total}`
          ) : (
            <>
              Reading the reports and writing the quarterly report… <Elapsed since={phase.startedAt} />
            </>
          )}
        </p>
        <p className="mt-3 text-xs text-muted-foreground">This usually takes a minute or two, longer with PDFs. Keep this tab open.</p>
      </div>
    );
  }

  return (
    <div className="max-w-3xl space-y-5">
      {error && (
        <p role="alert" className="flex items-start gap-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2.5 text-sm text-red-800">
          <XCircle className="mt-0.5 size-4 shrink-0" /> {error}
        </p>
      )}
      <div className="grid gap-4 sm:grid-cols-2">
        <ReportPicker label="Mechanical" files={mechanical} onChange={setMechanical} onError={setError} />
        <ReportPicker label="Electrical" files={electrical} onChange={setElectrical} onError={setError} />
      </div>
      <div className="flex flex-wrap items-end gap-3">
        <div className="w-32 space-y-1.5">
          <Label htmlFor="quarter">Quarter</Label>
          <Select id="quarter" value={quarter} onChange={(e) => setQuarter(e.target.value)}>
            <option value="">Choose…</option>
            {[1, 2, 3, 4].map((n) => (
              <option key={n} value={n}>
                Q{n}
              </option>
            ))}
          </Select>
        </div>
        <div className="w-28 space-y-1.5">
          <Label htmlFor="year">Year</Label>
          <Input id="year" type="number" min={2000} max={2100} value={year} onChange={(e) => setYear(e.target.value)} />
        </div>
        <div className="w-48 space-y-1.5">
          <Label htmlFor="name">Prepared by</Label>
          <Input id="name" autoComplete="name" maxLength={100} value={name} onChange={(e) => setName(e.target.value)} />
        </div>
        <div className="w-48 space-y-1.5">
          <Label htmlFor="title">Title (optional)</Label>
          <Input id="title" autoComplete="organization-title" maxLength={100} value={title} onChange={(e) => setTitle(e.target.value)} />
        </div>
        <div className="w-48 space-y-1.5">
          <Label htmlFor="manager">Property manager</Label>
          <Input id="manager" maxLength={100} value={manager} onChange={(e) => setManager(e.target.value)} />
        </div>
        <Button
          className="bg-[#1B3566] hover:bg-[#1B3566]/90"
          disabled={!(mechanical.length + electrical.length) || !quarter || !year || !name.trim() || !manager.trim()} onClick={() => void create()}>
          Create quarterly report
        </Button>
      </div>
      <section className="rounded-xl border bg-white p-5 text-sm text-slate-700">
        <h2 className="mb-2 font-semibold text-slate-900">How it is put together</h2>
        <ul className="list-disc space-y-1 pl-5">
          <li>Key issues and the full issue tracker come from the latest mechanical and latest electrical report, word-for-word for Word documents.</li>
          <li>With only one type of report, the other is left out.</li>
          <li>PDF reports, including scans, are read by AI. Check their key issues and tracker against the PDF.</li>
          <li>Counts are calculated from those trackers.</li>
          <li>The timeline, system health and forward look are written by AI from all the reports. Review them before issuing.</li>
          <li>The cover and sign-off show the “Prepared by” name and title. Signatures are never added.</li>
          <li>The cover’s distribution names the property manager you enter.</li>
        </ul>
      </section>
    </div>
  );
}
