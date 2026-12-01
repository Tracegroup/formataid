import Link from "next/link";
import { FileUp } from "lucide-react";
import PageHeader from "@/components/PageHeader";
import { DownloadButton } from "@/components/JobResult";
import { isAdmin, requirePageUser } from "@/lib/auth";
import { jobsCollection, toJobView } from "@/lib/jobs";

export const dynamic = "force-dynamic";

export default async function DashboardPage() {
  const user = await requirePageUser();
  const admin = isAdmin(user);
  const scope = admin ? {} : { userId: user.id };
  const jobs = await jobsCollection();

  const monthStart = new Date();
  monthStart.setDate(1);
  monthStart.setHours(0, 0, 0, 0);

  const [done, failed, thisMonth, rows] = await Promise.all([
    jobs.countDocuments({ ...scope, status: "done" }),
    jobs.countDocuments({ ...scope, status: "failed" }),
    jobs.countDocuments({ ...scope, status: "done", createdAt: { $gte: monthStart } }),
    jobs.find({ ...scope, status: "done" }, { projection: { changes: 0 } }).sort({ createdAt: -1 }).limit(100).toArray(),
  ]);
  const formatted = rows.map(toJobView);
  const successRate = done + failed ? Math.round((done / (done + failed)) * 100) : null;

  const stats = [
    { label: "Reports formatted", value: done },
    { label: "This month", value: thisMonth },
    { label: "Failed", value: failed },
    { label: "Success rate", value: successRate === null ? "—" : `${successRate}%` },
  ];

  return (
    <>
      <PageHeader
        title="Dashboard"
        description={admin ? "Formatting across all users." : "Your formatted reports."}
        actions={
          <Link href="/format" className="inline-flex items-center gap-1.5 rounded-lg bg-[#1B3566] px-3 py-2 text-xs font-medium text-white hover:bg-[#1B3566]/90">
            <FileUp className="size-3.5" /> Format a report
          </Link>
        }
      />

      <div className="max-w-5xl space-y-6">
        <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
          {stats.map((s) => (
            <div key={s.label} className="rounded-xl border bg-white p-4">
              <p className="text-xs font-medium text-slate-500">{s.label}</p>
              <p className="mt-1 text-2xl font-semibold text-slate-900 tabular-nums">{s.value}</p>
            </div>
          ))}
        </div>

        <section className="space-y-2">
          <h2 className="text-sm font-semibold text-slate-900">Formatted reports</h2>
          {formatted.length === 0 ? (
            <p className="rounded-xl border bg-white p-5 text-sm text-muted-foreground">No reports formatted yet.</p>
          ) : (
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full min-w-[600px] text-sm">
                <thead className="text-left text-xs font-semibold text-slate-600">
                  <tr className="border-b">
                    <th className="py-2 pl-4 pr-3">Report</th>
                    {admin && <th className="py-2 pr-3">By</th>}
                    <th className="py-2 pr-3">Date</th>
                    <th className="py-2 pr-3">Headings</th>
                    <th className="py-2 pr-3">Tables</th>
                    <th className="py-2 pr-3" />
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {formatted.map((job) => (
                    <tr key={job.id} className="hover:bg-slate-50">
                      <td className="max-w-[320px] truncate py-2.5 pl-4 pr-3 font-medium text-slate-900">{job.filename}</td>
                      {admin && <td className="py-2.5 pr-3 text-slate-600">{job.user.name}</td>}
                      <td className="whitespace-nowrap py-2.5 pr-3 text-slate-600">
                        {new Date(job.createdAt).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric" })}
                      </td>
                      <td className="py-2.5 pr-3 tabular-nums text-slate-600">{job.summary?.headings ?? "—"}</td>
                      <td className="py-2.5 pr-3 tabular-nums text-slate-600">{job.summary?.tablesRestyled ?? "—"}</td>
                      <td className="py-2 pr-3 text-right">
                        <DownloadButton job={job} size="xs" />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {done > formatted.length && (
                <p className="border-t px-4 py-2 text-xs text-muted-foreground">
                  Showing the latest {formatted.length}. <Link href="/history" className="underline">See full history</Link>
                </p>
              )}
            </div>
          )}
        </section>
      </div>
    </>
  );
}
