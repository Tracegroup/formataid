import PageHeader from "@/components/PageHeader";
import QuarterlyReport from "@/components/QuarterlyReport";

export default function QuarterlyPage() {
  return (
    <>
      <PageHeader title="TMG Quarterly Report" description="Add the quarter's mechanical and/or electrical maintenance review reports and download the combined quarterly report." />
      <QuarterlyReport />
    </>
  );
}
