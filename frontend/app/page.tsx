"use client";
import React, { useEffect, useState } from "react";

type StudentRow = {
  roll_no: string;
  q1_co1: number | string | null;
  q2_co2: number | string | null;
  q3_co3: number | string | null;
  total_15: number | string | null;
  quiz_10: number | string | null;
  assignment_5: number | string | null;
  needs_review: boolean;
  review_reason: string;
};

type SemGradeRow = {
  roll_no: string;
  grade: string;
  needs_review: boolean;
  review_reason: string;
};

type CourseEndSurveyRow = {
  co: string;
  score: number | null;
};

const PO_PSO_KEYS = [
  "PO1", "PO2", "PO3", "PO4", "PO5", "PO6",
  "PO7", "PO8", "PO9", "PO10", "PO11", "PO12",
  "PSO1", "PSO2", "PSO3",
] as const;

type PoPsoKey = (typeof PO_PSO_KEYS)[number];

type CoPoMatrixRow = {
  co: string;
} & Record<PoPsoKey, number | null>;

const API_BASE = process.env.NEXT_PUBLIC_API_URL || "http://127.0.0.1:8000";

export default function OneShotAttainmentPage() {
  // 6 separate files uploaded once on one screen (Survey right before CO-PO Mapping)
  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [mid1Pdf, setMid1Pdf] = useState<File | null>(null);
  const [mid2Pdf, setMid2Pdf] = useState<File | null>(null);
  const [semPdf, setSemPdf] = useState<File | null>(null);
  const [surveyFile, setSurveyFile] = useState<File | null>(null);
  const [copoFile, setCopoFile] = useState<File | null>(null);

  useEffect(() => {
    fetch(`${API_BASE}/health`).catch(() => {});
  }, []);

  const [subject, setSubject] = useState<string>("");
  const [courseCode, setCourseCode] = useState<string>("");
  const [facultyName, setFacultyName] = useState<string>("");
  const [academicYear, setAcademicYear] = useState<string>("2025-26");

  const [extracted, setExtracted] = useState(false);
  const [loading, setLoading] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string>("");
  const [reviewTab, setReviewTab] = useState<"mid1" | "mid2" | "sem" | "survey" | "copo">("mid1");

  const [mid1Rows, setMid1Rows] = useState<StudentRow[]>([]);
  const [mid2Rows, setMid2Rows] = useState<StudentRow[]>([]);
  const [semRows, setSemRows] = useState<SemGradeRow[]>([]);
  const [surveyRows, setSurveyRows] = useState<CourseEndSurveyRow[]>(
    ["CO1", "CO2", "CO3", "CO4", "CO5", "CO6"].map((co) => ({ co, score: null }))
  );
  const [copoRows, setCopoRows] = useState<CoPoMatrixRow[]>(
    ["CO1", "CO2", "CO3", "CO4", "CO5", "CO6"].map((co) => ({
      co,
      PO1: null, PO2: null, PO3: null, PO4: null, PO5: null, PO6: null,
      PO7: null, PO8: null, PO9: null, PO10: null, PO11: null, PO12: null,
      PSO1: null, PSO2: null, PSO3: null,
    }))
  );

  const handleProcessAll = async () => {
    if (!templateFile) return alert("Please upload the Master Attainment Excel Template (.xlsx).");
    if (!mid1Pdf && !mid2Pdf && !semPdf && !surveyFile && !copoFile) {
      return alert("Please upload at least one source file.");
    }

    setLoading(true);
    setStatusMsg("Reading all uploaded files & matching roll numbers...");
    try {
      const formData = new FormData();
      if (mid1Pdf) formData.append("mid1_pdf", mid1Pdf);
      if (mid2Pdf) formData.append("mid2_pdf", mid2Pdf);
      if (semPdf) formData.append("sem_pdf", semPdf);
      if (surveyFile) formData.append("survey_file", surveyFile);
      if (copoFile) formData.append("copo_file", copoFile);

      const res = await fetch(`${API_BASE}/api/extract-all`, {
        method: "POST",
        body: formData,
      });
      if (!res.ok) {
        const err = await res.json().catch(() => ({ detail: res.statusText }));
        throw new Error(err.detail || "Extraction failed");
      }

      const data = await res.json();
      if (!subject && data.subject) setSubject(data.subject);
      setMid1Rows(data.mid1_rows || []);
      setMid2Rows(data.mid2_rows || []);
      setSemRows(data.sem_rows || []);
      if (data.survey_rows?.length) setSurveyRows(data.survey_rows);
      if (data.copo_rows?.length) setCopoRows(data.copo_rows);

      if (data.mid1_rows?.length) setReviewTab("mid1");
      else if (data.mid2_rows?.length) setReviewTab("mid2");
      else if (data.sem_rows?.length) setReviewTab("sem");
      else if (data.survey_rows?.some((r: CourseEndSurveyRow) => r.score !== null)) setReviewTab("survey");
      else setReviewTab("copo");

      setExtracted(true);
      setStatusMsg("All files extracted! Review below, then download your complete Excel workbook.");
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Failed to process files.");
      setStatusMsg("");
    } finally {
      setLoading(false);
    }
  };

  const handleDownloadFinalExcel = async () => {
    if (!templateFile) return alert("Master Excel template is missing.");
    setLoading(true);
    setStatusMsg("Writing Mid-1, Mid-2, Sem-End Grades, Course End Survey, and CO-PO Matrix into Excel...");
    try {
      const formData = new FormData();
      formData.append("template_file", templateFile);
      formData.append(
        "payload_json",
        JSON.stringify({
          subject: subject || "Course",
          faculty_name: facultyName,
          course_code: courseCode,
          academic_year: academicYear,
          mid1_rows: mid1Rows,
          mid2_rows: mid2Rows,
          sem_rows: semRows,
          survey_rows: surveyRows,
          copo_rows: copoRows,
        })
      );

      const res = await fetch(`${API_BASE}/api/generate-all-excel`, {
        method: "POST",
        body: formData,
      });
      if (!res.ok) {
        const err = await res.json().catch(() => ({ detail: res.statusText }));
        throw new Error(err.detail || "Excel generation failed");
      }

      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `PSCMR_${(subject || "Course").replace(/[^A-Za-z0-9_-]+/g, "_")}_Complete_Attainment.xlsx`;
      a.click();
      setStatusMsg("Done! Complete Attainment Excel downloaded.");
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Failed to generate Excel.");
    } finally {
      setLoading(false);
    }
  };

  const updateMidRow = (which: "mid1" | "mid2", idx: number, field: keyof StudentRow, val: string) => {
    const parsed = val === "" ? null : val.toUpperCase() === "AB" ? "AB" : isNaN(Number(val)) ? val : Number(val);
    const updater = (prev: StudentRow[]) => {
      const copy = [...prev];
      copy[idx] = { ...copy[idx], [field]: parsed, needs_review: false, review_reason: "" };
      return copy;
    };
    if (which === "mid1") setMid1Rows(updater);
    else setMid2Rows(updater);
  };

  const totalFlagged =
    mid1Rows.filter((r) => r.needs_review).length +
    mid2Rows.filter((r) => r.needs_review).length +
    semRows.filter((r) => r.needs_review).length;

  return (
    <main className="min-h-screen bg-slate-950 text-slate-100 p-6 md:p-8">
      <div className="max-w-7xl mx-auto space-y-6">
        <header className="border-b border-slate-800 pb-4 flex flex-col md:flex-row md:items-center md:justify-between gap-2">
          <div>
            <h1 className="text-2xl font-bold text-white">PSCMR One-Shot CO-PO Attainment Generator</h1>
            <p className="text-sm text-slate-400">
              Upload all files once → Verify everything together → Download ONE complete Excel workbook
            </p>
          </div>
          {statusMsg && <span className="text-xs text-emerald-400 bg-emerald-950/50 border border-emerald-800 px-3 py-1.5 rounded-lg">{statusMsg}</span>}
        </header>

        <section className="bg-slate-900 border border-slate-800 rounded-2xl p-6 space-y-5">
          <div className="flex items-center justify-between">
            <h2 className="text-base font-semibold text-indigo-300">Step 1: Upload All Subject Files Once</h2>
            <span className="text-xs text-slate-400">Upload each separate document in its own slot below</span>
          </div>

          {/* 6 Separate Upload Cards (Course End Survey placed right BEFORE CO-PO Mapping) */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
            <div className={`p-4 rounded-xl border ${templateFile ? "border-emerald-600/60 bg-emerald-950/20" : "border-indigo-500/50 bg-slate-800/60"}`}>
              <label className="block text-xs font-semibold text-indigo-300 mb-1">1. Master Template (.xlsx) *</label>
              <p className="text-[11px] text-slate-400 mb-2">Blank PSCMR Attainment Sheet</p>
              <input type="file" accept=".xlsx" onChange={(e) => setTemplateFile(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>

            <div className={`p-4 rounded-xl border ${mid1Pdf ? "border-emerald-600/60 bg-emerald-950/20" : "border-slate-700 bg-slate-800/40"}`}>
              <label className="block text-xs font-semibold text-slate-200 mb-1">2. Mid-1 Award List (.pdf)</label>
              <p className="text-[11px] text-slate-400 mb-2">CO1, CO2, CO3 + Quiz + Assign</p>
              <input type="file" accept=".pdf" onChange={(e) => setMid1Pdf(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>

            <div className={`p-4 rounded-xl border ${mid2Pdf ? "border-emerald-600/60 bg-emerald-950/20" : "border-slate-700 bg-slate-800/40"}`}>
              <label className="block text-xs font-semibold text-slate-200 mb-1">3. Mid-2 Award List (.pdf)</label>
              <p className="text-[11px] text-slate-400 mb-2">CO4, CO5, CO6 + Quiz + Assign</p>
              <input type="file" accept=".pdf" onChange={(e) => setMid2Pdf(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>

            <div className={`p-4 rounded-xl border ${semPdf ? "border-emerald-600/60 bg-emerald-950/20" : "border-slate-700 bg-slate-800/40"}`}>
              <label className="block text-xs font-semibold text-slate-200 mb-1">4. Sem-End Grades (.pdf)</label>
              <p className="text-[11px] text-slate-400 mb-2">University Result Grades (A+..F)</p>
              <input type="file" accept=".pdf" onChange={(e) => setSemPdf(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>

            <div className={`p-4 rounded-xl border ${surveyFile ? "border-emerald-600/60 bg-emerald-950/20" : "border-slate-700 bg-slate-800/40"}`}>
              <label className="block text-xs font-semibold text-slate-200 mb-1">5. Course End Survey (.docx/.xlsx)</label>
              <p className="text-[11px] text-slate-400 mb-2">Reads Score column → CO Gap (Indirect)</p>
              <input type="file" accept=".docx,.xlsx" onChange={(e) => setSurveyFile(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>

            <div className={`p-4 rounded-xl border ${copoFile ? "border-emerald-600/60 bg-emerald-950/20" : "border-slate-700 bg-slate-800/40"}`}>
              <label className="block text-xs font-semibold text-slate-200 mb-1">6. CO-PO Mapping (.docx/.xlsx)</label>
              <p className="text-[11px] text-slate-400 mb-2">CO1–CO6 vs PO1–PO12 & PSOs</p>
              <input type="file" accept=".docx,.xlsx" onChange={(e) => setCopoFile(e.target.files?.[0] || null)} className="text-xs w-full" />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 pt-2 border-t border-slate-800">
            <input
              placeholder="Subject Name (e.g. ML)"
              value={subject}
              onChange={(e) => setSubject(e.target.value)}
              className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-2 text-xs"
            />
            <input
              placeholder="Course Code (e.g. R2032051)"
              value={courseCode}
              onChange={(e) => setCourseCode(e.target.value)}
              className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-2 text-xs"
            />
            <input
              placeholder="Faculty Name"
              value={facultyName}
              onChange={(e) => setFacultyName(e.target.value)}
              className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-2 text-xs"
            />
            <input
              placeholder="Academic Year (e.g. 2025-26)"
              value={academicYear}
              onChange={(e) => setAcademicYear(e.target.value)}
              className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-2 text-xs"
            />
            <button
              onClick={handleProcessAll}
              disabled={loading}
              className="bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white font-semibold py-2 px-4 rounded-lg text-sm"
            >
              {loading ? "Processing All Files..." : "Extract All Files at Once"}
            </button>
          </div>
        </section>

        {extracted && (
          <section className="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
            <div className="p-4 bg-slate-800/70 border-b border-slate-800 flex flex-wrap items-center justify-between gap-4">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => setReviewTab("mid1")}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium ${reviewTab === "mid1" ? "bg-indigo-600 text-white" : "bg-slate-800 text-slate-300"}`}
                >
                  Mid-1 ({mid1Rows.length})
                </button>
                <button
                  onClick={() => setReviewTab("mid2")}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium ${reviewTab === "mid2" ? "bg-indigo-600 text-white" : "bg-slate-800 text-slate-300"}`}
                >
                  Mid-2 ({mid2Rows.length})
                </button>
                <button
                  onClick={() => setReviewTab("sem")}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium ${reviewTab === "sem" ? "bg-indigo-600 text-white" : "bg-slate-800 text-slate-300"}`}
                >
                  Sem-End Grades ({semRows.length})
                </button>
                <button
                  onClick={() => setReviewTab("survey")}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium ${reviewTab === "survey" ? "bg-indigo-600 text-white" : "bg-slate-800 text-slate-300"}`}
                >
                  Course End Survey ({surveyRows.filter((r) => r.score !== null).length})
                </button>
                <button
                  onClick={() => setReviewTab("copo")}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium ${reviewTab === "copo" ? "bg-indigo-600 text-white" : "bg-slate-800 text-slate-300"}`}
                >
                  CO-PO Matrix (6×15)
                </button>

                {totalFlagged > 0 && (
                  <span className="ml-2 text-xs text-amber-400 font-medium">
                    ⚠ {totalFlagged} cell(s) flagged for quick check
                  </span>
                )}
              </div>

              <button
                onClick={handleDownloadFinalExcel}
                disabled={loading}
                className="bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-semibold py-2.5 px-5 rounded-xl text-sm shadow-lg"
              >
                Download Complete Attainment Excel (All Sheets)
              </button>
            </div>

            {(reviewTab === "mid1" || reviewTab === "mid2") && (
              <div className="overflow-x-auto max-h-[520px]">
                {(reviewTab === "mid1" ? mid1Rows : mid2Rows).length === 0 ? (
                  <p className="p-6 text-sm text-slate-400">No {reviewTab.toUpperCase()} PDF was uploaded in Step 1.</p>
                ) : (
                  <table className="w-full text-sm text-left">
                    <thead className="bg-slate-800 text-slate-300 sticky top-0">
                      <tr>
                        <th className="p-3">Roll No</th>
                        <th className="p-3">{reviewTab === "mid1" ? "CO1 (5M)" : "CO4 (5M)"}</th>
                        <th className="p-3">{reviewTab === "mid1" ? "CO2 (5M)" : "CO5 (5M)"}</th>
                        <th className="p-3">{reviewTab === "mid1" ? "CO3 (5M)" : "CO6 (5M)"}</th>
                        <th className="p-3">Quiz (10M)</th>
                        <th className="p-3">Assign (5M)</th>
                        <th className="p-3">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800">
                      {(reviewTab === "mid1" ? mid1Rows : mid2Rows).map((row, idx) => (
                        <tr key={row.roll_no} className={row.needs_review ? "bg-amber-950/30" : ""}>
                          <td className="p-2 font-mono">{row.roll_no}</td>
                          {(["q1_co1", "q2_co2", "q3_co3", "quiz_10", "assignment_5"] as const).map((field) => (
                            <td key={field} className="p-2">
                              <input
                                value={row[field] ?? ""}
                                onChange={(e) => updateMidRow(reviewTab, idx, field, e.target.value)}
                                className="w-16 bg-slate-800 border border-slate-700 rounded px-2 py-1 text-center"
                              />
                            </td>
                          ))}
                          <td className="p-2 text-xs text-amber-400">{row.review_reason || "OK"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}

            {reviewTab === "sem" && (
              <div className="overflow-x-auto max-h-[520px]">
                {semRows.length === 0 ? (
                  <p className="p-6 text-sm text-slate-400">No Sem-End Grades PDF was uploaded in Step 1.</p>
                ) : (
                  <table className="w-full text-sm text-left">
                    <thead className="bg-slate-800 text-slate-300 sticky top-0">
                      <tr>
                        <th className="p-3">Reg. No</th>
                        <th className="p-3">Grade</th>
                        <th className="p-3">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800">
                      {semRows.map((row, idx) => (
                        <tr key={row.roll_no} className={row.needs_review ? "bg-amber-950/30" : ""}>
                          <td className="p-2.5 font-mono">{row.roll_no}</td>
                          <td className="p-2.5">
                            <input
                              value={row.grade}
                              onChange={(e) => {
                                const copy = [...semRows];
                                copy[idx] = { ...copy[idx], grade: e.target.value.toUpperCase(), needs_review: false, review_reason: "" };
                                setSemRows(copy);
                              }}
                              className="w-20 bg-slate-800 border border-slate-700 rounded px-2 py-1 text-center font-semibold"
                            />
                          </td>
                          <td className="p-2.5 text-xs text-amber-400">{row.review_reason || "OK"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}

            {reviewTab === "survey" && (
              <div className="p-4 max-w-md">
                <p className="text-xs text-slate-400 mb-3">
                  Extracted from the <code className="text-indigo-300">Score</code> column in your Course End Survey document → writes to <code className="text-indigo-300">Course End Survey (indirect)</code> in <code className="text-indigo-300">CO Attainment Gap</code>.
                </p>
                <table className="w-full text-sm text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-800 text-slate-300">
                      <th className="p-2.5">CO</th>
                      <th className="p-2.5">Course End Survey Score</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {surveyRows.map((row, idx) => (
                      <tr key={row.co}>
                        <td className="p-2.5 font-bold text-indigo-300">{row.co}</td>
                        <td className="p-2">
                          <input
                            value={row.score ?? ""}
                            placeholder="-"
                            onChange={(e) => {
                              const raw = e.target.value.trim();
                              const num = raw === "" || raw === "-" ? null : Number(raw);
                              const copy = [...surveyRows];
                              copy[idx] = { ...copy[idx], score: num !== null && !isNaN(num) ? num : null };
                              setSurveyRows(copy);
                            }}
                            className="w-28 bg-slate-800 border border-slate-700 rounded px-2 py-1 text-center"
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {reviewTab === "copo" && (
              <div className="overflow-x-auto p-4">
                <table className="w-full text-xs text-center border-collapse">
                  <thead>
                    <tr className="bg-slate-800 text-slate-300">
                      <th className="p-2 text-left">CO</th>
                      {PO_PSO_KEYS.map((k) => (
                        <th key={k} className="p-2">{k}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {copoRows.map((row, rIdx) => (
                      <tr key={row.co}>
                        <td className="p-2 font-bold text-left text-indigo-300">{row.co}</td>
                        {PO_PSO_KEYS.map((k) => (
                          <td key={k} className="p-1">
                            <input
                              value={row[k] ?? ""}
                              placeholder="-"
                              onChange={(e) => {
                                const raw = e.target.value.trim();
                                const num = raw === "" || raw === "-" ? null : Number(raw);
                                const copy = [...copoRows];
                                copy[rIdx] = { ...copy[rIdx], [k]: num === 1 || num === 2 || num === 3 ? num : null };
                                setCopoRows(copy);
                              }}
                              className="w-10 bg-slate-800 border border-slate-700 rounded py-1 text-center"
                            />
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}
      </div>
    </main>
  );
}