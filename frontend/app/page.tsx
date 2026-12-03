"use client";
import React, { useState } from "react";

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

export default function AttainmentBuilderPage() {
  const [activeTab, setActiveTab] = useState<"mid" | "sem" | "copo">("sem");
  const [excelFile, setExcelFile] = useState<File | null>(null);
  const [subject, setSubject] = useState<string>("Course");
  const [loading, setLoading] = useState(false);

  // Tab 1: Mid-1 / Mid-2 State
  const [midPdf, setMidPdf] = useState<File | null>(null);
  const [midNumber, setMidNumber] = useState<number>(1);
  const [midRows, setMidRows] = useState<StudentRow[]>([]);

  // Tab 2: Sem-End Evaluation (SEE) State
  const [semPdf, setSemPdf] = useState<File | null>(null);
  const [semRows, setSemRows] = useState<SemGradeRow[]>([]);

  // Tab 3: CO-PO Mapping Matrix State
  const [matrixFile, setMatrixFile] = useState<File | null>(null);
  const [copoRows, setCopoRows] = useState<CoPoMatrixRow[]>(
    ["CO1", "CO2", "CO3", "CO4", "CO5", "CO6"].map((co) => ({
      co,
      PO1: null, PO2: null, PO3: null, PO4: null, PO5: null, PO6: null,
      PO7: null, PO8: null, PO9: null, PO10: null, PO11: null, PO12: null,
      PSO1: null, PSO2: null, PSO3: null,
    }))
  );

  // Extract Mid PDF
  const handleExtractMid = async () => {
    if (!midPdf) return alert("Upload the Mid Award List PDF first.");
    setLoading(true);
    try {
      const formData = new FormData();
      formData.append("pdf_file", midPdf);
      formData.append("mid_number", String(midNumber));
      const res = await fetch(`${API_BASE}/api/extract-pdf`, { method: "POST", body: formData });
      if (!res.ok) throw new Error((await res.json().catch(() => ({}))).detail || res.statusText);
      const data = await res.json();
      setSubject(data.subject || subject);
      setMidRows(data.rows || []);
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Failed to extract Mid PDF.");
    } finally {
      setLoading(false);
    }
  };

  // Extract Sem-End PDF
  const handleExtractSem = async () => {
    if (!semPdf) return alert("Upload the Sem-End Result PDF first.");
    setLoading(true);
    try {
      const formData = new FormData();
      formData.append("pdf_file", semPdf);
      const res = await fetch(`${API_BASE}/api/extract-sem-pdf`, { method: "POST", body: formData });
      if (!res.ok) throw new Error((await res.json().catch(() => ({}))).detail || res.statusText);
      const data = await res.json();
      setSubject(data.subject || subject);
      setSemRows(data.rows || []);
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Failed to extract Sem-End PDF.");
    } finally {
      setLoading(false);
    }
  };

  // Extract CO-PO Mapping (.docx / .xlsx)
  const handleExtractMatrix = async () => {
    if (!matrixFile) return alert("Upload the CO-PO Mapping Word (.docx) or Excel (.xlsx) file first.");
    setLoading(true);
    try {
      const formData = new FormData();
      formData.append("matrix_file", matrixFile);
      const res = await fetch(`${API_BASE}/api/extract-copo-matrix`, { method: "POST", body: formData });
      if (!res.ok) throw new Error((await res.json().catch(() => ({}))).detail || res.statusText);
      const data = await res.json();
      setCopoRows(data.rows || []);
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Failed to parse CO-PO Mapping file.");
    } finally {
      setLoading(false);
    }
  };

  // Unified Export to R20_22KT_CSD.xlsx
  const handleExportExcel = async () => {
    if (!excelFile) return alert("Upload your college Attainment Excel template (.xlsx) at the top first.");
    setLoading(true);
    try {
      const formData = new FormData();
      formData.append("template_file", excelFile);
      if (midRows.length > 0) {
        formData.append("mid_payload_json", JSON.stringify({ mid_number: midNumber, subject, rows: midRows }));
      }
      if (semRows.length > 0) {
        formData.append("sem_payload_json", JSON.stringify({ subject, rows: semRows }));
      }
      if (copoRows.some((r) => PO_PSO_KEYS.some((k) => r[k] !== null))) {
        formData.append("copo_payload_json", JSON.stringify({ rows: copoRows }));
      }

      const res = await fetch(`${API_BASE}/api/generate-excel`, { method: "POST", body: formData });
      if (!res.ok) throw new Error((await res.json().catch(() => ({}))).detail || res.statusText);
      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `PSCMR_${subject}_Attainment_Populated.xlsx`;
      a.click();
    } catch (err: unknown) {
      alert(err instanceof Error ? err.message : "Excel export failed.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <main className="min-h-screen bg-slate-950 text-slate-100 p-8">
      <div className="max-w-7xl mx-auto space-y-6">
        {/* Top Header + Master Excel Template Upload */}
        <header className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-800 pb-5">
          <div>
            <h1 className="text-2xl font-bold text-white">PSCMR CO-PO Attainment Builder</h1>
            <p className="text-sm text-slate-400">
              Populate Mid Attainment, Sem-End Evaluation (Grades), and PO_Attainment Matrix into one Excel workbook
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-3 bg-slate-900 p-3 rounded-xl border border-slate-800">
            <div>
              <label className="block text-xs text-slate-400 mb-1">Master Excel Template (.xlsx)</label>
              <input
                type="file"
                accept=".xlsx"
                onChange={(e) => setExcelFile(e.target.files?.[0] || null)}
                className="text-xs text-slate-300"
              />
            </div>
            <button
              onClick={handleExportExcel}
              disabled={loading}
              className="bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-medium py-2.5 px-4 rounded-lg text-sm"
            >
              Download Updated Excel
            </button>
          </div>
        </header>

        {/* Navigation Tabs */}
        <div className="flex gap-2 border-b border-slate-800 pb-2">
          <button
            onClick={() => setActiveTab("sem")}
            className={`px-4 py-2 rounded-lg text-sm font-medium ${
              activeTab === "sem" ? "bg-indigo-600 text-white" : "bg-slate-900 text-slate-400 hover:text-white"
            }`}
          >
            1. Sem-End Evaluation (Grades PDF) {semRows.length > 0 && `(${semRows.length})`}
          </button>
          <button
            onClick={() => setActiveTab("copo")}
            className={`px-4 py-2 rounded-lg text-sm font-medium ${
              activeTab === "copo" ? "bg-indigo-600 text-white" : "bg-slate-900 text-slate-400 hover:text-white"
            }`}
          >
            2. CO-PO Mapping (Word / Excel)
          </button>
          <button
            onClick={() => setActiveTab("mid")}
            className={`px-4 py-2 rounded-lg text-sm font-medium ${
              activeTab === "mid" ? "bg-indigo-600 text-white" : "bg-slate-900 text-slate-400 hover:text-white"
            }`}
          >
            3. Mid-1 / Mid-2 Marks (PDF) {midRows.length > 0 && `(${midRows.length})`}
          </button>
        </div>

        {/* TAB 1: SEM-END EVALUATION */}
        {activeTab === "sem" && (
          <section className="space-y-4">
            <div className="flex flex-wrap items-end gap-4 bg-slate-900 p-5 rounded-xl border border-slate-800">
              <div>
                <label className="block text-xs text-slate-400 mb-1">Upload Sem-End Result PDF (Grades)</label>
                <input type="file" accept=".pdf" onChange={(e) => setSemPdf(e.target.files?.[0] || null)} className="text-sm" />
              </div>
              <button
                onClick={handleExtractSem}
                disabled={loading}
                className="bg-indigo-600 hover:bg-indigo-500 text-white font-medium py-2 px-5 rounded-lg text-sm"
              >
                {loading ? "Extracting Grades..." : "Extract Grades & Match Roll Nos"}
              </button>
            </div>

            {semRows.length > 0 && (
              <div className="bg-slate-900 rounded-xl border border-slate-800 overflow-hidden">
                <div className="p-4 border-b border-slate-800 text-sm font-medium">
                  Extracted {semRows.length} Student Grades → Writes to <code className="text-indigo-400">Sem-End Evaluation</code> (Col D)
                </div>
                <div className="overflow-x-auto max-h-[500px]">
                  <table className="w-full text-sm text-left">
                    <thead className="bg-slate-800 text-slate-300 sticky top-0">
                      <tr>
                        <th className="p-3">Reg. No</th>
                        <th className="p-3">Grade (Col D)</th>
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
                                const updated = [...semRows];
                                updated[idx] = {
                                  ...updated[idx],
                                  grade: e.target.value.toUpperCase(),
                                  needs_review: false,
                                  review_reason: "",
                                };
                                setSemRows(updated);
                              }}
                              className="w-20 bg-slate-800 border border-slate-700 rounded px-2 py-1 text-center font-semibold"
                            />
                          </td>
                          <td className="p-2.5 text-xs text-amber-400">{row.review_reason || "OK"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </section>
        )}

        {/* TAB 2: CO-PO MAPPING MATRIX */}
        {activeTab === "copo" && (
          <section className="space-y-4">
            <div className="flex flex-wrap items-end gap-4 bg-slate-900 p-5 rounded-xl border border-slate-800">
              <div>
                <label className="block text-xs text-slate-400 mb-1">Upload CO-PO Mapping File (.docx or .xlsx)</label>
                <input
                  type="file"
                  accept=".docx,.xlsx"
                  onChange={(e) => setMatrixFile(e.target.files?.[0] || null)}
                  className="text-sm"
                />
              </div>
              <button
                onClick={handleExtractMatrix}
                disabled={loading}
                className="bg-indigo-600 hover:bg-indigo-500 text-white font-medium py-2 px-5 rounded-lg text-sm"
              >
                {loading ? "Reading Table..." : "Load CO-PO Table"}
              </button>
            </div>

            <div className="bg-slate-900 rounded-xl border border-slate-800 overflow-x-auto p-4">
              <p className="text-xs text-slate-400 mb-3">
                Numbers (1, 2, 3) will be pasted into <code className="text-indigo-400">PO_Attainment</code> rows 6–11 (Cols C–Q). Dashes (–) stay blank so Excel AVERAGE formulas calculate accurately.
              </p>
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
                              const updated = [...copoRows];
                              updated[rIdx] = {
                                ...updated[rIdx],
                                [k]: num === 1 || num === 2 || num === 3 ? num : null,
                              };
                              setCopoRows(updated);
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
          </section>
        )}

        {/* TAB 3: MID-1 / MID-2 MARKS */}
        {activeTab === "mid" && (
          <section className="space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 bg-slate-900 p-5 rounded-xl border border-slate-800">
              <div>
                <label className="block text-xs text-slate-400 mb-1">Mid Award List (PDF)</label>
                <input type="file" accept=".pdf" onChange={(e) => setMidPdf(e.target.files?.[0] || null)} className="text-sm" />
              </div>
              <div>
                <label className="block text-xs text-slate-400 mb-1">Exam Type</label>
                <select
                  value={midNumber}
                  onChange={(e) => setMidNumber(Number(e.target.value))}
                  className="w-full bg-slate-800 border border-slate-700 rounded-lg px-3 py-2 text-sm"
                >
                  <option value={1}>Mid-1 (CO1, CO2, CO3)</option>
                  <option value={2}>Mid-2 (CO4, CO5, CO6)</option>
                </select>
              </div>
              <div className="flex items-end">
                <button
                  onClick={handleExtractMid}
                  disabled={loading}
                  className="w-full bg-indigo-600 hover:bg-indigo-500 text-white font-medium py-2 px-4 rounded-lg text-sm"
                >
                  {loading ? "Extracting PDF..." : "Extract & Match Roll Nos"}
                </button>
              </div>
            </div>

            {midRows.length > 0 && (
              <div className="bg-slate-900 rounded-xl border border-slate-800 overflow-x-auto max-h-[500px]">
                <table className="w-full text-sm text-left">
                  <thead className="bg-slate-800 text-slate-300 sticky top-0">
                    <tr>
                      <th className="p-3">Roll No</th>
                      <th className="p-3">{midNumber === 1 ? "Unit 1 / CO1" : "Unit 3 / CO4"}</th>
                      <th className="p-3">{midNumber === 1 ? "Unit 2 / CO2" : "Unit 4 / CO5"}</th>
                      <th className="p-3">{midNumber === 1 ? "Unit 3 / CO3" : "Unit 5 / CO6"}</th>
                      <th className="p-3">Quiz (10M)</th>
                      <th className="p-3">Assign (5M)</th>
                      <th className="p-3">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800">
                    {midRows.map((row, idx) => (
                      <tr key={row.roll_no} className={row.needs_review ? "bg-amber-950/30" : ""}>
                        <td className="p-2 font-mono">{row.roll_no}</td>
                        {(["q1_co1", "q2_co2", "q3_co3", "quiz_10", "assignment_5"] as const).map((field) => (
                          <td key={field} className="p-2">
                            <input
                              value={row[field] ?? ""}
                              onChange={(e) => {
                                const val = e.target.value;
                                const parsed =
                                  val === ""
                                    ? null
                                    : val.toUpperCase() === "AB"
                                    ? "AB"
                                    : isNaN(Number(val))
                                    ? val
                                    : Number(val);
                                const updated = [...midRows];
                                updated[idx] = { ...updated[idx], [field]: parsed, needs_review: false, review_reason: "" };
                                setMidRows(updated);
                              }}
                              className="w-16 bg-slate-800 border border-slate-700 rounded px-2 py-1 text-center"
                            />
                          </td>
                        ))}
                        <td className="p-2 text-xs text-amber-400">{row.review_reason || "OK"}</td>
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
