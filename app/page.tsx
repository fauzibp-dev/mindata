"use client";

import { useEffect, useMemo, useState, type ChangeEvent } from "react";
import * as XLSX from "xlsx";
import {
  Activity,
  AlertTriangle,
  BarChart3,
  Bot,
  BrainCircuit,
  CheckCircle2,
  ChevronRight,
  Database,
  Download,
  FileSpreadsheet,
  Gauge,
  GitBranch,
  KeyRound,
  Layers3,
  LineChart,
  Lock,
  Play,
  RefreshCcw,
  Search,
  Settings,
  ShieldCheck,
  Sparkles,
  Target,
  UploadCloud,
  Users,
  Wand2,
} from "lucide-react";
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import {
  algorithmName,
  cleanRows,
  downloadFile,
  formatPercent,
  getTargetDistribution,
  profileDataset,
  rowsToCsv,
  runModelEvaluation,
  suggestFeatures,
  suggestTarget,
  type AlgorithmKey,
  type ColumnProfile,
  type DatasetProfile,
  type EvaluationMode,
  type ModelRunResult,
  type RawRow,
} from "@/lib/generic-ml";

import {
  createAnalysisJob,
  createProject,
  failAnalysisJob,
  finishAnalysisJob,
  getCurrentSession,
  getMyProfile,
  isSupabaseConfigured,
  listAdminStats,
  listMyDatasets,
  listMyProjects,
  saveDataset,
  savePredictionHistory,
  signInWithPassword,
  signOut,
  signUpWithPassword,
  type DatasetRecord,
  type ProjectRecord,
} from "@/lib/supabase";

const COLORS = ["#9cecff", "#a78bfa", "#f0abfc", "#8bf5c8", "#ffd166", "#ff9aa2", "#93c5fd", "#c4b5fd", "#67e8f9", "#fda4af"];

const DEMO_DATA: RawRow[] = [
  { Nama: "Andi", Usia: 17, Nilai_Matematika: 86, Nilai_Bahasa: 82, Kehadiran: 94, Gender: "L", Status: "Lulus" },
  { Nama: "Sinta", Usia: 16, Nilai_Matematika: 78, Nilai_Bahasa: 90, Kehadiran: 88, Gender: "P", Status: "Lulus" },
  { Nama: "Rafi", Usia: 17, Nilai_Matematika: 62, Nilai_Bahasa: 58, Kehadiran: 61, Gender: "L", Status: "Tidak Lulus" },
  { Nama: "Nabila", Usia: 16, Nilai_Matematika: 91, Nilai_Bahasa: 88, Kehadiran: 96, Gender: "P", Status: "Lulus" },
  { Nama: "Bima", Usia: 18, Nilai_Matematika: 55, Nilai_Bahasa: 63, Kehadiran: 59, Gender: "L", Status: "Tidak Lulus" },
  { Nama: "Dewi", Usia: 17, Nilai_Matematika: 74, Nilai_Bahasa: 76, Kehadiran: 82, Gender: "P", Status: "Lulus" },
  { Nama: "Yoga", Usia: 16, Nilai_Matematika: 67, Nilai_Bahasa: 61, Kehadiran: 70, Gender: "L", Status: "Tidak Lulus" },
  { Nama: "Maya", Usia: 17, Nilai_Matematika: 82, Nilai_Bahasa: 84, Kehadiran: 89, Gender: "P", Status: "Lulus" },
  { Nama: "Fajar", Usia: 18, Nilai_Matematika: 59, Nilai_Bahasa: 64, Kehadiran: 66, Gender: "L", Status: "Tidak Lulus" },
  { Nama: "Putri", Usia: 16, Nilai_Matematika: 88, Nilai_Bahasa: 91, Kehadiran: 95, Gender: "P", Status: "Lulus" },
  { Nama: "Reno", Usia: 17, Nilai_Matematika: 71, Nilai_Bahasa: 73, Kehadiran: 76, Gender: "L", Status: "Lulus" },
  { Nama: "Alya", Usia: 18, Nilai_Matematika: 48, Nilai_Bahasa: 55, Kehadiran: 52, Gender: "P", Status: "Tidak Lulus" },
];

type TabKey = "workspace" | "cleaning" | "training" | "prediction" | "reports" | "projects" | "admin";

function numberFmt(value: number) {
  return new Intl.NumberFormat("id-ID").format(value);
}

function compact(value: string, max = 28) {
  return value.length > max ? `${value.slice(0, max - 9)}...${value.slice(-6)}` : value;
}

function readWorkbook(file: File): Promise<RawRow[]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const workbook = XLSX.read(reader.result, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json<RawRow>(sheet, { defval: null, raw: true });
        resolve(cleanRows(json));
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(file);
  });
}

function StatCard({ icon: Icon, label, value, sub }: { icon: typeof Database; label: string; value: string; sub: string }) {
  return (
    <div className="stat-card glass-soft">
      <div className="stat-label"><Icon size={17} />{label}</div>
      <div className="stat-value gradient-text">{value}</div>
      <div className="stat-sub">{sub}</div>
    </div>
  );
}

function SectionTitle({ eyebrow, title, desc }: { eyebrow: string; title: string; desc?: string }) {
  return (
    <div className="section-title">
      <span className="eyebrow">{eyebrow}</span>
      <h2>{title}</h2>
      {desc ? <p>{desc}</p> : null}
    </div>
  );
}

function EmptyUpload({ onDemo, onFile, isSignedIn, onAuthFocus }: { onDemo: () => void; onFile: (event: ChangeEvent<HTMLInputElement>) => void; isSignedIn: boolean; onAuthFocus: () => void }) {
  return (
    <>
      <section className="landing-hero glass" id="beranda">
        <div className="landing-copy">
          <span className="badge"><Sparkles size={16} /> DataMine Studio Pro</span>
          <h1><span className="gradient-text">Platform data mining no-code</span> untuk mengubah file Excel menjadi model prediksi.</h1>
          <p>
            DataMine Studio Pro membantu pengguna mengunggah dataset CSV/Excel, membaca struktur kolom otomatis,
            memilih target prediksi, membandingkan algoritma, menghitung akurasi, melihat confusion matrix,
            menjalankan prediksi, dan membuat laporan tanpa coding.
          </p>
          <div className="hero-actions">
            {!isSignedIn ? (
              <button className="primary-button" onClick={onAuthFocus}><KeyRound size={18} /> Daftar Gratis untuk Memulai</button>
            ) : (
              <label className="primary-button">
                <UploadCloud size={18} /> Upload Dataset Pertama
                <input type="file" accept=".xlsx,.xls,.csv" onChange={onFile} hidden />
              </label>
            )}
            <button className="ghost-button" onClick={onDemo}><Play size={17} /> Coba Demo Tanpa Upload</button>
          </div>
          {!isSignedIn ? <div className="login-required"><Lock size={16} /> Untuk menyimpan project, dataset, model, prediksi, dan laporan ke Supabase, pengguna wajib daftar atau login terlebih dahulu.</div> : null}
          <div className="feature-row">
            <span>Upload CSV/XLSX</span><span>Smart Profiling</span><span>Auto Cleaning</span><span>AutoML</span><span>Report Builder</span>
          </div>
        </div>
        <div className="landing-orbit glass-soft">
          <div className="orb"><BrainCircuit size={54} /></div>
          <h3>Workflow otomatis</h3>
          <ul className="steps-list">
            <li><span>1</span> Upload dataset tabular</li>
            <li><span>2</span> Sistem deteksi kolom dan kualitas data</li>
            <li><span>3</span> Pilih target, fitur, algoritma, dan evaluasi</li>
            <li><span>4</span> Training model dan bandingkan hasil</li>
            <li><span>5</span> Prediksi data baru dan export laporan</li>
          </ul>
        </div>
      </section>

      <section className="landing-section" id="fitur">
        <SectionTitle eyebrow="Fitur Utama" title="Bukan sekadar upload Excel, tapi workspace analisis lengkap." desc="Semua fitur dibuat generik, jadi dataset yang tampil menyesuaikan file yang diunggah user." />
        <div className="feature-cards">
          {([
            [UploadCloud, "Upload dataset dinamis", "Mendukung CSV, XLS, dan XLSX. Preview tabel muncul setelah file berhasil dibaca."],
            [Search, "Deteksi atribut otomatis", "Sistem membaca tipe kolom, missing value, identifier, kandidat target, dan fitur yang disarankan."],
            [Wand2, "Cleaning wizard", "Hapus duplikat, drop missing rows, dan siapkan dataset bersih sebelum training."],
            [BrainCircuit, "Model comparison", "Decision Tree, Random Forest, Naive Bayes, dan Gradient Boosted Tree dapat dibandingkan otomatis."],
            [BarChart3, "Evaluasi realtime", "Akurasi, precision, recall, F1-score, feature importance, dan confusion matrix dihitung dari dataset user."],
            [FileSpreadsheet, "Prediksi & laporan", "Prediksi tunggal, batch prediction, export CSV, dan report JSON tersedia dari workspace."],
          ] as Array<[typeof Database, string, string]>).map(([Icon, title, text]) => (
            <div className="feature-card glass-soft" key={title}><Icon size={25} /><h3>{title}</h3><p>{text}</p></div>
          ))}
        </div>
      </section>

      <section className="landing-section" id="cara-kerja">
        <SectionTitle eyebrow="Cara Kerja" title="Alur sederhana untuk user awam, tetap kuat untuk kebutuhan data mining." />
        <div className="workflow-line glass-soft">
          {["Daftar/Login", "Upload Dataset", "Pilih Target", "Pilih Model", "Hitung Akurasi", "Prediksi", "Export Laporan"].map((step, index) => (
            <div key={step}><span>{index + 1}</span><strong>{step}</strong></div>
          ))}
        </div>
      </section>

      <section className="landing-section" id="algoritma">
        <SectionTitle eyebrow="Algoritma" title="Metode klasifikasi yang dapat dipilih user." desc="Sistem menghitung langsung dari dataset yang diunggah, bukan hanya menampilkan angka statis." />
        <div className="algorithm-showcase">
          {[
            ["Decision Tree", "Mudah dibaca dan cocok untuk menjelaskan aturan keputusan."],
            ["Random Forest", "Lebih stabil karena menggabungkan banyak pohon keputusan."],
            ["Naive Bayes", "Cepat dan ringan untuk baseline klasifikasi."],
            ["Gradient Boosted Tree", "Kuat untuk data tabular dan sering menjadi model terbaik."],
          ].map(([name, text]) => <div className="algo-card glass-soft" key={name}><strong>{name}</strong><p>{text}</p></div>)}
        </div>
      </section>
    </>
  );
}

function ColumnBadge({ column }: { column: ColumnProfile }) {
  return (
    <div className="column-badge">
      <strong>{column.name}</strong>
      <span>{column.kind}</span>
      <small>{column.unique} unik · {column.missing} kosong</small>
    </div>
  );
}

function DatasetPreview({ rows }: { rows: RawRow[] }) {
  const columns = useMemo(() => [...new Set(rows.flatMap((row) => Object.keys(row)))].slice(0, 10), [rows]);
  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>{columns.map((column) => <th key={column}>{column}</th>)}</tr>
        </thead>
        <tbody>
          {rows.slice(0, 12).map((row, index) => (
            <tr key={index}>{columns.map((column) => <td key={column}>{String(row[column] ?? "")}</td>)}</tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function DatasetCharts({ rows, profile, target }: { rows: RawRow[]; profile: DatasetProfile; target: string }) {
  const targetData = getTargetDistribution(rows, target).slice(0, 12);
  const numericColumns = profile.columns.filter((column) => column.kind === "numeric").slice(0, 8);
  const numericData = numericColumns.map((column) => ({ name: column.name, value: Number(column.mean?.toFixed(2) ?? 0) }));
  return (
    <div className="chart-grid">
      <div className="chart-card glass-soft">
        <h3>Distribusi Target</h3>
        <ResponsiveContainer width="100%" height={260}>
          <BarChart data={targetData}>
            <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,.1)" />
            <XAxis dataKey="name" stroke="#aab0d8" fontSize={12} />
            <YAxis stroke="#aab0d8" fontSize={12} />
            <Tooltip contentStyle={{ background: "#11152c", border: "1px solid rgba(255,255,255,.16)", borderRadius: 14 }} />
            <Bar dataKey="value" radius={[10, 10, 0, 0]}>{targetData.map((_, index) => <Cell key={index} fill={COLORS[index % COLORS.length]} />)}</Bar>
          </BarChart>
        </ResponsiveContainer>
      </div>
      <div className="chart-card glass-soft">
        <h3>Rata-rata Kolom Numerik</h3>
        <ResponsiveContainer width="100%" height={260}>
          <BarChart data={numericData} layout="vertical">
            <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,.1)" />
            <XAxis type="number" stroke="#aab0d8" fontSize={12} />
            <YAxis type="category" dataKey="name" stroke="#aab0d8" fontSize={12} width={110} />
            <Tooltip contentStyle={{ background: "#11152c", border: "1px solid rgba(255,255,255,.16)", borderRadius: 14 }} />
            <Bar dataKey="value" radius={[0, 10, 10, 0]} fill="#9cecff" />
          </BarChart>
        </ResponsiveContainer>
      </div>
      <div className="chart-card glass-soft">
        <h3>Komposisi Target</h3>
        <ResponsiveContainer width="100%" height={260}>
          <PieChart>
            <Pie data={targetData} dataKey="value" nameKey="name" innerRadius={58} outerRadius={92} paddingAngle={4}>
              {targetData.map((_, index) => <Cell key={index} fill={COLORS[index % COLORS.length]} />)}
            </Pie>
            <Tooltip contentStyle={{ background: "#11152c", border: "1px solid rgba(255,255,255,.16)", borderRadius: 14 }} />
          </PieChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}

function ConfusionMatrix({ result }: { result: ModelRunResult }) {
  const { labels, confusionMatrix } = result.metrics;
  return (
    <div className="table-wrap matrix-wrap">
      <table>
        <thead>
          <tr><th>Aktual \ Prediksi</th>{labels.map((label) => <th key={label}>{label}</th>)}</tr>
        </thead>
        <tbody>
          {labels.map((label, rowIndex) => (
            <tr key={label}>
              <th>{label}</th>
              {labels.map((predLabel, colIndex) => {
                const value = confusionMatrix[rowIndex][colIndex];
                const rowTotal = confusionMatrix[rowIndex].reduce((sum, item) => sum + item, 0) || 1;
                const opacity = value / rowTotal;
                return <td key={predLabel} style={{ background: `rgba(156,236,255,${0.08 + opacity * 0.36})` }}>{value}</td>;
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function TrainingResults({ results }: { results: ModelRunResult[] }) {
  if (results.length === 0) {
    return <div className="empty-card glass-soft"><BrainCircuit size={28} /> Belum ada hasil training. Pilih target, fitur, dan algoritma lalu jalankan analisis.</div>;
  }
  const sorted = [...results].sort((a, b) => b.metrics.f1 - a.metrics.f1 || b.metrics.accuracy - a.metrics.accuracy);
  const best = sorted[0];
  const importance = Object.entries(best.model.featureImportance).sort((a, b) => b[1] - a[1]).slice(0, 8).map(([name, value]) => ({ name, value: Number((value * 100).toFixed(2)) }));
  return (
    <div className="result-stack">
      <div className="best-model glass">
        <div>
          <span className="badge"><TrophyIcon /> Model terbaik otomatis</span>
          <h2>{best.algorithmName}</h2>
          <p>Berdasarkan evaluasi {best.evaluationLabel}, model ini memiliki F1-score dan akurasi terbaik di antara model yang diuji.</p>
        </div>
        <div className="score-circle"><strong>{formatPercent(best.metrics.accuracy)}</strong><span>Akurasi</span></div>
      </div>
      <div className="table-wrap">
        <table>
          <thead>
            <tr><th>Algoritma</th><th>Akurasi</th><th>Precision</th><th>Recall</th><th>F1-score</th><th>Benar/Salah</th><th>Durasi</th></tr>
          </thead>
          <tbody>
            {sorted.map((result) => (
              <tr key={result.algorithm}>
                <td><strong>{result.algorithmName}</strong><br /><small>{result.evaluationLabel}</small></td>
                <td>{formatPercent(result.metrics.accuracy)}</td>
                <td>{formatPercent(result.metrics.precision)}</td>
                <td>{formatPercent(result.metrics.recall)}</td>
                <td>{formatPercent(result.metrics.f1)}</td>
                <td>{result.metrics.correct}/{result.metrics.incorrect}</td>
                <td>{result.durationMs.toFixed(0)} ms</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="chart-grid two">
        <div className="chart-card glass-soft">
          <h3>Feature Importance — {best.algorithmName}</h3>
          <ResponsiveContainer width="100%" height={280}>
            <BarChart data={importance} layout="vertical">
              <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,.1)" />
              <XAxis type="number" stroke="#aab0d8" fontSize={12} />
              <YAxis type="category" dataKey="name" width={130} stroke="#aab0d8" fontSize={12} />
              <Tooltip contentStyle={{ background: "#11152c", border: "1px solid rgba(255,255,255,.16)", borderRadius: 14 }} />
              <Bar dataKey="value" fill="#a78bfa" radius={[0, 10, 10, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
        <div className="chart-card glass-soft">
          <h3>Confusion Matrix — {best.algorithmName}</h3>
          <ConfusionMatrix result={best} />
        </div>
      </div>
    </div>
  );
}

function TrophyIcon() {
  return <Sparkles size={16} />;
}

export default function HomePage() {
  const [tab, setTab] = useState<TabKey>("workspace");
  const [rows, setRows] = useState<RawRow[]>([]);
  const [fileName, setFileName] = useState("");
  const [uploadError, setUploadError] = useState("");
  const [target, setTarget] = useState("");
  const [features, setFeatures] = useState<string[]>([]);
  const [algorithms, setAlgorithms] = useState<AlgorithmKey[]>(["gradient-boosted-tree"]);
  const [evaluationMode, setEvaluationMode] = useState<EvaluationMode>("kfold");
  const [testRatio, setTestRatio] = useState(0.2);
  const [folds, setFolds] = useState(10);
  const [results, setResults] = useState<ModelRunResult[]>([]);
  const [isRunning, setIsRunning] = useState(false);
  const [predictionInput, setPredictionInput] = useState<Record<string, string>>({});
  const [batchRows, setBatchRows] = useState<RawRow[]>([]);
  const [adminLoggedIn, setAdminLoggedIn] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [authEmail, setAuthEmail] = useState("");
  const [authPassword, setAuthPassword] = useState("");
  const [authName, setAuthName] = useState("");
  const [authMessage, setAuthMessage] = useState("");
  const [currentUserEmail, setCurrentUserEmail] = useState("");
  const [currentUserRole, setCurrentUserRole] = useState("guest");
  const [cloudProjects, setCloudProjects] = useState<ProjectRecord[]>([]);
  const [cloudDatasets, setCloudDatasets] = useState<DatasetRecord[]>([]);
  const [activeProjectId, setActiveProjectId] = useState("");
  const [activeDatasetId, setActiveDatasetId] = useState("");
  const [projectName, setProjectName] = useState("Project Analisis Baru");
  const [cloudBusy, setCloudBusy] = useState(false);
  const [adminStats, setAdminStats] = useState<{ users: number; projects: number; datasets: number; jobs: number; predictions: number } | null>(null);

  const profile = useMemo(() => (rows.length ? profileDataset(rows) : null), [rows]);
  const bestResult = useMemo(() => results.slice().sort((a, b) => b.metrics.f1 - a.metrics.f1 || b.metrics.accuracy - a.metrics.accuracy)[0], [results]);
  const filteredRows = useMemo(() => rows.filter((row) => JSON.stringify(row).toLowerCase().includes(searchTerm.toLowerCase())), [rows, searchTerm]);
  const isCloudReady = isSupabaseConfigured();
  const isSignedIn = Boolean(currentUserEmail);

  useEffect(() => {
    let cancelled = false;
    async function bootAuth() {
      try {
        const session = await getCurrentSession();
        if (cancelled) return;
        const email = session?.user.email ?? "";
        setCurrentUserEmail(email);
        if (email) {
          const profileRecord = await getMyProfile();
          if (!cancelled) setCurrentUserRole(profileRecord?.role ?? "member");
          await refreshCloudData();
        }
      } catch (error) {
        console.warn(error);
      }
    }
    bootAuth();
    return () => { cancelled = true; };
  }, []);

  async function refreshCloudData() {
    if (!isSupabaseConfigured()) return;
    try {
      const [projects, datasets, stats] = await Promise.all([listMyProjects(), listMyDatasets(), listAdminStats()]);
      setCloudProjects(projects);
      setCloudDatasets(datasets);
      setAdminStats(stats);
      if (!activeProjectId && projects[0]?.id) setActiveProjectId(projects[0].id);
    } catch (error) {
      console.warn(error);
    }
  }

  async function handleAuth(mode: "login" | "signup") {
    setAuthMessage("");
    if (!authEmail || !authPassword) {
      setAuthMessage("Email dan password wajib diisi.");
      return;
    }
    try {
      setCloudBusy(true);
      const data = mode === "login"
        ? await signInWithPassword(authEmail, authPassword)
        : await signUpWithPassword(authEmail, authPassword, authName);
      setCurrentUserEmail(data.user?.email ?? authEmail);
      const profileRecord = await getMyProfile();
      setCurrentUserRole(profileRecord?.role ?? "member");
      setAuthMessage(mode === "login" ? "Login berhasil. Workspace cloud aktif." : "Akun dibuat. Cek email jika Supabase meminta konfirmasi.");
      await refreshCloudData();
    } catch (error) {
      setAuthMessage(error instanceof Error ? error.message : "Autentikasi gagal.");
    } finally {
      setCloudBusy(false);
    }
  }

  async function handleSignOut() {
    try {
      await signOut();
      setCurrentUserEmail("");
      setCurrentUserRole("guest");
      setCloudProjects([]);
      setCloudDatasets([]);
      setActiveProjectId("");
      setActiveDatasetId("");
      setAuthMessage("Logout berhasil.");
    } catch (error) {
      setAuthMessage(error instanceof Error ? error.message : "Logout gagal.");
    }
  }

  async function handleCreateProject() {
    if (!projectName.trim()) return;
    try {
      setCloudBusy(true);
      const project = await createProject({ name: projectName.trim(), description: "Project dibuat dari DataMine Studio Pro v1." });
      setActiveProjectId(project.id);
      setProjectName("Project Analisis Baru");
      await refreshCloudData();
      setAuthMessage("Project berhasil dibuat dan tersimpan di Supabase.");
    } catch (error) {
      setAuthMessage(error instanceof Error ? error.message : "Gagal membuat project.");
    } finally {
      setCloudBusy(false);
    }
  }

  async function saveActiveDatasetToCloud() {
    if (!profile || !rows.length) return;
    try {
      setCloudBusy(true);
      const dataset = await saveDataset({
        projectId: activeProjectId || null,
        name: fileName || "Uploaded Dataset",
        originalFilename: fileName || "uploaded-dataset.xlsx",
        rows,
        profile,
      });
      setActiveDatasetId(dataset.id);
      await refreshCloudData();
      setAuthMessage("Dataset, kolom, dan rows berhasil disimpan ke Supabase.");
    } catch (error) {
      setAuthMessage(error instanceof Error ? error.message : "Gagal menyimpan dataset ke Supabase.");
    } finally {
      setCloudBusy(false);
    }
  }

  async function saveCurrentPrediction() {
    if (!prediction) return;
    try {
      setCloudBusy(true);
      await savePredictionHistory({
        datasetId: activeDatasetId || null,
        input: Object.fromEntries(features.map((feature) => [feature, predictionInput[feature] ?? ""])),
        prediction: prediction.label,
        confidence: prediction.confidence,
        probabilities: prediction.probabilities,
      });
      await refreshCloudData();
      setAuthMessage("Riwayat prediksi berhasil disimpan.");
    } catch (error) {
      setAuthMessage(error instanceof Error ? error.message : "Gagal menyimpan prediksi.");
    } finally {
      setCloudBusy(false);
    }
  }

  async function handleFile(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    setUploadError("");
    try {
      const parsed = await readWorkbook(file);
      if (parsed.length < 2) throw new Error("Dataset minimal harus memiliki 2 baris data.");
      const nextProfile = profileDataset(parsed);
      const nextTarget = suggestTarget(nextProfile);
      setRows(parsed);
      setFileName(file.name);
      setActiveDatasetId("");
      setTarget(nextTarget);
      setFeatures(suggestFeatures(nextProfile, nextTarget));
      setResults([]);
      setPredictionInput({});
      setTab("workspace");
    } catch (error) {
      setUploadError(error instanceof Error ? error.message : "File gagal dibaca.");
    } finally {
      event.target.value = "";
    }
  }

  function loadDemo() {
    const parsed = DEMO_DATA;
    const nextProfile = profileDataset(parsed);
    const nextTarget = suggestTarget(nextProfile);
    setRows(parsed);
    setFileName("demo_kelulusan_siswa.xlsx");
    setTarget(nextTarget);
    setFeatures(suggestFeatures(nextProfile, nextTarget));
    setResults([]);
    setPredictionInput({});
    setTab("workspace");
  }

  function toggleFeature(feature: string) {
    setFeatures((current) => current.includes(feature) ? current.filter((item) => item !== feature) : [...current, feature]);
  }

  function toggleAlgorithm(algorithm: AlgorithmKey) {
    setAlgorithms((current) => current.includes(algorithm) ? current.filter((item) => item !== algorithm) : [...current, algorithm]);
  }

  async function runAnalysis() {
    if (!profile || !target || features.length === 0 || algorithms.length === 0) return;
    setIsRunning(true);
    let jobId = "";
    try {
      if (isSignedIn && isCloudReady) {
        const job = await createAnalysisJob({
          projectId: activeProjectId || null,
          datasetId: activeDatasetId || null,
          target,
          features,
          algorithms,
          evaluationMode,
          evaluationConfig: { testRatio, folds, seed: 42 },
        });
        jobId = job.id;
      }
      await new Promise((resolve) => window.setTimeout(resolve, 80));
      const nextResults = algorithms.map((algorithm) => runModelEvaluation(rows, target, features, algorithm, { mode: evaluationMode, testRatio, folds, seed: 42 }));
      setResults(nextResults);
      setTab("training");
      if (jobId) {
        await finishAnalysisJob(jobId, nextResults);
        await refreshCloudData();
      }
    } catch (error) {
      if (jobId) await failAnalysisJob(jobId, error instanceof Error ? error.message : "Training gagal");
      setUploadError(error instanceof Error ? error.message : "Training gagal.");
    } finally {
      setIsRunning(false);
    }
  }

  function exportReport() {
    const report = {
      app: "DataMine Studio",
      fileName,
      generatedAt: new Date().toISOString(),
      dataset: profile,
      target,
      features,
      results: results.map(({ model, ...result }) => ({ ...result, model: { algorithm: model.algorithm, featureImportance: model.featureImportance, meta: model.meta } })),
    };
    downloadFile("datamine-report.json", JSON.stringify(report, null, 2), "application/json;charset=utf-8");
  }

  function exportMetricsCsv() {
    const csv = [
      "Algoritma,Akurasi,Precision,Recall,F1,Correct,Incorrect,Evaluasi,DurasiMs",
      ...results.map((result) => [result.algorithmName, result.metrics.accuracy, result.metrics.precision, result.metrics.recall, result.metrics.f1, result.metrics.correct, result.metrics.incorrect, result.evaluationLabel, result.durationMs.toFixed(0)].join(",")),
    ].join("\n");
    downloadFile("model-comparison.csv", csv, "text/csv;charset=utf-8");
  }

  const prediction = useMemo(() => {
    if (!bestResult) return null;
    const row = Object.fromEntries(features.map((feature) => [feature, predictionInput[feature] ?? ""]));
    return bestResult.model.predict(row);
  }, [bestResult, features, predictionInput]);

  const batchPredictions = useMemo(() => {
    if (!bestResult || batchRows.length === 0) return [];
    return batchRows.map((row) => {
      const result = bestResult.model.predict(row);
      return { ...row, Prediksi: result.label, Confidence: `${(result.confidence * 100).toFixed(2)}%` };
    });
  }, [batchRows, bestResult]);

  async function handleBatchFile(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    const parsed = await readWorkbook(file);
    setBatchRows(parsed);
    event.target.value = "";
  }

  function removeDuplicates() {
    const seen = new Set<string>();
    setRows((current) => current.filter((row) => {
      const key = JSON.stringify(row);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    }));
  }

  function dropMissingRows() {
    setRows((current) => current.filter((row) => Object.values(row).every((value) => value !== null && value !== undefined && String(value).trim() !== "")));
  }

  function scrollToSection(id: string) {
    const element = document.getElementById(id);
    element?.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  const appTabs: Array<[TabKey, string]> = [["workspace", "Workspace"], ["cleaning", "Cleaning"], ["training", "Model"], ["prediction", "Prediksi"], ["reports", "Laporan"], ["projects", "Projects"], ["admin", "Admin"]];
  const landingLinks: Array<[string, string]> = [["beranda", "Beranda"], ["fitur", "Fitur"], ["cara-kerja", "Cara Kerja"], ["algoritma", "Algoritma"], ["auth-panel", "Daftar/Login"]];

  return (
    <main className="liquid-page">
      <div className="aurora aurora-one" />
      <div className="aurora aurora-two" />
      <div className="aurora aurora-three" />

      <nav className="navbar glass">
        <button className="brand" onClick={() => rows.length ? setTab("workspace") : scrollToSection("beranda")}>
          <span className="brand-mark"><BrainCircuit size={23} /></span>
          <span><strong>DataMine Studio Pro</strong><small>Supabase · AutoML · Admin</small></span>
        </button>
        <div className="nav-links">
          {rows.length ? appTabs.map(([key, label]) => (
            <button key={key} className={tab === key ? "active" : ""} onClick={() => setTab(key)}>{label}</button>
          )) : landingLinks.map(([id, label]) => (
            <button key={id} onClick={() => scrollToSection(id)}>{label}</button>
          ))}
        </div>
      </nav>

      <section className="cloud-strip glass-soft" id="auth-panel">
        <div>
          <span className={isCloudReady ? "badge success" : "badge warning"}><ShieldCheck size={15} /> {isCloudReady ? "Supabase Ready" : "Local Demo Mode"}</span>
          <strong>{isSignedIn ? currentUserEmail : "Daftar/Login untuk mulai workspace"}</strong>
          <small>{isSignedIn ? `Role: ${currentUserRole}` : "Akun diperlukan agar project, dataset, model, prediksi, laporan, dan audit log tersimpan aman ke Supabase."}</small>
        </div>
        <div className="cloud-actions">
          {!isSignedIn ? (
            <>
              <input value={authName} onChange={(e) => setAuthName(e.target.value)} placeholder="Nama opsional" />
              <input value={authEmail} onChange={(e) => setAuthEmail(e.target.value)} placeholder="email@domain.com" />
              <input value={authPassword} onChange={(e) => setAuthPassword(e.target.value)} placeholder="password" type="password" />
              <button className="ghost-button small" onClick={() => handleAuth("login")} disabled={cloudBusy || !isCloudReady}>Login</button>
              <button className="primary-button small" onClick={() => handleAuth("signup")} disabled={cloudBusy || !isCloudReady}>Daftar</button>
            </>
          ) : (
            <>
              <button className="ghost-button small" onClick={refreshCloudData} disabled={cloudBusy}><RefreshCcw size={15} /> Sync</button>
              <button className="ghost-button small" onClick={handleSignOut}>Logout</button>
            </>
          )}
        </div>
      </section>
      {authMessage ? <div className="alert info"><Sparkles size={18} /> {authMessage}</div> : null}

      {!rows.length ? <EmptyUpload onDemo={loadDemo} onFile={handleFile} isSignedIn={isSignedIn} onAuthFocus={() => scrollToSection("auth-panel")} /> : null}

      {uploadError ? <div className="alert danger"><AlertTriangle size={18} /> {uploadError}</div> : null}

      {rows.length > 0 && profile ? (
        <>
          {tab === "workspace" ? (
            <section className="panel-stack">
              <div className="workspace-head glass">
                <div>
                  <span className="badge"><Database size={16} /> Dataset aktif: {compact(fileName || "dataset-uploaded.xlsx")}</span>
                  <h1><span className="gradient-text">Dashboard dinamis</span> mengikuti dataset yang diupload.</h1>
                  <p>Dataset tidak lagi hardcode olahraga. Semua kolom, target, grafik, dan form prediksi dibuat otomatis dari file user.</p>
                </div>
                <label className="primary-button"><UploadCloud size={18} /> Ganti Dataset<input type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} hidden /></label>
              </div>

              <div className="stat-grid">
                <StatCard icon={Database} label="Total Baris" value={numberFmt(profile.rowCount)} sub="data siap diproses" />
                <StatCard icon={Layers3} label="Total Kolom" value={numberFmt(profile.columnCount)} sub={`${profile.numericColumns} numerik · ${profile.categoricalColumns} kategorikal`} />
                <StatCard icon={Gauge} label="Quality Score" value={`${profile.qualityScore}/100`} sub={profile.missingValues ? `${profile.missingValues} missing value` : "dataset bersih"} />
                <StatCard icon={Target} label="Target Aktif" value={target || "Belum dipilih"} sub={`${getTargetDistribution(rows, target).length || 0} kelas target`} />
              </div>

              <div className="split-grid">
                <div className="glass card-pad">
                  <SectionTitle eyebrow="Step 1" title="Profil Dataset" desc="Sistem otomatis mendeteksi tipe kolom, missing value, duplikat, dan kandidat target." />
                  <div className="column-grid">{profile.columns.map((column) => <ColumnBadge key={column.name} column={column} />)}</div>
                </div>
                <div className="glass card-pad">
                  <SectionTitle eyebrow="AI Insight" title="Rekomendasi Otomatis" />
                  <div className="insight-list">{profile.insights.map((item, index) => <div key={index}><Sparkles size={16} /> {item}</div>)}</div>
                  {profile.warnings.length ? <div className="mini-warning"><AlertTriangle size={16} /> {profile.warnings[0]}</div> : <div className="mini-success"><CheckCircle2 size={16} /> Dataset terlihat siap dianalisis.</div>}
                </div>
              </div>

              <div className="glass card-pad">
                <SectionTitle eyebrow="Step 2" title="Pilih Target, Fitur, Algoritma, dan Evaluasi" desc="Semua pilihan ini menentukan proses training dan akurasi yang dihitung sistem." />
                <div className="control-grid">
                  <label>Target prediksi<select value={target} onChange={(event) => { setTarget(event.target.value); setFeatures(suggestFeatures(profile, event.target.value)); setResults([]); }}>{profile.columns.map((column) => <option key={column.name}>{column.name}</option>)}</select></label>
                  <label>Metode evaluasi<select value={evaluationMode} onChange={(event) => setEvaluationMode(event.target.value as EvaluationMode)}><option value="kfold">K-Fold Cross Validation</option><option value="split">Split Validation</option><option value="training">Training Set Evaluation</option></select></label>
                  {evaluationMode === "split" ? <label>Rasio testing<select value={testRatio} onChange={(event) => setTestRatio(Number(event.target.value))}><option value={0.5}>50:50</option><option value={0.3}>70:30</option><option value={0.2}>80:20</option><option value={0.1}>90:10</option></select></label> : null}
                  {evaluationMode === "kfold" ? <label>Jumlah fold<select value={folds} onChange={(event) => setFolds(Number(event.target.value))}><option value={5}>5-Fold</option><option value={10}>10-Fold</option></select></label> : null}
                </div>
                <div className="selector-block">
                  <h3>Fitur yang digunakan</h3>
                  <div className="chip-grid">{profile.columns.filter((column) => column.name !== target).map((column) => <button key={column.name} className={features.includes(column.name) ? "chip active" : "chip"} onClick={() => toggleFeature(column.name)}>{features.includes(column.name) ? "✓" : "+"} {column.name}<small>{column.kind}</small></button>)}</div>
                </div>
                <div className="selector-block">
                  <h3>Algoritma</h3>
                  <div className="chip-grid algorithms">{(["decision-tree", "random-forest", "naive-bayes", "gradient-boosted-tree"] as AlgorithmKey[]).map((algorithm) => <button key={algorithm} className={algorithms.includes(algorithm) ? "chip active" : "chip"} onClick={() => toggleAlgorithm(algorithm)}>{algorithms.includes(algorithm) ? "✓" : "+"} {algorithmName(algorithm)}</button>)}</div>
                  <button className="ghost-button small" onClick={() => setAlgorithms(["decision-tree", "random-forest", "naive-bayes", "gradient-boosted-tree"])}><Wand2 size={16} /> Bandingkan Semua</button>
                </div>
                <button className="primary-button run" onClick={runAnalysis} disabled={isRunning || !features.length || !algorithms.length}>{isRunning ? <RefreshCcw className="spin" size={18} /> : <Play size={18} />} {isRunning ? "Menghitung..." : "Mulai Analisis"}</button>
              </div>

              <DatasetCharts rows={rows} profile={profile} target={target} />

              <div className="glass card-pad">
                <div className="table-head"><SectionTitle eyebrow="Dataset" title="Preview Data" /><div className="search-box"><Search size={16} /><input placeholder="Cari isi dataset..." value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} /></div></div>
                <DatasetPreview rows={filteredRows} />
              </div>
            </section>
          ) : null}

          {tab === "cleaning" ? (
            <section className="panel-stack">
              <div className="glass card-pad">
                <SectionTitle eyebrow="Data Cleaning Wizard" title="Bersihkan dataset tanpa coding" desc="Fitur ini membantu user awam memperbaiki data sebelum training model." />
                <div className="cleaning-grid">
                  <div className="clean-card"><AlertTriangle size={24} /><h3>Missing Value</h3><p>{profile.missingValues} nilai kosong ditemukan.</p><button className="ghost-button small" onClick={dropMissingRows}>Hapus baris kosong</button></div>
                  <div className="clean-card"><Database size={24} /><h3>Duplikat</h3><p>{profile.duplicateRows} baris duplikat terdeteksi.</p><button className="ghost-button small" onClick={removeDuplicates}>Hapus duplikat</button></div>
                  <div className="clean-card"><ShieldCheck size={24} /><h3>Identifier</h3><p>Kolom seperti ID/nama otomatis ditandai agar tidak dipakai sebagai fitur.</p><button className="ghost-button small" onClick={() => setFeatures(suggestFeatures(profile, target))}>Auto pilih fitur</button></div>
                </div>
              </div>
              <div className="glass card-pad"><SectionTitle eyebrow="Column Health" title="Kualitas per Kolom" /><DatasetPreview rows={profile.columns.map((c) => ({ Kolom: c.name, Tipe: c.kind, Missing: c.missing, Unik: c.unique, Rekomendasi: c.warning ?? "Aman" }))} /></div>
            </section>
          ) : null}

          {tab === "training" ? (
            <section className="panel-stack">
              <div className="glass card-pad">
                <SectionTitle eyebrow="Model Training Center" title="Perbandingan algoritma dan evaluasi realtime" desc="Akurasi dihitung langsung dari dataset aktif, bukan angka tempelan." />
                <div className="progress-steps"><span>Read Data</span><ChevronRight size={14} /><span>Preprocessing</span><ChevronRight size={14} /><span>Training</span><ChevronRight size={14} /><span>Evaluation</span><ChevronRight size={14} /><span>Report</span></div>
                <TrainingResults results={results} />
              </div>
            </section>
          ) : null}

          {tab === "prediction" ? (
            <section className="panel-stack">
              <div className="split-grid">
                <div className="glass card-pad">
                  <SectionTitle eyebrow="Prediction Workspace" title="Prediksi data baru" desc="Form dibuat otomatis berdasarkan fitur dataset yang dipilih." />
                  {!bestResult ? <div className="empty-card glass-soft">Jalankan analisis terlebih dahulu agar model tersedia.</div> : null}
                  {bestResult ? <div className="dynamic-form">{features.map((feature) => <label key={feature}>{feature}<input value={predictionInput[feature] ?? ""} onChange={(event) => setPredictionInput((current) => ({ ...current, [feature]: event.target.value }))} placeholder={`Isi ${feature}`} /></label>)}</div> : null}
                  {prediction ? <div className="prediction-card glass-soft"><span>Hasil Prediksi</span><strong>{prediction.label}</strong><p>Confidence {formatPercent(prediction.confidence)} · Model {bestResult?.algorithmName}</p><div className="prob-list">{Object.entries(prediction.probabilities).sort((a, b) => b[1] - a[1]).slice(0, 5).map(([label, value]) => <div key={label}><span>{label}</span><b>{formatPercent(value)}</b></div>)}</div><button className="ghost-button small" onClick={saveCurrentPrediction} disabled={!isSignedIn || cloudBusy}><Database size={15} /> Simpan Riwayat Prediksi</button></div> : null}
                </div>
                <div className="glass card-pad">
                  <SectionTitle eyebrow="Batch Prediction" title="Prediksi massal" desc="Upload data baru dengan kolom fitur yang sama, lalu download hasil prediksi." />
                  <label className="primary-button"><UploadCloud size={18} /> Upload Data Baru<input type="file" accept=".xlsx,.xls,.csv" onChange={handleBatchFile} hidden /></label>
                  {batchPredictions.length ? <><DatasetPreview rows={batchPredictions} /><button className="ghost-button" onClick={() => downloadFile("batch-prediction.csv", rowsToCsv(batchPredictions), "text/csv;charset=utf-8")}><Download size={17} /> Download Hasil</button></> : <div className="empty-card glass-soft">Belum ada file prediksi massal.</div>}
                </div>
              </div>
            </section>
          ) : null}

          {tab === "reports" ? (
            <section className="panel-stack">
              <div className="glass card-pad">
                <SectionTitle eyebrow="Report Builder" title="Laporan otomatis untuk dataset dan model" desc="Export laporan JSON/CSV sebagai bahan dokumentasi, presentasi, atau analisis lanjutan." />
                <div className="report-grid">
                  <button className="report-card" onClick={exportReport}><FileSpreadsheet size={28} /><strong>Export Full Report</strong><span>Dataset profile, target, fitur, model, metrik, dan feature importance.</span></button>
                  <button className="report-card" onClick={exportMetricsCsv}><BarChart3 size={28} /><strong>Export Metrics CSV</strong><span>Akurasi, precision, recall, F1-score, dan durasi model.</span></button>
                  <button className="report-card" onClick={() => downloadFile("cleaned-dataset.csv", rowsToCsv(rows), "text/csv;charset=utf-8")}><Download size={28} /><strong>Export Dataset</strong><span>Download dataset aktif yang sudah dibaca sistem.</span></button>
                </div>
                <div className="ai-summary glass-soft">
                  <Bot size={24} />
                  <div><strong>Kesimpulan otomatis</strong><p>Dataset <b>{fileName}</b> memiliki {profile.rowCount} baris dan {profile.columnCount} kolom. Target aktif adalah <b>{target}</b>. {bestResult ? <>Model terbaik saat ini adalah <b>{bestResult.algorithmName}</b> dengan akurasi <b>{formatPercent(bestResult.metrics.accuracy)}</b>.</> : "Jalankan analisis untuk mendapatkan rekomendasi model terbaik."}</p></div>
                </div>
              </div>
            </section>
          ) : null}

          {tab === "projects" ? (
            <section className="panel-stack">
              <div className="workspace-head glass">
                <div>
                  <span className="badge"><GitBranch size={16} /> Project Workspace</span>
                  <h1><span className="gradient-text">Cloud workspace</span> untuk project, dataset, job, model, dan prediksi.</h1>
                  <p>Mode production menyimpan metadata ke Supabase dengan RLS. Jika env belum diisi, fitur tetap berjalan sebagai local demo.</p>
                </div>
                <button className="primary-button" onClick={saveActiveDatasetToCloud} disabled={!isSignedIn || !profile || cloudBusy}><Database size={18} /> Simpan Dataset Aktif</button>
              </div>
              <div className="split-grid">
                <div className="glass card-pad">
                  <SectionTitle eyebrow="Projects" title="Buat dan kelola project analisis" desc="Setiap project bisa menyimpan dataset, target, fitur, hasil evaluasi, prediksi, dan laporan." />
                  <div className="inline-form">
                    <input value={projectName} onChange={(e) => setProjectName(e.target.value)} placeholder="Nama project" />
                    <button className="primary-button small" onClick={handleCreateProject} disabled={!isSignedIn || cloudBusy}>Buat Project</button>
                  </div>
                  <div className="list-stack">
                    {cloudProjects.length ? cloudProjects.map((project) => (
                      <button key={project.id} className={activeProjectId === project.id ? "list-item active" : "list-item"} onClick={() => setActiveProjectId(project.id)}>
                        <strong>{project.name}</strong>
                        <span>{project.status} · {new Date(project.updated_at).toLocaleString("id-ID")}</span>
                      </button>
                    )) : <div className="empty-card glass-soft">Belum ada project cloud. Login dan buat project pertama.</div>}
                  </div>
                </div>
                <div className="glass card-pad">
                  <SectionTitle eyebrow="Datasets" title="Dataset tersimpan" desc="Dataset upload disimpan sebagai metadata, column profile, dan baris JSON di Supabase." />
                  <div className="list-stack">
                    {cloudDatasets.length ? cloudDatasets.map((dataset) => (
                      <button key={dataset.id} className={activeDatasetId === dataset.id ? "list-item active" : "list-item"} onClick={() => setActiveDatasetId(dataset.id)}>
                        <strong>{dataset.name}</strong>
                        <span>{dataset.row_count} baris · {dataset.column_count} kolom · Quality {dataset.quality_score ?? "-"}/100</span>
                      </button>
                    )) : <div className="empty-card glass-soft">Belum ada dataset tersimpan di cloud.</div>}
                  </div>
                </div>
              </div>
              <div className="glass card-pad">
                <SectionTitle eyebrow="Production Pipeline" title="Alur SaaS yang sudah disiapkan" />
                <div className="pipeline-grid">
                  {[
                    [UploadCloud, "Upload", "CSV/XLSX dibaca dan diprofilkan."],
                    [Database, "Persist", "Dataset, columns, rows, dan profile disimpan."],
                    [Activity, "Job", "Training disimpan sebagai analysis job."],
                    [BrainCircuit, "Model", "Metrik dan model result masuk registry."],
                    [Bot, "Predict", "Prediksi tersimpan ke history."],
                    [ShieldCheck, "Audit", "Aksi penting masuk audit log."],
                  ].map(([Icon, title, desc]) => <div className="pipeline-card" key={String(title)}><Icon size={24} /><strong>{String(title)}</strong><span>{String(desc)}</span></div>)}
                </div>
              </div>
            </section>
          ) : null}


          {tab === "admin" ? (
            <section className="panel-stack">
              {!adminLoggedIn ? <div className="admin-login glass"><Lock size={40} /><h2>Admin Control Center</h2><p>Admin Pro terhubung ke konsep Supabase Auth, roles, RLS, audit log, dan monitoring. Masuk demo untuk melihat Control Center; login cloud tetap lewat panel atas.</p><input placeholder="admin@datamine.local" /><input placeholder="password" type="password" /><button className="primary-button" onClick={() => setAdminLoggedIn(true)}><KeyRound size={17} /> Masuk Admin Pro Demo</button></div> : null}
              {adminLoggedIn ? <div className="admin-grid">
                <div className="glass card-pad admin-wide"><SectionTitle eyebrow="Admin Dashboard" title="Platform Control Center" desc="Memantau dataset, analisis, prediksi, user, model, laporan, keamanan, dan sistem." /><div className="stat-grid"><StatCard icon={Users} label="Total User" value={numberFmt(adminStats?.users ?? (isSignedIn ? 1 : 0))} sub="Supabase Auth/RLS" /><StatCard icon={Database} label="Dataset Cloud" value={numberFmt(adminStats?.datasets ?? cloudDatasets.length)} sub={activeDatasetId ? "dataset aktif tersimpan" : "local + cloud"} /><StatCard icon={BrainCircuit} label="Training Jobs" value={numberFmt(adminStats?.jobs ?? results.length)} sub="analysis_jobs" /><StatCard icon={Bot} label="Predictions" value={numberFmt(adminStats?.predictions ?? 0)} sub="prediction_histories" /></div></div>
                {([
                  [Database, "Manajemen Dataset", "List semua dataset, preview, download, delete, archive, versi dataset, dan quality score."],
                  [Activity, "Riwayat Analisis", "Job training, status queued/running/success/failed, durasi, error message, dan retry job."],
                  [BrainCircuit, "Model Registry", "Simpan model, akurasi, parameter, confusion matrix, feature importance, dan model aktif."],
                  [Settings, "Algorithm Manager", "Aktif/nonaktifkan Decision Tree, Random Forest, Naive Bayes, Gradient Boosted Tree, dan default parameter."],
                  [Users, "Manajemen User", "Role Super Admin, Admin Platform, Data Admin, Model Admin, dan Viewer."],
                  [FileSpreadsheet, "Report Manager", "Kelola laporan user, template laporan akademik/bisnis/teknis, export PDF/CSV/JSON."],
                  [ShieldCheck, "Security & Governance", "Limit upload, validasi file, deteksi kolom sensitif, RLS, backup, dan auto-delete dataset."],
                  [LineChart, "Monitoring Sistem", "Status database, storage, job queue, error logs, response time, dan usage analytics."],
                  [GitBranch, "Audit Log", "Catat login, upload, delete dataset, run training, ubah role, export laporan, dan setting sistem."],
                ] as Array<[typeof Database, string, string]>).map(([Icon, title, text]) => <div className="admin-card glass-soft" key={String(title)}><Icon size={26} /><h3>{String(title)}</h3><p>{String(text)}</p></div>)}
              </div> : null}
            </section>
          ) : null}
        </>
      ) : null}
    </main>
  );
}
