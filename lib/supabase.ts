import { createClient, type Session, type User } from "@supabase/supabase-js";
import type { AlgorithmKey, DatasetProfile, EvaluationMode, ModelRunResult, RawRow } from "./generic-ml";

const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL;
const supabasePublishableKey =
  process.env.NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY ??
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;

export const supabase =
  supabaseUrl && supabasePublishableKey
    ? createClient(supabaseUrl, supabasePublishableKey, {
        auth: {
          persistSession: true,
          autoRefreshToken: true,
          detectSessionInUrl: true,
        },
      })
    : null;

export type WorkspaceRole = "super_admin" | "admin_platform" | "data_admin" | "model_admin" | "viewer" | "member";

export type ProjectRecord = {
  id: string;
  owner_id: string;
  name: string;
  description?: string | null;
  status: "draft" | "active" | "archived";
  created_at: string;
  updated_at: string;
};

export type DatasetRecord = {
  id: string;
  owner_id: string;
  project_id?: string | null;
  name: string;
  original_filename: string;
  row_count: number;
  column_count: number;
  quality_score?: number | null;
  profile_json?: unknown;
  status: "uploaded" | "processed" | "failed" | "archived";
  created_at: string;
};

export type AnalysisJobRecord = {
  id: string;
  owner_id: string;
  project_id?: string | null;
  dataset_id?: string | null;
  target_column: string;
  selected_features: string[];
  algorithms: AlgorithmKey[];
  evaluation_mode: EvaluationMode;
  evaluation_config: Record<string, unknown>;
  status: "queued" | "running" | "success" | "failed" | "cancelled";
  created_at: string;
};

function assertSupabase() {
  if (!supabase) {
    throw new Error("Supabase belum dikonfigurasi. Isi NEXT_PUBLIC_SUPABASE_URL dan NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY di Vercel.");
  }
  return supabase;
}

export function isSupabaseConfigured() {
  return Boolean(supabase);
}

export async function getCurrentSession(): Promise<Session | null> {
  if (!supabase) return null;
  const { data, error } = await supabase.auth.getSession();
  if (error) throw error;
  return data.session;
}

export async function signInWithPassword(email: string, password: string) {
  const client = assertSupabase();
  const { data, error } = await client.auth.signInWithPassword({ email, password });
  if (error) throw error;
  await ensureProfile(data.user);
  await writeAuditLog("auth.login", "profiles", data.user?.id, { email });
  return data;
}

export async function signUpWithPassword(email: string, password: string, fullName?: string) {
  const client = assertSupabase();
  const { data, error } = await client.auth.signUp({
    email,
    password,
    options: { data: { full_name: fullName ?? email.split("@")[0] } },
  });
  if (error) throw error;
  await ensureProfile(data.user, fullName);
  await writeAuditLog("auth.signup", "profiles", data.user?.id, { email });
  return data;
}

export async function signOut() {
  const client = assertSupabase();
  await writeAuditLog("auth.logout", "profiles", null, {});
  const { error } = await client.auth.signOut();
  if (error) throw error;
}

export async function ensureProfile(user?: User | null, fullName?: string) {
  if (!supabase || !user) return null;
  const payload = {
    id: user.id,
    email: user.email ?? "",
    full_name: fullName ?? (user.user_metadata?.full_name as string | undefined) ?? user.email?.split("@")[0] ?? "User",
    role: "member" as WorkspaceRole,
  };
  const { data, error } = await supabase.from("profiles").upsert(payload, { onConflict: "id" }).select().single();
  if (error) throw error;
  return data;
}

export async function getMyProfile() {
  if (!supabase) return null;
  const { data: sessionData } = await supabase.auth.getSession();
  const id = sessionData.session?.user.id;
  if (!id) return null;
  const { data, error } = await supabase.from("profiles").select("*").eq("id", id).single();
  if (error) return null;
  return data;
}

export async function createProject(payload: { name: string; description?: string | null }) {
  const client = assertSupabase();
  const { data: userData, error: userError } = await client.auth.getUser();
  if (userError) throw userError;
  const ownerId = userData.user?.id;
  if (!ownerId) throw new Error("User belum login.");
  const { data, error } = await client
    .from("projects")
    .insert({ owner_id: ownerId, name: payload.name, description: payload.description ?? null, status: "active" })
    .select()
    .single();
  if (error) throw error;
  await writeAuditLog("project.create", "projects", data.id, { name: payload.name });
  return data as ProjectRecord;
}

export async function listMyProjects() {
  if (!supabase) return [] as ProjectRecord[];
  const { data, error } = await supabase.from("projects").select("*").order("updated_at", { ascending: false });
  if (error) throw error;
  return (data ?? []) as ProjectRecord[];
}

export async function saveDataset(payload: {
  projectId?: string | null;
  name: string;
  originalFilename: string;
  rows: RawRow[];
  profile: DatasetProfile;
}) {
  const client = assertSupabase();
  const { data: userData, error: userError } = await client.auth.getUser();
  if (userError) throw userError;
  const ownerId = userData.user?.id;
  if (!ownerId) throw new Error("User belum login.");

  const { data: dataset, error: datasetError } = await client
    .from("datasets")
    .insert({
      owner_id: ownerId,
      project_id: payload.projectId ?? null,
      name: payload.name,
      original_filename: payload.originalFilename,
      row_count: payload.rows.length,
      column_count: payload.profile.columnCount,
      quality_score: payload.profile.qualityScore,
      profile_json: payload.profile,
      status: "processed",
    })
    .select()
    .single();
  if (datasetError) throw datasetError;

  const columnsPayload = payload.profile.columns.map((column) => ({
    dataset_id: dataset.id,
    column_name: column.name,
    data_type: column.kind,
    inferred_type: column.kind,
    missing_count: column.missing,
    unique_count: column.unique,
    is_target_candidate: column.isTargetCandidate,
    is_identifier: column.kind === "identifier",
    stats_json: column,
  }));
  if (columnsPayload.length) {
    const { error } = await client.from("dataset_columns").insert(columnsPayload);
    if (error) throw error;
  }

  // Insert rows in chunks so browser/API payloads stay safe on Vercel/Supabase.
  const chunkSize = 500;
  for (let i = 0; i < payload.rows.length; i += chunkSize) {
    const chunk = payload.rows.slice(i, i + chunkSize).map((row, localIndex) => ({
      dataset_id: dataset.id,
      row_index: i + localIndex,
      data_json: row,
    }));
    const { error } = await client.from("dataset_rows").insert(chunk);
    if (error) throw error;
  }

  await writeAuditLog("dataset.save", "datasets", dataset.id, {
    rows: payload.rows.length,
    columns: payload.profile.columnCount,
    file: payload.originalFilename,
  });
  return dataset as DatasetRecord;
}

export async function listMyDatasets() {
  if (!supabase) return [] as DatasetRecord[];
  const { data, error } = await supabase.from("datasets").select("*").order("created_at", { ascending: false });
  if (error) throw error;
  return (data ?? []) as DatasetRecord[];
}

export async function createAnalysisJob(payload: {
  projectId?: string | null;
  datasetId?: string | null;
  target: string;
  features: string[];
  algorithms: AlgorithmKey[];
  evaluationMode: EvaluationMode;
  evaluationConfig: Record<string, unknown>;
}) {
  const client = assertSupabase();
  const { data: userData, error: userError } = await client.auth.getUser();
  if (userError) throw userError;
  const ownerId = userData.user?.id;
  if (!ownerId) throw new Error("User belum login.");
  const { data, error } = await client
    .from("analysis_jobs")
    .insert({
      owner_id: ownerId,
      project_id: payload.projectId ?? null,
      dataset_id: payload.datasetId ?? null,
      target_column: payload.target,
      selected_features: payload.features,
      algorithms: payload.algorithms,
      evaluation_mode: payload.evaluationMode,
      evaluation_config: payload.evaluationConfig,
      status: "running",
      started_at: new Date().toISOString(),
    })
    .select()
    .single();
  if (error) throw error;
  await writeAuditLog("analysis.start", "analysis_jobs", data.id, payload);
  return data as AnalysisJobRecord;
}

export async function finishAnalysisJob(jobId: string, results: ModelRunResult[]) {
  const client = assertSupabase();
  const best = [...results].sort((a, b) => b.metrics.f1 - a.metrics.f1 || b.metrics.accuracy - a.metrics.accuracy)[0];
  const { error: updateError } = await client
    .from("analysis_jobs")
    .update({ status: "success", finished_at: new Date().toISOString(), best_algorithm: best?.algorithm ?? null })
    .eq("id", jobId);
  if (updateError) throw updateError;

  if (results.length) {
    const payload = results.map((result) => ({
      job_id: jobId,
      algorithm: result.algorithm,
      accuracy: result.metrics.accuracy,
      precision: result.metrics.precision,
      recall: result.metrics.recall,
      f1_score: result.metrics.f1,
      training_rows: result.trainingRows,
      testing_rows: result.testingRows,
      duration_ms: Math.round(result.durationMs),
      confusion_matrix_json: result.metrics.confusionMatrix,
      feature_importance_json: result.model.featureImportance,
      parameters_json: result.model.meta,
      is_best: result.algorithm === best?.algorithm,
    }));
    const { error } = await client.from("model_results").insert(payload);
    if (error) throw error;
  }
  await writeAuditLog("analysis.finish", "analysis_jobs", jobId, { resultCount: results.length, best: best?.algorithm });
}

export async function failAnalysisJob(jobId: string, message: string) {
  const client = assertSupabase();
  await client.from("analysis_jobs").update({ status: "failed", finished_at: new Date().toISOString(), error_message: message }).eq("id", jobId);
  await writeAuditLog("analysis.fail", "analysis_jobs", jobId, { message });
}

export async function savePredictionHistory(payload: {
  datasetId?: string | null;
  modelResultId?: string | null;
  input: Record<string, unknown>;
  prediction: string;
  confidence: number;
  probabilities: Record<string, number>;
}) {
  const client = assertSupabase();
  const { data: userData } = await client.auth.getUser();
  const ownerId = userData.user?.id;
  if (!ownerId) throw new Error("User belum login.");
  const { data, error } = await client
    .from("prediction_histories")
    .insert({
      owner_id: ownerId,
      dataset_id: payload.datasetId ?? null,
      model_result_id: payload.modelResultId ?? null,
      input_json: payload.input,
      prediction: payload.prediction,
      confidence: payload.confidence,
      probabilities_json: payload.probabilities,
    })
    .select()
    .single();
  if (error) throw error;
  await writeAuditLog("prediction.create", "prediction_histories", data.id, { prediction: payload.prediction });
  return data;
}

export async function writeAuditLog(action: string, targetTable?: string | null, targetId?: string | null, details?: Record<string, unknown>) {
  if (!supabase) return null;
  const { data: userData } = await supabase.auth.getUser();
  const actorId = userData.user?.id ?? null;
  const { data, error } = await supabase
    .from("audit_logs")
    .insert({ actor_id: actorId, action, target_table: targetTable ?? null, target_id: targetId ?? null, details_json: details ?? {} })
    .select()
    .single();
  if (error) {
    console.warn("Audit log gagal disimpan", error.message);
    return null;
  }
  return data;
}

export async function listAdminStats() {
  if (!supabase) return null;
  const [profiles, projects, datasets, jobs, predictions] = await Promise.all([
    supabase.from("profiles").select("id", { count: "exact", head: true }),
    supabase.from("projects").select("id", { count: "exact", head: true }),
    supabase.from("datasets").select("id", { count: "exact", head: true }),
    supabase.from("analysis_jobs").select("id", { count: "exact", head: true }),
    supabase.from("prediction_histories").select("id", { count: "exact", head: true }),
  ]);
  return {
    users: profiles.count ?? 0,
    projects: projects.count ?? 0,
    datasets: datasets.count ?? 0,
    jobs: jobs.count ?? 0,
    predictions: predictions.count ?? 0,
  };
}
