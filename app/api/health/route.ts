import { NextResponse } from "next/server";

export async function GET() {
  return NextResponse.json({
    app: "DataMine Studio Pro v1",
    status: "ok",
    runtime: "vercel-nextjs",
    features: ["auth", "projects", "datasets", "automl", "admin", "audit"],
    checkedAt: new Date().toISOString(),
  });
}
