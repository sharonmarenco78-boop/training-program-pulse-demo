import { env } from "cloudflare:workers";
import { NextRequest, NextResponse } from "next/server";

type RuntimeEnv = { DB?: D1Database };

function db() {
  const binding = (env as unknown as RuntimeEnv).DB;
  if (!binding) throw new Error("Persistent storage is not available yet.");
  return binding;
}

async function initialize() {
  const binding = db();
  await binding.prepare(`CREATE TABLE IF NOT EXISTS fiscal_years (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    label TEXT NOT NULL UNIQUE,
    status TEXT NOT NULL DEFAULT 'Open',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`).run();
  await binding.batch([
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY25', 'Closed')"),
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY26', 'Open')"),
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY27', 'Open')"),
  ]);
}

async function list() {
  return db().prepare(`SELECT id, label, status, created_at AS createdAt, updated_at AS updatedAt
    FROM fiscal_years ORDER BY label DESC`).all();
}

export async function GET() {
  await initialize();
  const rows = await list();
  return NextResponse.json({ fiscalYears: rows.results });
}

export async function POST(request: NextRequest) {
  await initialize();
  const body = await request.json() as { label?: string; status?: "Open" | "Closed" };
  const label = String(body.label ?? "").trim().toUpperCase();
  if (!/^FY\d{2,4}$/.test(label)) {
    return NextResponse.json({ error: "Use a fiscal-year label such as FY27." }, { status: 400 });
  }
  await db().prepare(`INSERT INTO fiscal_years (label, status) VALUES (?, ?)
    ON CONFLICT(label) DO UPDATE SET status=excluded.status, updated_at=CURRENT_TIMESTAMP`)
    .bind(label, body.status === "Closed" ? "Closed" : "Open").run();
  const rows = await list();
  return NextResponse.json({ fiscalYears: rows.results });
}

export async function PATCH(request: NextRequest) {
  await initialize();
  const body = await request.json() as { id?: number; status?: "Open" | "Closed" };
  if (!body.id) return NextResponse.json({ error: "Select a fiscal year." }, { status: 400 });
  await db().prepare("UPDATE fiscal_years SET status=?, updated_at=CURRENT_TIMESTAMP WHERE id=?")
    .bind(body.status === "Closed" ? "Closed" : "Open", body.id).run();
  const rows = await list();
  return NextResponse.json({ fiscalYears: rows.results });
}
