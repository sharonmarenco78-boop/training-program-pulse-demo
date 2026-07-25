import { env } from "cloudflare:workers";
import { NextRequest, NextResponse } from "next/server";

type RuntimeEnv = { DB?: D1Database };

const initialTrainers = [
  "Alex Morgan",
  "Jordan Lee",
  "Taylor Brooks",
  "Casey Rivera",
  "Morgan Chen",
  "Riley Patel",
];

const schema = [
  `CREATE TABLE IF NOT EXISTS trainers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE COLLATE NOCASE,
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`,
  `CREATE INDEX IF NOT EXISTS trainers_active_idx ON trainers(active)`,
];

function db() {
  const binding = (env as unknown as RuntimeEnv).DB;
  if (!binding) throw new Error("Persistent storage is not available yet.");
  return binding;
}

async function initialize() {
  const binding = db();
  await binding.batch(schema.map((sql) => binding.prepare(sql)));
  const count = await binding.prepare("SELECT COUNT(*) AS count FROM trainers").first<{ count: number }>();
  if (!count?.count) {
    await binding.batch(initialTrainers.map((name) =>
      binding.prepare("INSERT OR IGNORE INTO trainers (name) VALUES (?)").bind(name),
    ));
  }
}

const selectSql = `SELECT id, name, active, created_at AS createdAt, updated_at AS updatedAt
  FROM trainers ORDER BY active DESC, name COLLATE NOCASE`;

export async function GET() {
  try {
    await initialize();
    const rows = await db().prepare(selectSql).all();
    return NextResponse.json({ trainers: rows.results });
  } catch (error) {
    return NextResponse.json({ error: error instanceof Error ? error.message : "Unable to load trainers." }, { status: 503 });
  }
}

export async function POST(request: NextRequest) {
  await initialize();
  const body = await request.json() as { name?: string };
  const name = body.name?.replaceAll(/\s+/g, " ").trim();
  if (!name) return NextResponse.json({ error: "Trainer name is required." }, { status: 400 });
  const binding = db();
  await binding.batch([
    binding.prepare(`INSERT INTO trainers (name, active) VALUES (?, 1)
      ON CONFLICT(name) DO UPDATE SET active=1, updated_at=CURRENT_TIMESTAMP`).bind(name),
    binding.prepare(`INSERT INTO audit_log (action, record_key, payload)
      VALUES ('add_trainer', ?, ?)`).bind(name, JSON.stringify({ name })),
  ]);
  const rows = await binding.prepare(selectSql).all();
  return NextResponse.json({ trainers: rows.results });
}

export async function PATCH(request: NextRequest) {
  await initialize();
  const body = await request.json() as { id?: number; active?: boolean };
  if (!body.id || typeof body.active !== "boolean") {
    return NextResponse.json({ error: "Trainer and status are required." }, { status: 400 });
  }
  const binding = db();
  const trainer = await binding.prepare("SELECT name FROM trainers WHERE id=?").bind(body.id).first<{ name: string }>();
  if (!trainer) return NextResponse.json({ error: "Trainer not found." }, { status: 404 });
  await binding.batch([
    binding.prepare("UPDATE trainers SET active=?, updated_at=CURRENT_TIMESTAMP WHERE id=?")
      .bind(body.active ? 1 : 0, body.id),
    binding.prepare(`INSERT INTO audit_log (action, record_key, payload)
      VALUES (?, ?, ?)`).bind(body.active ? "activate_trainer" : "deactivate_trainer", String(body.id), JSON.stringify(trainer)),
  ]);
  const rows = await binding.prepare(selectSql).all();
  return NextResponse.json({ trainers: rows.results });
}
