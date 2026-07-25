import { env } from "cloudflare:workers";
import { NextRequest, NextResponse } from "next/server";

type RuntimeEnv = { DB?: D1Database };

const attendanceSchema = [
  `CREATE TABLE IF NOT EXISTS attendance_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    program_id INTEGER NOT NULL,
    name TEXT NOT NULL,
    agency TEXT NOT NULL DEFAULT '',
    email TEXT NOT NULL DEFAULT '',
    attendance_date TEXT,
    attendance_status TEXT NOT NULL DEFAULT 'Present',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (program_id) REFERENCES programs(id)
  )`,
  `CREATE INDEX IF NOT EXISTS attendance_program_idx ON attendance_records(program_id)`,
  `CREATE INDEX IF NOT EXISTS attendance_date_idx ON attendance_records(attendance_date)`,
];

function db() {
  const binding = (env as unknown as RuntimeEnv).DB;
  if (!binding) throw new Error("Persistent storage is not available yet.");
  return binding;
}

async function initialize() {
  const binding = db();
  await binding.batch(attendanceSchema.map((sql) => binding.prepare(sql)));
}

const selectSql = `SELECT id, program_id AS programId, name, agency, email,
  attendance_date AS attendanceDate, attendance_status AS attendanceStatus,
  notes, created_at AS createdAt
  FROM attendance_records ORDER BY attendance_date DESC, id DESC`;

export async function GET(request: NextRequest) {
  try {
    await initialize();
    const programId = Number(request.nextUrl.searchParams.get("programId"));
    const query = programId
      ? db().prepare(`${selectSql.replace(" ORDER BY", " WHERE program_id = ? ORDER BY")}`).bind(programId)
      : db().prepare(selectSql);
    const rows = await query.all();
    return NextResponse.json({ attendees: rows.results });
  } catch (error) {
    return NextResponse.json({ error: error instanceof Error ? error.message : "Unable to load attendance." }, { status: 503 });
  }
}

export async function POST(request: NextRequest) {
  await initialize();
  const body = await request.json() as {
    programId?: number; name?: string; agency?: string; email?: string;
    attendanceDate?: string | null; attendanceStatus?: string; notes?: string;
  };
  if (!body.programId || !body.name?.trim()) {
    return NextResponse.json({ error: "Program and attendee name are required." }, { status: 400 });
  }
  const binding = db();
  const countsTowardAttendance = (body.attendanceStatus ?? "Present") !== "No-show";
  const statements = [
    binding.prepare(`INSERT INTO attendance_records
      (program_id, name, agency, email, attendance_date, attendance_status, notes)
      VALUES (?, ?, ?, ?, ?, ?, ?)`)
      .bind(body.programId, body.name.trim(), body.agency ?? "", body.email ?? "",
        body.attendanceDate ?? null, body.attendanceStatus ?? "Present", body.notes ?? ""),
    binding.prepare(`INSERT INTO audit_log (action, record_key, payload)
      VALUES ('add_attendee', ?, ?)`)
      .bind(String(body.programId), JSON.stringify({ name: body.name, date: body.attendanceDate })),
  ];
  if (countsTowardAttendance) {
    statements.push(binding.prepare(
      "UPDATE programs SET attendees = attendees + 1, updated_at=CURRENT_TIMESTAMP WHERE id=?",
    ).bind(body.programId));
  }
  await binding.batch(statements);
  const rows = await binding.prepare(selectSql).all();
  return NextResponse.json({ attendees: rows.results });
}

export async function DELETE(request: NextRequest) {
  await initialize();
  const body = await request.json() as { id?: number };
  if (!body.id) return NextResponse.json({ error: "Select an attendee." }, { status: 400 });
  const binding = db();
  const attendee = await binding.prepare(
    "SELECT program_id AS programId, attendance_status AS attendanceStatus, name FROM attendance_records WHERE id=?",
  ).bind(body.id).first<{ programId: number; attendanceStatus: string; name: string }>();
  if (!attendee) return NextResponse.json({ error: "Attendee not found." }, { status: 404 });
  const statements = [
    binding.prepare("DELETE FROM attendance_records WHERE id=?").bind(body.id),
    binding.prepare(`INSERT INTO audit_log (action, record_key, payload)
      VALUES ('remove_attendee', ?, ?)`).bind(String(attendee.programId), JSON.stringify(attendee)),
  ];
  if (attendee.attendanceStatus !== "No-show") {
    statements.push(binding.prepare(
      "UPDATE programs SET attendees = MAX(attendees - 1, 0), updated_at=CURRENT_TIMESTAMP WHERE id=?",
    ).bind(attendee.programId));
  }
  await binding.batch(statements);
  const rows = await binding.prepare(selectSql).all();
  return NextResponse.json({ attendees: rows.results });
}
