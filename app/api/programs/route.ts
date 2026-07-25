import { env } from "cloudflare:workers";
import { NextRequest, NextResponse } from "next/server";
import seedPrograms from "../../data/seed-programs.json";
import type { ProgramDraft } from "../../types";

type RuntimeEnv = { DB?: D1Database };

const schema = [
  `CREATE TABLE IF NOT EXISTS programs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    external_id TEXT NOT NULL UNIQUE,
    program TEXT NOT NULL,
    course_name TEXT NOT NULL,
    trainer TEXT NOT NULL DEFAULT '',
    host_agency TEXT NOT NULL DEFAULT '',
    fiscal_year TEXT NOT NULL DEFAULT '',
    start_date TEXT,
    end_date TEXT,
    hours REAL NOT NULL DEFAULT 0,
    location TEXT NOT NULL DEFAULT '',
    venue_name TEXT NOT NULL DEFAULT '',
    street TEXT NOT NULL DEFAULT '',
    city TEXT NOT NULL DEFAULT '',
    state TEXT NOT NULL DEFAULT '',
    contact TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'Planning',
    program_status TEXT NOT NULL DEFAULT 'Waitlist',
    registration_url TEXT NOT NULL DEFAULT '',
    attendees INTEGER NOT NULL DEFAULT 0,
    min_capacity INTEGER NOT NULL DEFAULT 0,
    max_capacity INTEGER NOT NULL DEFAULT 0,
    purchase_order TEXT NOT NULL DEFAULT '',
    purchase_order_2 TEXT NOT NULL DEFAULT '',
    cost REAL NOT NULL DEFAULT 0,
    cost_source TEXT NOT NULL DEFAULT '',
    pricing_note TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    archived INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`,
  `CREATE TABLE IF NOT EXISTS audit_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    action TEXT NOT NULL,
    record_key TEXT NOT NULL,
    payload TEXT NOT NULL DEFAULT '{}',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`,
  `CREATE TABLE IF NOT EXISTS fiscal_years (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    label TEXT NOT NULL UNIQUE,
    status TEXT NOT NULL DEFAULT 'Open',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  )`,
  `CREATE INDEX IF NOT EXISTS programs_start_date_idx ON programs(start_date)`,
  `CREATE INDEX IF NOT EXISTS programs_status_idx ON programs(status)`,
];

function db() {
  const binding = (env as unknown as RuntimeEnv).DB;
  if (!binding) throw new Error("Persistent storage is not available yet.");
  return binding;
}

async function initialize() {
  const binding = db();
  await binding.batch(schema.map((sql) => binding.prepare(sql)));
  const columns = await binding.prepare("PRAGMA table_info(programs)").all<{ name: string }>();
  const existingColumns = new Set(columns.results.map((column) => column.name));
  const additions = [
    ["fiscal_year", "TEXT NOT NULL DEFAULT ''"],
    ["venue_name", "TEXT NOT NULL DEFAULT ''"],
    ["street", "TEXT NOT NULL DEFAULT ''"],
    ["city", "TEXT NOT NULL DEFAULT ''"],
    ["state", "TEXT NOT NULL DEFAULT ''"],
    ["min_capacity", "INTEGER NOT NULL DEFAULT 0"],
    ["max_capacity", "INTEGER NOT NULL DEFAULT 0"],
  ].filter(([name]) => !existingColumns.has(name));
  if (additions.length) {
    await binding.batch(additions.map(([name, definition]) =>
      binding.prepare(`ALTER TABLE programs ADD COLUMN ${name} ${definition}`)));
  }
  await binding.batch([
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY25', 'Closed')"),
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY26', 'Open')"),
    binding.prepare("INSERT OR IGNORE INTO fiscal_years (label, status) VALUES ('FY27', 'Open')"),
    binding.prepare(`UPDATE programs SET fiscal_year =
      CASE WHEN CAST(substr(start_date, 6, 2) AS INTEGER) >= 7
        THEN printf('FY%02d', (CAST(substr(start_date, 1, 4) AS INTEGER) + 1) % 100)
        ELSE printf('FY%02d', CAST(substr(start_date, 1, 4) AS INTEGER) % 100)
      END
      WHERE fiscal_year = '' AND start_date IS NOT NULL
        AND program_status NOT IN ('Waitlist', 'Requested')`),
  ]);
  const count = await binding.prepare("SELECT COUNT(*) AS count FROM programs").first<{ count: number }>();
  if (!count?.count) {
    await binding.batch(
      (seedPrograms as ProgramDraft[]).map((p) =>
        binding
          .prepare(`INSERT OR IGNORE INTO programs (
            external_id, program, course_name, trainer, host_agency, fiscal_year, start_date, end_date,
            hours, location, venue_name, street, city, state, contact, status, program_status,
            registration_url, attendees, min_capacity, max_capacity, purchase_order,
            purchase_order_2, cost, cost_source, pricing_note, notes
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`)
          .bind(
            p.externalId, p.program, p.courseName, p.trainer, p.hostAgency ?? "", p.fiscalYear ?? "",
            p.startDate, p.endDate, p.hours, p.location, p.venueName ?? "", p.street ?? "", p.city ?? "",
            p.state ?? "", p.contact, p.status, p.programStatus ?? "Waitlist", p.registrationUrl,
            p.attendees, p.minCapacity ?? 0, p.maxCapacity ?? 0, p.purchaseOrder,
            p.purchaseOrder2 ?? "", p.cost, p.costSource ?? "", p.pricingNote, p.notes,
          ),
      ),
    );
    await binding
      .prepare("INSERT INTO audit_log (action, record_key, payload) VALUES ('seed', 'fy2026', ?)")
      .bind(JSON.stringify({ records: seedPrograms.length }))
      .run();
  }
}

const selectSql = (includeArchived = false) => `SELECT
  id, external_id AS externalId, program, course_name AS courseName, trainer,
  host_agency AS hostAgency, fiscal_year AS fiscalYear,
  start_date AS startDate, end_date AS endDate, hours, location, venue_name AS venueName,
  street, city, state, contact, status,
  program_status AS programStatus,
  registration_url AS registrationUrl, attendees, min_capacity AS minCapacity,
  max_capacity AS maxCapacity,
  CASE WHEN purchase_order_2 != '' THEN purchase_order_2 ELSE purchase_order END AS purchaseOrder,
  purchase_order_2 AS purchaseOrder2, cost, cost_source AS costSource,
  pricing_note AS pricingNote, notes, archived, updated_at AS updatedAt
  FROM programs ${includeArchived ? "" : "WHERE archived = 0"} ORDER BY start_date DESC, id DESC`;

export async function GET(request: NextRequest) {
  try {
    await initialize();
    const includeArchived = request.nextUrl.searchParams.get("includeArchived") === "1";
    const rows = await db().prepare(selectSql(includeArchived)).all();
    return NextResponse.json({ programs: rows.results, source: "fictional portfolio dataset" });
  } catch (error) {
    return NextResponse.json({ error: error instanceof Error ? error.message : "Unable to load programs." }, { status: 503 });
  }
}

export async function POST(request: NextRequest) {
  await initialize();
  const body = await request.json() as { action?: string; programs?: ProgramDraft[]; program?: ProgramDraft };
  const programs = body.programs ?? (body.program ? [body.program] : []);
  if (!programs.length) return NextResponse.json({ error: "No program records were supplied." }, { status: 400 });

  const binding = db();
  const statements = programs.map((p, index) => {
    const key = p.externalId || `DEMO-${Date.now()}-${index + 1}`;
    if (p.id) {
      return binding.prepare(`UPDATE programs SET
        external_id=?, program=?, course_name=?, trainer=?, host_agency=?, fiscal_year=?,
        start_date=?, end_date=?, hours=?, location=?, venue_name=?, street=?, city=?, state=?,
        contact=?, status=?, program_status=?, registration_url=?, attendees=?, min_capacity=?,
        max_capacity=?, purchase_order=?, purchase_order_2='', cost=?, cost_source=?,
        pricing_note=?, notes=?, archived=0, updated_at=CURRENT_TIMESTAMP
        WHERE id=?`)
        .bind(key, p.program, p.courseName, p.trainer, p.hostAgency ?? "", p.fiscalYear ?? "",
          p.startDate, p.endDate, p.hours, p.location, p.venueName ?? "", p.street ?? "",
          p.city ?? "", p.state ?? "", p.contact, p.status, p.programStatus ?? "Requested",
          p.registrationUrl, p.attendees, p.minCapacity ?? 0, p.maxCapacity ?? 0,
          p.purchaseOrder, p.cost, p.costSource ?? "Manual entry", p.pricingNote, p.notes, p.id);
    }
    return binding.prepare(`INSERT INTO programs (
      external_id, program, course_name, trainer, host_agency, fiscal_year, start_date, end_date, hours,
      location, venue_name, street, city, state, contact, status, program_status, registration_url,
      attendees, min_capacity, max_capacity, purchase_order, purchase_order_2, cost, cost_source,
      pricing_note, notes, archived
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, ?, ?, ?, 0)
    ON CONFLICT(external_id) DO UPDATE SET
      program=excluded.program, course_name=excluded.course_name, trainer=excluded.trainer,
      host_agency=excluded.host_agency, fiscal_year=excluded.fiscal_year,
      start_date=excluded.start_date, end_date=excluded.end_date, hours=excluded.hours,
      location=excluded.location, venue_name=excluded.venue_name, street=excluded.street,
      city=excluded.city, state=excluded.state, contact=excluded.contact, status=excluded.status,
      program_status=excluded.program_status,
      registration_url=excluded.registration_url, attendees=excluded.attendees,
      min_capacity=excluded.min_capacity, max_capacity=excluded.max_capacity,
      purchase_order=excluded.purchase_order, purchase_order_2='',
      cost=excluded.cost, cost_source=excluded.cost_source,
      pricing_note=excluded.pricing_note, notes=excluded.notes, archived=0,
      updated_at=CURRENT_TIMESTAMP`)
      .bind(key, p.program, p.courseName, p.trainer, p.hostAgency ?? "", p.fiscalYear ?? "", p.startDate, p.endDate, p.hours,
        p.location, p.venueName ?? "", p.street ?? "", p.city ?? "", p.state ?? "", p.contact,
        p.status, p.programStatus ?? "Waitlist", p.registrationUrl, p.attendees, p.minCapacity ?? 0,
        p.maxCapacity ?? 0, p.purchaseOrder, p.cost, p.costSource ?? "Manual entry", p.pricingNote, p.notes);
  });
  statements.push(binding.prepare(
    "INSERT INTO audit_log (action, record_key, payload) VALUES (?, ?, ?)",
  ).bind(body.action ?? "upsert", "batch", JSON.stringify({ records: programs.length })));
  await binding.batch(statements);
  const rows = await binding.prepare(selectSql(true)).all();
  return NextResponse.json({ programs: rows.results, imported: programs.length });
}

export async function DELETE(request: NextRequest) {
  await initialize();
  const body = await request.json() as { id?: number; archiveAll?: boolean; confirmation?: string };
  const binding = db();
  if (body.archiveAll) {
    if (body.confirmation !== "REMOVE ALL") {
      return NextResponse.json({ error: "Type REMOVE ALL to confirm." }, { status: 400 });
    }
    const snapshot = await binding.prepare("SELECT * FROM programs WHERE archived = 0").all();
    await binding.batch([
      binding.prepare("UPDATE programs SET archived=1, updated_at=CURRENT_TIMESTAMP WHERE archived=0"),
      binding.prepare("INSERT INTO audit_log (action, record_key, payload) VALUES ('archive_all', 'all', ?)")
        .bind(JSON.stringify({ records: snapshot.results })),
    ]);
  } else if (body.id) {
    const snapshot = await binding.prepare("SELECT * FROM programs WHERE id=?").bind(body.id).first();
    await binding.batch([
      binding.prepare("UPDATE programs SET archived=1, updated_at=CURRENT_TIMESTAMP WHERE id=?").bind(body.id),
      binding.prepare("INSERT INTO audit_log (action, record_key, payload) VALUES ('archive', ?, ?)")
        .bind(String(body.id), JSON.stringify(snapshot ?? {})),
    ]);
  } else {
    return NextResponse.json({ error: "Select a program to archive." }, { status: 400 });
  }
  const rows = await binding.prepare(selectSql(true)).all();
  return NextResponse.json({ programs: rows.results });
}
