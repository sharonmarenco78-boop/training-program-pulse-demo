import { sql } from "drizzle-orm";
import { integer, real, sqliteTable, text } from "drizzle-orm/sqlite-core";

export const programs = sqliteTable("programs", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  externalId: text("external_id").notNull().unique(),
  program: text("program").notNull(),
  courseName: text("course_name").notNull(),
  trainer: text("trainer").notNull().default(""),
  hostAgency: text("host_agency").notNull().default(""),
  fiscalYear: text("fiscal_year").notNull().default(""),
  startDate: text("start_date"),
  endDate: text("end_date"),
  hours: real("hours").notNull().default(0),
  location: text("location").notNull().default(""),
  venueName: text("venue_name").notNull().default(""),
  street: text("street").notNull().default(""),
  city: text("city").notNull().default(""),
  state: text("state").notNull().default(""),
  contact: text("contact").notNull().default(""),
  status: text("status").notNull().default("Planning"),
  programStatus: text("program_status").notNull().default("Waitlist"),
  registrationUrl: text("registration_url").notNull().default(""),
  attendees: integer("attendees").notNull().default(0),
  minCapacity: integer("min_capacity").notNull().default(0),
  maxCapacity: integer("max_capacity").notNull().default(0),
  purchaseOrder: text("purchase_order").notNull().default(""),
  purchaseOrder2: text("purchase_order_2").notNull().default(""),
  cost: real("cost").notNull().default(0),
  costSource: text("cost_source").notNull().default(""),
  pricingNote: text("pricing_note").notNull().default(""),
  notes: text("notes").notNull().default(""),
  archived: integer("archived").notNull().default(0),
  createdAt: text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`),
  updatedAt: text("updated_at").notNull().default(sql`CURRENT_TIMESTAMP`),
});

export const fiscalYears = sqliteTable("fiscal_years", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  label: text("label").notNull().unique(),
  status: text("status").notNull().default("Open"),
  createdAt: text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`),
  updatedAt: text("updated_at").notNull().default(sql`CURRENT_TIMESTAMP`),
});

export const auditLog = sqliteTable("audit_log", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  action: text("action").notNull(),
  recordKey: text("record_key").notNull(),
  payload: text("payload").notNull().default("{}"),
  createdAt: text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`),
});

export const attendanceRecords = sqliteTable("attendance_records", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  programId: integer("program_id").notNull().references(() => programs.id),
  name: text("name").notNull(),
  agency: text("agency").notNull().default(""),
  email: text("email").notNull().default(""),
  attendanceDate: text("attendance_date"),
  attendanceStatus: text("attendance_status").notNull().default("Present"),
  notes: text("notes").notNull().default(""),
  createdAt: text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`),
});

export const trainers = sqliteTable("trainers", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  name: text("name").notNull().unique(),
  active: integer("active").notNull().default(1),
  createdAt: text("created_at").notNull().default(sql`CURRENT_TIMESTAMP`),
  updatedAt: text("updated_at").notNull().default(sql`CURRENT_TIMESTAMP`),
});
