export type Program = {
  id: number;
  externalId: string;
  program: string;
  courseName: string;
  trainer: string;
  hostAgency: string;
  fiscalYear: string;
  startDate: string | null;
  endDate: string | null;
  hours: number;
  location: string;
  venueName: string;
  street: string;
  city: string;
  state: string;
  contact: string;
  status: string;
  programStatus: string;
  registrationUrl: string;
  attendees: number;
  minCapacity: number;
  maxCapacity: number;
  purchaseOrder: string;
  purchaseOrder2: string;
  cost: number;
  costSource: string;
  pricingNote: string;
  notes: string;
  archived?: number;
  updatedAt?: string;
};

export type FiscalYear = {
  id: number;
  label: string;
  status: "Open" | "Closed";
  createdAt?: string;
  updatedAt?: string;
};

export type ProgramDraft = Omit<Program, "id" | "archived" | "updatedAt"> & {
  id?: number;
};

export type Attendee = {
  id: number;
  programId: number;
  name: string;
  agency: string;
  email: string;
  attendanceDate: string | null;
  attendanceStatus: string;
  notes: string;
  createdAt?: string;
};

export type Trainer = {
  id: number;
  name: string;
  active: number;
  createdAt?: string;
  updatedAt?: string;
};
