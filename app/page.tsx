import type { Metadata } from "next";
import Dashboard from "./Dashboard";

export const metadata: Metadata = {
  title: "Training Program Pulse",
  description: "Training operations, attendance, budgets, and billing in one place.",
};

export default function Home() {
  return <Dashboard />;
}
