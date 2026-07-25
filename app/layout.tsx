import type { Metadata } from "next";
import { headers } from "next/headers";
import "./globals.css";

export async function generateMetadata(): Promise<Metadata> {
  const incoming = await headers();
  const host = incoming.get("x-forwarded-host") ?? incoming.get("host") ?? "localhost:3000";
  const protocol = incoming.get("x-forwarded-proto") ?? (host.startsWith("localhost") ? "http" : "https");
  const origin = `${protocol}://${host}`;
  const title = "Training Program Pulse";
  const description = "Training operations, attendance & funds — in one clear view.";
  return {
    metadataBase: new URL(origin),
    title,
    description,
    icons: { icon: "/portfolio-logo.svg", shortcut: "/portfolio-logo.svg" },
    manifest: "/manifest.webmanifest",
    appleWebApp: { capable: true, title: "Program Pulse", statusBarStyle: "black-translucent" },
    other: { "theme-color": "#12323b" },
    openGraph: { title, description, type: "website", images: [{ url: `${origin}/og.png`, width: 1200, height: 630 }] },
    twitter: { card: "summary_large_image", title, description, images: [`${origin}/og.png`] },
  };
}

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return <html lang="en"><body>{children}</body></html>;
}
