import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "AdPulse Enterprise — Multi-Tenant Retail Media Copilot",
  description:
    "Zero-terminal agency onboarding, strict tenant isolation, and agentic growth diagnostics (ap-south-1).",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
