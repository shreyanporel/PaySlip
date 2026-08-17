import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Pokhrama Foundation Academy — Payslip Maker",
  description: "Create monthly payslips in a few clicks.",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body className="min-h-screen antialiased text-slate-800">
        {children}
      </body>
    </html>
  );
}
