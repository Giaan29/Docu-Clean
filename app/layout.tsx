import type { Metadata } from "next";
import { IBM_Plex_Sans } from "next/font/google";
import { connection } from "next/server";
import "./globals.css";

const plex = IBM_Plex_Sans({
  subsets: ["latin"],
  weight: ["400", "500", "600"],
  variable: "--font-sans",
  display: "swap",
});

export const metadata: Metadata = {
  title: "Docu Clean",
  description:
    "Remove extra spaces, blank lines, and empty pages from Word and PDF files. Files are processed in memory and are not saved.",
};

export default async function RootLayout({ children }: LayoutProps<"/">) {
  // Required so the per-request CSP nonce can be applied during rendering.
  await connection();

  return (
    <html className={plex.variable} lang="en">
      <body>{children}</body>
    </html>
  );
}
