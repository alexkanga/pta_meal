import type { Metadata } from "next";
import { Geist, Geist_Mono } from "next/font/google";
import "./globals.css";
import { Toaster } from "@/components/ui/toaster";

const geistSans = Geist({
  variable: "--font-geist-sans",
  subsets: ["latin"],
});

const geistMono = Geist_Mono({
  variable: "--font-geist-mono",
  subsets: ["latin"],
});

export const metadata: Metadata = {
  title: "Cahier des Charges — AAEA PTA Manager",
  description: "Spécification fonctionnelle et technique pour la digitalisation de la gestion stratégique de l'Association Africaine de l'Eau et de l'Assainissement.",
  keywords: ["AAEA", "PTA", "Cahier des Charges", "Gestion de projet", "Plan de Travail Annuel"],
  authors: [{ name: "AAEA" }],
  icons: {
    icon: "https://z-cdn.chatglm.cn/z-ai/static/logo.svg",
  },
  openGraph: {
    title: "Cahier des Charges — AAEA PTA Manager",
    description: "Spécification fonctionnelle et technique pour la digitalisation de la gestion stratégique AAEA",
    siteName: "AAEA",
    type: "website",
  },
  twitter: {
    card: "summary_large_image",
    title: "Cahier des Charges — AAEA PTA Manager",
    description: "Spécification fonctionnelle et technique AAEA",
  },
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en" suppressHydrationWarning>
      <body
        className={`${geistSans.variable} ${geistMono.variable} antialiased bg-background text-foreground`}
      >
        {children}
        <Toaster />
      </body>
    </html>
  );
}
