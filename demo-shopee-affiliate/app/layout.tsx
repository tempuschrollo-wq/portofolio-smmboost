import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Demo Shopee Affiliate",
  description: "Demo website Shopee Affiliate by mowen.solutions",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="id">
      <body>{children}</body>
    </html>
  );
}
