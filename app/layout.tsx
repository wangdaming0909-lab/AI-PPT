import "./globals.css";
import { ReactNode } from "react";

export const metadata = {
  title: "AIAIpptppt",
  description: "Document-faithful editable PPT conversion"
};

export default function RootLayout({ children }: { children: ReactNode }) {
  return (
    <html lang="zh-CN">
      <body>{children}</body>
    </html>
  );
}
