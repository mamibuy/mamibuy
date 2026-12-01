// pdf.js 顯示中文要用的字元對照表與標準字型，建置前從 node_modules 複製到 public/pdfjs（不進 git）
import { cpSync, mkdirSync } from "node:fs";
mkdirSync("public/pdfjs", { recursive: true });
for (const d of ["cmaps", "standard_fonts"]) cpSync(`node_modules/pdfjs-dist/${d}`, `public/pdfjs/${d}`, { recursive: true });
