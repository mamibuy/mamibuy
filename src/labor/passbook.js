// 存摺封面辨識：在瀏覽器裡用 Tesseract（繁中＋英數）讀字，照片不會送到任何辨識服務；跟勞報後端填寫頁用同一套比對規則
const LIB = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
let lib;
const load = () => (lib ??= new Promise((ok, bad) => {
  if (window.Tesseract) return ok(window.Tesseract);
  const s = Object.assign(document.createElement("script"), { src: LIB, onload: () => ok(window.Tesseract), onerror: () => { lib = null; bad(new Error("辨識程式載入失敗")); } });
  document.head.append(s);
}));
const shrink = (blob) => new Promise((ok, bad) => {
  const img = new Image(), url = URL.createObjectURL(blob);
  img.onload = () => {
    const k = Math.min(1, 1800 / Math.max(img.width, img.height)), c = document.createElement("canvas");
    c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
    const g = c.getContext("2d"); g.filter = "grayscale(1) contrast(1.3)"; g.drawImage(img, 0, 0, c.width, c.height);
    URL.revokeObjectURL(url); ok(c);
  };
  img.onerror = () => { URL.revokeObjectURL(url); bad(new Error("照片打不開，請改用 JPG 或 PNG")); };
  img.src = url;
});
export async function readPassbook(blob, onProgress) {
  const T = await load(), pic = await shrink(blob);
  const r = await T.recognize(pic, "chi_tra+eng", { logger: (m) => m.status === "recognizing text" && onProgress?.(Math.round(m.progress * 100)) });
  return r.data.text || "";
}
const FIX = { O: "0", o: "0", D: "0", Q: "0", I: "1", l: "1", "|": "1", i: "1", Z: "2", S: "5", s: "5", B: "8", g: "9" };
const digits = (t) => [...String(t)].map((ch) => FIX[ch] ?? ch).join("").replace(/\D/g, "");
const flat = (t) => String(t).replace(/[\s　]/g, "");
const core = (bank) => String(bank || "").replace(/股份有限公司|商業銀行|國際商業銀行|銀行|信用合作社|農會|漁會/g, "").slice(0, 4);
// true＝對上、false＝對不上、null＝沒得比
export function comparePassbook(text, { bankName, account, name }) {
  const t = flat(text), d = digits(text), acc = digits(account || ""), k = core(bankName), nm = flat(name || "");
  if (!t) return { bank: null, account: null, name: null };
  return {
    bank: k ? t.includes(k) || (k.length > 2 && t.includes(k.slice(0, 2))) : null,
    account: acc.length >= 6 ? d.includes(acc) || d.includes(acc.replace(/^0+/, "")) : null,
    // 戶名：存摺多是點陣字，免費辨識常讀不出來 → 讀到才打勾，讀不到只提醒自己核對，不判「對不上」（2026-12-04 台新存摺實測）
    name: nm && (t.includes(nm) || (nm.length >= 3 && t.includes(nm.slice(1)))) ? true : null,
  };
}
