import * as word from "./word.mjs";
import * as powerpoint from "./powerpoint.mjs";

export function adapterFor(host, requirements) {
  if (host === "Word") {
    if (!requirements.isSetSupported("WordApi", "1.3")) throw new Error("请更新 Word 后重新打开 Easy LaTeX。");
    return { ...word, name: "Word", needsPng: true, maxSize: 36 };
  }
  if (host === "PowerPoint") {
    if (!requirements.isSetSupported("PowerPointApi", "1.5") || !requirements.isSetSupported("ImageCoercion", "1.2")) {
      throw new Error("请更新 PowerPoint。公式插入和修改需要 PowerPointApi 1.5 及 SVG 支持。");
    }
    return { ...powerpoint, name: "PowerPoint", needsPng: false, maxSize: 144 };
  }
  return null;
}
