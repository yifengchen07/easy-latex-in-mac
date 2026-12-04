const formulaTag = "EASY_LATEX";

export function encodeFormula(formula, id) {
  const { source, preamble = "", font, style, size, width, height } = formula;
  const json = JSON.stringify({ version: 1, id, source, preamble, font, style, size, width, height });
  // Some PowerPoint tag implementations uppercase values. Hex preserves case
  // in LaTeX commands, user macros and Unicode text across those implementations.
  return "1:" + Array.from(new TextEncoder().encode(json), (byte) => byte.toString(16).padStart(2, "0")).join("").toUpperCase();
}

export function decodeFormula(value) {
  if (typeof value !== "string" || !/^1:(?:[0-9a-f]{2})+$/i.test(value) || value.length > 400_000) return null;
  try {
    const bytes = Uint8Array.from(value.slice(2).match(/../g), (byte) => parseInt(byte, 16));
    const data = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes));
    const { version, id, source, preamble, font, style, size, width, height } = data;
    if (version !== 1 || typeof id !== "string" || !id || typeof source !== "string" ||
      !source.trim() || source.length > 12000 || typeof preamble !== "string" || preamble.length > 12000 ||
      !["cm", "times"].includes(font) || !["inline", "display", "raw"].includes(style) ||
      !Number.isInteger(size) || size < 8 || size > 144 ||
      !Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) return null;
    return { title: id, source, preamble, font, style, size, width, height };
  } catch {
    return null;
  }
}

async function selectedFormula(context) {
  const shapes = context.presentation.getSelectedShapes();
  shapes.load("items/id,items/left,items/top,items/width,items/height,items/rotation");
  await context.sync();
  if (shapes.items.length !== 1) return null;
  const [shape] = shapes.items;
  const tag = shape.tags.getItemOrNullObject(formulaTag);
  tag.load("value");
  await context.sync();
  if (tag.isNullObject) return null;
  const formula = decodeFormula(tag.value);
  return formula && { shape, formula };
}

export async function readSelection() {
  return PowerPoint.run(async (context) => (await selectedFormula(context))?.formula ?? null);
}

export function formulaPlacement(formula, previous) {
  if (!previous) {
    const scale = Math.min(1, 576 / formula.width, 324 / formula.height);
    return { left: 72, top: 72, width: formula.width * scale, height: formula.height * scale, rotation: 0 };
  }
  // Retain the user's on-slide position, rotation and manual scaling. A change
  // in source or font size still changes the formula's natural dimensions.
  return {
    left: previous.shape.left, top: previous.shape.top, rotation: previous.shape.rotation,
    width: formula.width * previous.shape.width / previous.formula.width,
    height: formula.height * previous.shape.height / previous.formula.height,
  };
}

function insertSvg(svg, placement) {
  return new Promise((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(svg, {
      coercionType: Office.CoercionType.XmlSvg,
      imageLeft: placement.left, imageTop: placement.top,
      imageWidth: placement.width, imageHeight: placement.height,
    }, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
      else reject(new Error(result.error?.message || "PowerPoint 无法插入公式，请确认幻灯片可编辑。"));
    });
  });
}

export async function writeFormula(formula, _png, replaceTitle) {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.getSelectedSlides();
    slides.load("items/id");
    await context.sync();
    if (slides.items.length !== 1) throw new Error("请先在 PowerPoint 中选择一张可编辑的幻灯片。");
    // Bind to persistent IDs: objects obtained through getSelected* become
    // invalid as soon as we clear or change the selection during insertion.
    const slide = context.presentation.slides.getItem(slides.items[0].id);
    const previous = replaceTitle ? await selectedFormula(context) : null;
    if (replaceTitle && (!previous || previous.formula.title !== replaceTitle)) {
      throw new Error("请重新选中要更新的公式，然后点击「读取所选公式」。");
    }
    const placement = formulaPlacement(formula, previous);
    const original = previous ? slide.shapes.getItem(previous.shape.id) : null;
    const shapes = slide.shapes;
    shapes.load("items/id");
    // Clear shape/text selection so inserting a formula never overwrites a
    // placeholder, another picture, or the formula we are about to update.
    slide.setSelectedShapes([]);
    await context.sync();
    const before = new Set(shapes.items.map((shape) => shape.id));
    await insertSvg(formula.svg, placement);

    // The Common API returns no shape object. Identify the new shape by ID,
    // rather than relying on what PowerPoint happens to select after insertion.
    let created;
    try {
      shapes.load("items/id");
      await context.sync();
      const added = shapes.items.filter((shape) => !before.has(shape.id));
      if (added.length !== 1) throw new Error("无法定位刚插入的公式图。");
      [created] = added;
      created.tags.add(formulaTag, encodeFormula(formula, crypto.randomUUID()));
      created.rotation = placement.rotation;
      await context.sync();
    } catch (error) {
      // Keep the original until the replacement and its source are both saved.
      // If metadata fails, report the partial insert without inviting retries.
      if (created) {
        try { created.delete(); await context.sync(); }
        catch { return { warning: "公式图已插入，但源码保存失败。请删除刚插入的图后重试；原公式已保留。" }; }
        throw new Error("公式源码保存失败，已撤回新图；请重试。", { cause: error });
      }
      return { warning: "公式图已插入，但未能定位并保存源码。请检查当前幻灯片，避免重复插入。" };
    }
    if (previous) {
      try { original.delete(); await context.sync(); }
      catch { return { warning: "新公式和源码已保存，但原图未能移除。请检查并手动删除原图。" }; }
    }
    try { slide.setSelectedShapes([created.id]); await context.sync(); }
    catch { /* Selection is optional; the formula and source are already saved. */ }
    return {};
  });
}
