import assert from "node:assert/strict";
import test from "node:test";
import { adapterFor } from "../web/host.mjs";
import { decodeFormula, encodeFormula, formulaPlacement, readSelection, writeFormula } from "../web/powerpoint.mjs";

const formula = {
  source: "\\Alpha + \\alpha + \\MyMacro{中文}", preamble: "\\newcommand{\\MyMacro}[1]{#1}",
  font: "cm", style: "display", size: 24, width: 200, height: 40,
  svg: '<svg xmlns="http://www.w3.org/2000/svg"><path d="M0,0L20,20"/></svg>',
};

test("PowerPoint source survives tag capitalization and rejects corrupt or foreign metadata", () => {
  const encoded = encodeFormula(formula, "MixedCase-ID");
  assert.deepEqual(decodeFormula(encoded.toUpperCase()), {
    title: "MixedCase-ID", ...Object.fromEntries(Object.entries(formula).filter(([key]) => key !== "svg")),
  });
  for (const value of [null, "ordinary image", "1:FFFF", "1:7B7D", "1:ABC", "2:1234"]) {
    assert.equal(decodeFormula(value), null);
  }
  for (const size of [48, 72, 96, 144]) {
    assert.equal(decodeFormula(encodeFormula({ ...formula, size }, "id"))?.size, size);
  }
  assert.equal(decodeFormula(encodeFormula({ ...formula, size: 145 }, "id")), null);
});

test("PowerPoint placement fits large new images and retains position, rotation and scaling on updates", () => {
  assert.deepEqual(formulaPlacement(formula), { left: 72, top: 72, width: 200, height: 40, rotation: 0 });
  const large = formulaPlacement({ ...formula, width: 1600, height: 900 });
  assert.ok(large.width <= 576 && large.height <= 324);
  assert.equal(large.width / large.height, 1600 / 900);
  assert.deepEqual(formulaPlacement({ ...formula, width: 300, height: 50 }, {
    formula, shape: { left: 120, top: 160, width: 400, height: 80, rotation: 15 },
  }), { left: 120, top: 160, width: 600, height: 100, rotation: 15 });
});

function fixture({ selected = false, slidesCount = 1, insertFails = false, metadataFails = false, ambiguous = false } = {}) {
  const events = [];
  const previousGlobals = { Office: globalThis.Office, PowerPoint: globalThis.PowerPoint };
  let nextId = 1;
  let selection = [];
  const shapes = [];
  function createShape(stored) {
    const shape = { id: String(nextId++), left: 150, top: 180, width: 400, height: 80, rotation: 10,
      load() {},
      delete() { events.push(["delete", shape.id]); shapes.splice(shapes.indexOf(shape), 1); },
      tags: {
        getItemOrNullObject() { return { isNullObject: !stored, value: stored, load() {} }; },
        add(key, value) {
          events.push(["tag", shape.id, key]);
          if (metadataFails) throw new Error("cannot save source");
          stored = value.toUpperCase();
        },
      },
    };
    shapes.push(shape);
    return shape;
  }
  const old = createShape(encodeFormula(formula, "old"));
  if (selected) selection = [old];
  const collection = { get items() { return [...shapes]; }, load() {}, getItem: (id) => shapes.find((shape) => shape.id === id) };
  const slide = { id: "slide-1", shapes: collection,
    setSelectedShapes(ids) { events.push(["selection", ids]); selection = shapes.filter((shape) => ids.includes(shape.id)); },
  };
  globalThis.PowerPoint = { run: (callback) => callback({
    presentation: {
      slides: { getItem: () => slide },
      getSelectedSlides: () => ({ items: Array.from({ length: slidesCount }, () => slide), load() {} }),
      getSelectedShapes: () => ({ items: selection.map((shape) => new Proxy(shape, {
        get(target, property) {
          if (!selection.includes(target)) throw new Error("selected shape reference invalidated");
          return Reflect.get(target, property);
        },
      })), load() {} }),
    }, async sync() { events.push(["sync"]); },
  }) };
  globalThis.Office = {
    CoercionType: { XmlSvg: "xmlSvg" }, AsyncResultStatus: { Succeeded: "succeeded" },
    context: { document: { setSelectedDataAsync(svg, options, callback) {
      events.push(["svg", svg, options]);
      assert.deepEqual(selection, [], "insertion must not replace another object or placeholder");
      if (insertFails) { callback({ status: "failed", error: { message: "insertion failed" } }); return; }
      createShape();
      if (ambiguous) createShape();
      callback({ status: "succeeded" });
    } } },
  };
  return { old, shapes, events, restore() { Object.assign(globalThis, previousGlobals); } };
}

test("PowerPoint inserts SVG, saves source on the shape and never creates table numbering", async () => {
  const f = fixture({ selected: true });
  try {
    assert.deepEqual(await writeFormula(formula, null, null), {});
    const insert = f.events.find(([event]) => event === "svg");
    assert.equal(insert[1], formula.svg);
    assert.equal(insert[2].coercionType, "xmlSvg");
    assert.equal(f.shapes.length, 2, "a new insert must preserve the existing selected image");
    assert.equal(f.events.filter(([event]) => event === "tag").length, 1);
    const loaded = await readSelection();
    assert.equal(loaded.source, formula.source);
    assert.equal(loaded.preamble, formula.preamble);
    assert.equal(loaded.font, "cm");
  } finally { f.restore(); }
});

test("PowerPoint replaces a selected formula only after the new image and source are saved", async () => {
  const f = fixture({ selected: true });
  try {
    const next = { ...formula, font: "times", size: 144, width: 300, height: 60 };
    await writeFormula(next, null, "old");
    assert.equal(f.shapes.length, 1);
    const insert = f.events.find(([event]) => event === "svg");
    assert.equal(insert[2].imageLeft, 150);
    assert.equal(insert[2].imageTop, 180);
    assert.equal(insert[2].imageWidth, 600);
    assert.equal(insert[2].imageHeight, 120);
    assert.equal(f.shapes[0].rotation, 10);
    const tagIndex = f.events.findIndex(([event]) => event === "tag");
    const deleteIndex = f.events.findIndex(([event]) => event === "delete");
    assert.ok(deleteIndex > tagIndex);
    assert.ok(f.events.slice(tagIndex, deleteIndex).some(([event]) => event === "sync"));
    const loaded = await readSelection();
    assert.equal(loaded.font, "times");
    assert.equal(loaded.size, 144);
  } finally { f.restore(); }
});

test("PowerPoint rejects stale selections and multiple slides before insertion", async () => {
  for (const options of [{}, { selected: true, slidesCount: 2 }]) {
    const f = fixture(options);
    try {
      await assert.rejects(writeFormula(formula, null, "old"));
      assert.equal(f.events.filter(([event]) => event === "svg").length, 0);
      assert.equal(f.shapes.length, 1);
    } finally { f.restore(); }
  }
});

test("PowerPoint insertion or source failures preserve the original formula", async () => {
  for (const options of [{ insertFails: true }, { metadataFails: true }]) {
    const f = fixture({ selected: true, ...options });
    try {
      await assert.rejects(writeFormula(formula, null, "old"));
      assert.equal(f.shapes.length, 1);
      assert.equal(f.shapes[0], f.old);
    } finally { f.restore(); }
  }
  const f = fixture({ selected: true, ambiguous: true });
  try {
    const result = await writeFormula(formula, null, "old");
    assert.match(result.warning, /已插入.*避免重复/);
    assert.ok(f.shapes.includes(f.old));
    assert.equal(f.events.filter(([event]) => event === "tag").length, 0);
  } finally { f.restore(); }
});

test("host routing keeps Word numbering separate and requires SVG support for PowerPoint", () => {
  const requirements = { isSetSupported: () => true };
  const word = adapterFor("Word", requirements);
  const ppt = adapterFor("PowerPoint", requirements);
  assert.equal(typeof word.updateEquationNumbers, "function");
  assert.equal(word.needsPng, true);
  assert.equal(word.maxSize, 36);
  assert.equal(ppt.updateEquationNumbers, undefined);
  assert.equal(ppt.needsPng, false);
  assert.equal(ppt.maxSize, 144);
  assert.equal(adapterFor("Excel", requirements), null);
  assert.throws(() => adapterFor("PowerPoint", { isSetSupported: (name) => name !== "ImageCoercion" }), /SVG/);
});
