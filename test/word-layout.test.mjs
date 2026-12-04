import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import test from "node:test";
import { formulaOoxml, updateEquationNumbers, writeFormula } from "../web/word.mjs";

const formula = {
  source: "\\frac{x+1}{2}", preamble: "", font: "cm", style: "display",
  size: 12, width: 420, height: 30, depth: 8, svg: '<svg xmlns="http://www.w3.org/2000/svg"/>',
};
const title = "Easy LaTeX|2|old-equation|cm|display|12";

function xpath(xml, expression) {
  return execFileSync("/usr/bin/xmllint", ["--xpath", expression, "-"], {
    input: xml, encoding: "utf8",
  }).trim();
}

test("display equations contain a centered vector image and one native SEQ field in a 1×3 table", () => {
  const xml = formulaOoxml(formula, "YQ==", "new-equation");
  assert.equal(xpath(xml, 'count(//*[local-name()="tbl"])'), "1");
  assert.equal(xpath(xml, 'count(//*[local-name()="tr"])'), "1");
  assert.equal(xpath(xml, 'count(//*[local-name()="tc"])'), "3");
  // A nonempty separator is required: Word otherwise merges successive tables.
  assert.equal(xpath(xml, 'string(//*[local-name()="body"]/*[1]/*[local-name()="r"]/*[local-name()="t"])'), "");
  assert.equal(xpath(xml, 'string-length(//*[local-name()="body"]/*[1]/*[local-name()="r"]/*[local-name()="t"])'), "1");
  const cells = '//*[local-name()="tc"]';
  assert.equal(xpath(xml, 'count(' + cells + '[1]//*[local-name()="drawing"])'), "0");
  assert.equal(xpath(xml, 'count(' + cells + '[2]//*[local-name()="drawing"])'), "1");
  assert.equal(xpath(xml, 'string(' + cells + '[2]//*[local-name()="jc"]/@*[local-name()="val"])'), "center");
  assert.equal(xpath(xml, 'string(' + cells + '[3]//*[local-name()="jc"]/@*[local-name()="val"])'), "right");
  assert.equal(xpath(xml, 'string(' + cells + '[3]//*[local-name()="fldSimple"]/@*[local-name()="instr"])').trim(),
    "SEQ Equation \\* ARABIC \\* MERGEFORMAT");
  assert.equal(xpath(xml, 'count(' + cells + '[3]//*[local-name()="fldSimple"])'), "1");
  assert.equal(xpath(xml, 'count(//*[local-name()="tblBorders"]/*[@*[local-name()="val"]="nil"])'), "6");
  assert.equal(xpath(xml, 'string(' + cells + '[1]/*[local-name()="tcPr"]/*[local-name()="tcW"]/@*[local-name()="w"])'),
    xpath(xml, 'string(' + cells + '[3]/*[local-name()="tcPr"]/*[local-name()="tcW"]/@*[local-name()="w"])'));
  assert.match(xml, /<asvg:svgBlip/);
  assert.doesNotMatch(xml, /w:position/);
});

test("inline, raw and image-only replacements retain the image format without adding numbering", () => {
  for (const style of ["inline", "raw"]) {
    const xml = formulaOoxml({ ...formula, style }, "YQ==", "new-equation");
    assert.equal(xpath(xml, 'count(//*[local-name()="tbl"])'), "0");
    assert.equal(xpath(xml, 'count(//*[local-name()="fldSimple"])'), "0");
    assert.equal(xpath(xml, 'count(//*[local-name()="drawing"])'), "1");
  }
  const xml = formulaOoxml(formula, "YQ==", "new-equation", false);
  assert.equal(xpath(xml, 'count(//*[local-name()="tbl"])'), "0");
});

function wordFixture({ managed = false, selected = true, resizeFails = false, numberFails = false } = {}) {
  const events = [];
  const picture = {
    altTextTitle: title,
    altTextDescription: 'LaTeX: ' + JSON.stringify({ source: "x", preamble: "" }),
    getRange: () => range,
  };
  const numbers = [
    { code: " SEQ Equation \\* ARABIC ", locked: false },
    { code: ' SEQ "Equation" \\* ARABIC ', locked: false },
    { code: " SEQ Equation \\* ARABIC ", locked: true },
    { code: " SEQ Figure \\* ARABIC ", locked: false },
  ].map((field, index) => ({
    get parentTableOrNullObject() {
      return { ...table, getCell(row, column) {
        assert.deepEqual([row, column], [0, 2]);
        return { body: { font: { set name(value) { events.push(["number-font", index, value]); } } } };
      } };
    },
    ...field, updateResult() {
      events.push(["field", index]);
      if (numberFails) throw new Error("field refresh failed");
    },
  }));
  const table = {
    isNullObject: !managed, rowCount: 1, load() {},
    getRange(location) {
      events.push(["table-range", location]);
      return {
        ...range,
        getOoxml: () => ({ value: "<fixture/>" }),
        insertOoxml: (xml) => insert("table-" + (location ?? "Whole"), xml),
      };
    },
    getCell(row, column) {
      assert.deepEqual([row, column], [0, 1]);
      return { width: 280, load() {
        if (resizeFails) throw new Error("sizing unavailable");
      }, body: { inlinePictures: { getFirst: () => picture } } };
    },
  };
  const fields = { items: numbers, load() {} };
  function insert(target, xml) {
    events.push(["insert", target, xml]);
    return {
      select(mode) { events.push(["select", mode]); },
      tables: { getFirst: () => table },
    };
  }
  const range = {
    parentTableOrNullObject: table,
    getRange: () => range,
    inlinePictures: { items: selected ? [picture] : [], load() {} },
    insertOoxml: (xml) => insert("picture-or-caret", xml),
  };
  const context = {
    document: { getSelection: () => range, body: { getRange: () => ({ fields }) } },
    async sync() {},
  };
  const previous = { Word: globalThis.Word, Office: globalThis.Office, DOMParser: globalThis.DOMParser };
  globalThis.Word = { run: (callback) => callback(context) };
  globalThis.Office = { context: { requirements: { isSetSupported: () => true } } };
  // getOoxml's parsed DOM describes the owning table, independently of its picture.
  globalThis.DOMParser = class {
    parseFromString() {
      return { getElementsByTagNameNS: () => [{
        children: [{ localName: "tblPr", children: [{
          localName: "tblCaption", getAttributeNS: () => "Easy LaTeX numbered equation",
        }] }],
      }] };
    }
  };
  return { events, picture, numbers, restore() { Object.assign(globalThis, previous); } };
}

test("editing a display formula preserves its table and SEQ field and fits the image", async () => {
  const fixture = wordFixture({ managed: true });
  try {
    await writeFormula(formula, "YQ==", title);
    const inserted = fixture.events.filter(([event]) => event === "insert");
    assert.equal(inserted.length, 1);
    assert.equal(xpath(inserted[0][2], 'count(//*[local-name()="tbl"])'), "0");
    assert.equal(fixture.picture.width, 272);
    assert.equal(fixture.picture.height, 30 * 272 / 420);
    assert.deepEqual(fixture.events.filter(([event]) => event === "field"), [["field", 0], ["field", 1]]);
  } finally { fixture.restore(); }
});

test("legacy images gain a table and converting a managed formula to inline removes the table", async () => {
  for (const managed of [false, true]) {
    const fixture = wordFixture({ managed });
    try {
      await writeFormula({ ...formula, style: managed ? "inline" : "display" }, "YQ==", title);
      const [, target, xml] = fixture.events.find(([event]) => event === "insert");
      assert.equal(xpath(xml, 'count(//*[local-name()="tbl"])'), managed ? "0" : "1");
      assert.equal(target, managed ? "table-Whole" : "picture-or-caret");
    } finally { fixture.restore(); }
  }
});

test("a new display formula inside an existing equation goes after its table", async () => {
  const fixture = wordFixture({ managed: true });
  try {
    await writeFormula(formula, "YQ==", null);
    const [, target, xml] = fixture.events.find(([event]) => event === "insert");
    assert.equal(target, "table-After");
    assert.equal(xpath(xml, 'count(//*[local-name()="tbl"])'), "1");
  } finally { fixture.restore(); }
});

test("a stale edit selection performs no insertion", async () => {
  const fixture = wordFixture({ selected: false });
  try {
    await assert.rejects(writeFormula(formula, "YQ==", title), /重新选中/);
    assert.equal(fixture.events.filter(([event]) => event === "insert").length, 0);
  } finally { fixture.restore(); }
});

test("resizing failures still refresh fields and refresh failures report a completed insertion", async () => {
  const sizing = wordFixture({ resizeFails: true });
  try {
    const result = await writeFormula(formula, "YQ==", null);
    assert.match(result.warning, /尺寸/);
    assert.equal(sizing.events.filter(([event]) => event === "field").length, 2);
  } finally { sizing.restore(); }
  const numbering = wordFixture({ numberFails: true });
  try {
    const result = await writeFormula(formula, "YQ==", null);
    assert.match(result.warning, /已写入.*编号/);
    assert.equal(numbering.events.filter(([event]) => event === "insert").length, 1);
  } finally { numbering.restore(); }
});

test("manual refresh updates only unlocked Equation sequence fields", async () => {
  const fixture = wordFixture();
  try {
    await updateEquationNumbers();
    assert.deepEqual(fixture.events.filter(([event]) => event === "field"), [["field", 0], ["field", 1]]);
    assert.equal(fixture.events.filter(([event]) => event === "insert").length, 0);
  } finally { fixture.restore(); }
});

test("refresh repairs existing numbered tables after field updates and preserves their font on later updates", async () => {
  const fixture = wordFixture({ managed: true });
  try {
    await updateEquationNumbers();
    assert.deepEqual(fixture.events.filter(([event]) => event === "number-font"), [
      ["number-font", 0, "Times New Roman"], ["number-font", 1, "Times New Roman"],
    ]);
    const lastUpdate = fixture.events.findLastIndex(([event]) => event === "field");
    assert.ok(fixture.events.findIndex(([event]) => event === "number-font") > lastUpdate);
    for (const index of [0, 1]) assert.match(fixture.numbers[index].code, /\\\* MERGEFORMAT/);
    for (const index of [2, 3]) assert.doesNotMatch(fixture.numbers[index].code, /MERGEFORMAT/);
    await updateEquationNumbers();
    assert.equal(fixture.numbers[0].code.match(/MERGEFORMAT/g).length, 1);
  } finally { fixture.restore(); }
});
