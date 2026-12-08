// Theme and indexed colors turned into RGB.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Workbook, read, write } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";
import { OFFICE_THEME, tint } from "../src/color.js";

// Excel's color picker for the Office 2013-2022 theme: [theme index, tint, RGB shown].
const L80 = 0.7999816888943144, L60 = 0.5999938962981048, L40 = 0.3999755851924192, D25 = -0.249977111117893, D50 = -0.4999237037263;
const PALETTE: [number, number, string][] = [
  [4, L80, "D9E1F2"], [4, L60, "B4C6E7"], [4, L40, "8EA9DB"], [4, D25, "305496"], [4, D50, "203764"],
  [8, L80, "DDEBF7"], [8, L60, "BDD7EE"], [8, L40, "9BC2E6"], [8, D25, "2F75B5"], [8, D50, "1F4E78"],
  [3, L80, "D6DCE4"], [3, L60, "ACB9CA"], [3, L40, "8497B0"], [3, D25, "333F4F"], [3, D50, "222B35"],
  [0, -0.0499893185216834, "F2F2F2"], [0, -0.1499984740745262, "D9D9D9"], [0, D25, "BFBFBF"],
  [0, -0.3499862666707358, "A6A6A6"], [0, -0.499984740745262, "808080"],
  [1, 0.499984740745262, "808080"], [1, 0.34998626667073579, "595959"], [1, 0.249977111117893, "404040"], [1, 0.14999847407452621, "262626"],
  [5, L80, "FCE4D6"], [5, L60, "F8CBAD"], [5, L40, "F4B084"], [5, D25, "C65911"], [5, D50, "833C0C"],
  [9, L80, "E2EFDA"], [9, L60, "C6E0B4"], [9, L40, "A9D08E"], [9, D25, "548235"], [9, D50, "375623"],
  [7, L80, "FFF2CC"], [7, L60, "FFE699"], [7, L40, "FFD966"], [7, D25, "BF8F00"], [7, D50, "806000"],
  [2, -0.0999786370433668, "D0CECE"], [2, D25, "AEAAAA"], [2, -0.499984740745262, "757171"], [2, -0.749992370372631, "3A3838"],
];

test("tints match Excel's palette", () => {
  for (const [i, t, rgb] of PALETTE) assert.equal(tint(OFFICE_THEME[i], t), rgb, `theme ${i} tint ${t}`);
  assert.equal(tint("123456", 1), "FFFFFF");
  assert.equal(tint("123456", -1), "000000");
  assert.equal(tint("808080", 0), "808080");
});

test("resolveColor with the default palette", () => {
  const wb = new Workbook();
  assert.equal(wb.resolveColor({ theme: 4 }), "FF4472C4");
  assert.equal(wb.resolveColor({ theme: 4, tint: L80 }), "FFD9E1F2");
  assert.equal(wb.resolveColor({ theme: 1 }), "FF000000", "theme 1 is dark 1");
  assert.equal(wb.resolveColor({ theme: 0 }), "FFFFFFFF", "theme 0 is light 1");
  assert.equal(wb.resolveColor({ theme: 12 }), undefined);
  assert.equal(wb.resolveColor({ rgb: "80ff0000" }), "FFFF0000", "alpha is ignored, as Excel does");
  assert.equal(wb.resolveColor({ rgb: "FF4472C4", tint: L80 }), "FFD9E1F2", "tint applies to rgb too");
  assert.equal(wb.resolveColor({ indexed: 2 }), "FFFF0000");
  assert.equal(wb.resolveColor({ indexed: 22 }), "FFC0C0C0");
  assert.equal(wb.resolveColor({ indexed: 63 }), "FF333333");
  assert.equal(wb.resolveColor({ indexed: 64 }), undefined, "system foreground");
  assert.equal(wb.resolveColor({ auto: true }), undefined);
  assert.equal(wb.resolveColor(undefined), undefined);
});

const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Mine"><a:themeElements><a:clrScheme name="Mine">
<a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FEFEFE"/></a:lt1>
<a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="eeeeee"/></a:lt2>
<a:accent1><a:srgbClr val="FF0000"/></a:accent1><a:accent2><a:srgbClr val="00FF00"/></a:accent2>
<a:accent3><a:srgbClr val="0000FF"/></a:accent3><a:accent4><a:srgbClr val="FFFF00"/></a:accent4>
<a:accent5><a:srgbClr val="FF00FF"/></a:accent5><a:accent6><a:schemeClr val="bad"/></a:accent6>
<a:hlink><a:srgbClr val="0000AA"/></a:hlink><a:folHlink><a:srgbClr val="AA00AA"/></a:folHlink>
</a:clrScheme></a:themeElements></a:theme>`;

test("a file's own theme and indexed palette", async () => {
  const dec = new TextDecoder(), enc = new TextEncoder();
  const base = new Workbook();
  base.addSheet().set("A1", 1);
  const files = await readZip(await write(base));
  files.set("xl/theme/theme1.xml", enc.encode(THEME));
  const rels = dec.decode(files.get("xl/_rels/workbook.xml.rels")!);
  files.set("xl/_rels/workbook.xml.rels", enc.encode(rels.replace("</Relationships>",
    `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>`)));
  const ct = dec.decode(files.get("[Content_Types].xml")!);
  files.set("[Content_Types].xml", enc.encode(ct.replace("</Types>",
    `<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`)));
  const st = dec.decode(files.get("xl/styles.xml")!);
  assert.match(st, /<\/cellStyles>/);
  files.set("xl/styles.xml", enc.encode(st.replace("</cellStyles>",
    `</cellStyles><colors><indexedColors><rgbColor rgb="FF010203"/><rgbColor rgb="zz"/><rgbColor rgb="040506"/></indexedColors></colors>`)));
  const bytes = await writeZip([...files].map(([name, data]) => ({ name, data })));

  for (const wb of [await read(bytes), await read(await write(await read(bytes)))]) {
    assert.equal(wb.resolveColor({ theme: 0 }), "FFFEFEFE", "sysClr uses lastClr");
    assert.equal(wb.resolveColor({ theme: 1 }), "FF111111");
    assert.equal(wb.resolveColor({ theme: 2 }), "FFEEEEEE", "lower case accepted");
    assert.equal(wb.resolveColor({ theme: 3 }), "FF222222");
    assert.equal(wb.resolveColor({ theme: 4 }), "FFFF0000");
    assert.equal(wb.resolveColor({ theme: 9 }), "FF70AD47", "unusable entry falls back to Office");
    assert.equal(wb.resolveColor({ theme: 11 }), "FFAA00AA");
    assert.equal(wb.resolveColor({ indexed: 0 }), "FF010203");
    assert.equal(wb.resolveColor({ indexed: 1 }), "FFFFFFFF", "bad entry falls back to the default palette");
    assert.equal(wb.resolveColor({ indexed: 2 }), "FF040506");
    assert.equal(wb.resolveColor({ indexed: 3 }), "FF00FF00", "past the file's list: default palette");
  }
});
