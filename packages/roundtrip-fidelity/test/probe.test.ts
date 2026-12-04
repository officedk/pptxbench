import assert from "node:assert/strict";
import { test } from "node:test";

import {
  matchFontSelections,
  matchShapeGeometry,
  probeOoxml,
} from "@pptxbench/core";

import { fixtureParts, zipParts } from "./fixture.ts";

const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
const c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships =
  "http://schemas.openxmlformats.org/package/2006/relationships";

function styledArchive(eastAsianSlot: string, reordered = false) {
  const parts = fixtureParts();
  parts["[Content_Types].xml"] = parts["[Content_Types].xml"]!.replace(
    "</Types>",
    '<Override PartName="/pkg/themes/theme.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
  );
  parts["pkg/layouts/_rels/a.xml.rels"] =
    `<Relationships xmlns="${relationships}">
    <Relationship Id="master" Type="${r}/slideMaster" Target="../masters/a.xml"/>
  </Relationships>`;
  parts["pkg/masters/_rels/a.xml.rels"] =
    `<Relationships xmlns="${relationships}">
    <Relationship Id="theme" Type="${r}/theme" Target="../themes/theme.xml"/>
  </Relationships>`;
  parts["pkg/themes/theme.xml"] =
    `<a:theme xmlns:a="${a}"><a:themeElements><a:fontScheme name="Fixture">
    <a:majorFont><a:latin typeface="Primary Latin"/><a:ea typeface=""/><a:cs typeface=""/>
      <a:font script="Hans" typeface="Primary Chinese"/>
      <a:font script="Hant" typeface="Primary Traditional Chinese"/>
      <a:font script="Jpan" typeface="Primary Japanese"/>
      <a:font script="Arab" typeface="Primary Arabic"/>
      <a:font script="Hebr" typeface="Primary Hebrew"/>
    </a:majorFont>
    <a:minorFont><a:latin typeface="Secondary Latin"/><a:ea typeface="Secondary East Asian"/>
      <a:cs typeface="Secondary Complex"/>
    </a:minorFont>
  </a:fontScheme></a:themeElements></a:theme>`;

  parts["[Content_Types].xml"] = parts["[Content_Types].xml"]!.replace(
    "</Types>",
    `<Override PartName="/pkg/themes/layout.xml" ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/>
     <Override PartName="/pkg/themes/slide.xml" ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/></Types>`,
  );
  parts["pkg/layouts/_rels/a.xml.rels"] = parts[
    "pkg/layouts/_rels/a.xml.rels"
  ]!.replace(
    "</Relationships>",
    `<Relationship Id="override" Type="${r}/themeOverride" Target="../themes/layout.xml"/></Relationships>`,
  );
  parts["pkg/slides/_rels/a.xml.rels"] = parts[
    "pkg/slides/_rels/a.xml.rels"
  ]!.replace(
    "</Relationships>",
    `<Relationship Id="override" Type="${r}/themeOverride" Target="../themes/slide.xml"/></Relationships>`,
  );
  parts["pkg/themes/layout.xml"] = parts["pkg/themes/theme.xml"]!.replace(
    "<a:theme xmlns:a",
    "<a:themeOverride xmlns:a",
  )
    .replace("<a:themeElements>", "")
    .replace("</a:themeElements></a:theme>", "</a:themeOverride>");
  parts["pkg/themes/theme.xml"] = parts["pkg/themes/theme.xml"]!.replace(
    "Primary Latin",
    "Master Theme Latin",
  );
  parts["pkg/themes/slide.xml"] =
    `<a:themeOverride xmlns:a="${a}"><a:clrScheme name="Slide"/></a:themeOverride>`;
  parts["pkg/deck.xml"] = parts["pkg/deck.xml"]!.replace(
    "Fixture Latin",
    "Presentation Latin",
  );
  parts["pkg/masters/a.xml"] = `<p:sldMaster xmlns:p="${p}" xmlns:a="${a}">
    <p:cSld><p:spTree><p:sp>
      <p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:lstStyle><a:lvl2pPr><a:defRPr><a:latin typeface="Master Placeholder"/>
      </a:defRPr></a:lvl2pPr></a:lstStyle></p:txBody>
    </p:sp></p:spTree></p:cSld>
    <p:txStyles><p:titleStyle><a:lvl2pPr><a:defRPr><a:cs typeface="+mj-cs"/>
    </a:defRPr></a:lvl2pPr></p:titleStyle></p:txStyles>
  </p:sldMaster>`;
  parts["pkg/layouts/a.xml"] = `<p:sldLayout xmlns:p="${p}" xmlns:a="${a}">
    <p:cSld><p:spTree><p:sp>
      <p:nvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:lstStyle>
        <a:lvl1pPr><a:defRPr><a:latin typeface="+mj-lt"/>
        <a:ea typeface="${eastAsianSlot}"/></a:defRPr></a:lvl1pPr>
      </a:lstStyle></p:txBody>
    </p:sp></p:spTree></p:cSld>
  </p:sldLayout>`;
  parts["pkg/slides/a.xml"] =
    `<p:sld xmlns:p="${p}" xmlns:a="${a}"><p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
      <p:txBody>
        <a:lstStyle><a:lvl2pPr><a:defRPr><a:ea typeface="Shape East Asian"/>
        </a:defRPr></a:lvl2pPr></a:lstStyle>
        <a:p><a:r><a:t>A2中</a:t></a:r><a:r><a:rPr lang="ja-JP"/><a:t>漢字かなコーヒー</a:t></a:r>
          <a:r><a:rPr lang="en-US" altLang="zh-TW"/><a:t>漢字</a:t></a:r>
          <a:r><a:t> ..、！ </a:t></a:r></a:p>
        <a:p><a:pPr lvl="1"/><a:r><a:t>B中ا</a:t></a:r><a:r><a:t>א</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1"><a:defRPr><a:ea typeface="Paragraph East Asian"/>
        </a:defRPr></a:pPr><a:r><a:rPr><a:latin typeface="Run Latin"/></a:rPr><a:t>A中</a:t></a:r></a:p>
      </p:txBody>
    </p:sp>
    <p:sp><p:txBody><a:p><a:fld id="field"><a:t>Cell 2</a:t></a:fld></a:p></p:txBody></p:sp>
    <p:graphicFrame xmlns:c="${c}" xmlns:r="${r}"><a:graphic><a:graphicData uri="${c}">
      <c:chart r:id="r2"/>
    </a:graphicData></a:graphic></p:graphicFrame>
  </p:spTree></p:cSld></p:sld>`;
  parts["pkg/charts/a.xml"] =
    `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr><a:latin typeface="Chart Latin"/>
      </a:rPr><a:t>Rate 中</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea><c:barChart><c:ser><c:tx><c:v>Series label</c:v></c:tx></c:ser></c:barChart></c:plotArea>
  </c:chart></c:chartSpace>`;
  parts["pkg/slides/b.xml"] = parts["pkg/slides/b.xml"]!.replace(
    "<d:r><d:t>Cell</d:t></d:r>",
    '<d:r><d:rPr><d:latin typeface="Second Slide"/></d:rPr><d:t>Cell</d:t></d:r>',
  );
  if (reordered) {
    parts["pkg/slides/a.xml"] = parts["pkg/slides/a.xml"]!.replace(
      '<a:r><a:t>A2中</a:t></a:r><a:r><a:rPr lang="ja-JP"/><a:t>漢字かなコーヒー</a:t></a:r>',
      '<a:r><a:rPr lang="ja-JP"/><a:t>漢字かなコーヒー</a:t></a:r><a:r><a:t>A2</a:t></a:r><a:r><a:t>中</a:t></a:r>',
    );
  }
  return zipParts(parts);
}

void test("resolves the actual scripts of text runs through the theme and placeholder styles", async () => {
  const source = await probeOoxml(styledArchive("+mj-ea"));
  const copy = await probeOoxml(styledArchive("+mj-ea", true));
  const changed = await probeOoxml(styledArchive("+mn-ea"));
  assert.equal(source.integrity.complete, true);
  assert.ok(source.slideDetails && copy.slideDetails && changed.slideDetails);
  assert.deepEqual(source.slideDetails[0]?.fonts, [
    { script: "latin", family: "Primary Latin" },
    { script: "ea", family: "Primary Chinese" },
    { script: "ea", family: "Primary Japanese" },
    { script: "ea", family: "Primary Traditional Chinese" },
    { script: "latin", family: "Master Placeholder" },
    { script: "ea", family: "Shape East Asian" },
    { script: "cs", family: "Primary Arabic" },
    { script: "cs", family: "Primary Hebrew" },
    { script: "latin", family: "Run Latin" },
    { script: "ea", family: "Paragraph East Asian" },
    { script: "latin", family: "Presentation Latin" },
    { script: "latin", family: "Chart Latin" },
    { script: "ea", family: "Secondary East Asian" },
  ]);
  assert.deepEqual(
    matchFontSelections(source.slideDetails, copy.slideDetails),
    {
      matched: 14,
      original: 14,
      rate: 1,
    },
  );
  assert.deepEqual(
    matchFontSelections(source.slideDetails, changed.slideDetails),
    {
      matched: 11,
      original: 14,
      rate: 11 / 14,
    },
  );
});

function geometryArchive(rebuilt: boolean) {
  const parts = fixtureParts();
  const xfrm = (x: number, y: number, cx: number, cy: number) =>
    `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
  const shape = (
    id: string,
    properties: string,
    transform = "",
    text = "",
    name = "",
  ) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:nvPr>${properties}</p:nvPr></p:nvSpPr>
      <p:spPr>${transform}</p:spPr>
      <p:txBody><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
  const layoutShapes = [
    shape("1", '<p:ph type="title"/>', xfrm(50800, 12700, 127000, 127000)),
    shape("2", '<p:ph type="body" idx="1"/>'),
    shape("3", '<p:ph type="body" idx="2"/>', xfrm(63500, 0, 127000, 127000)),
  ].join("");
  parts["pkg/layouts/a.xml"] = `<p:sldLayout xmlns:p="${p}" xmlns:a="${a}">
    <p:cSld><p:spTree>${layoutShapes}</p:spTree></p:cSld></p:sldLayout>`;
  parts["pkg/layouts/_rels/a.xml.rels"] =
    `<Relationships xmlns="${relationships}">
    <Relationship Id="master" Type="${r}/slideMaster" Target="../masters/a.xml"/>
  </Relationships>`;
  parts["pkg/masters/a.xml"] =
    `<p:sldMaster xmlns:p="${p}" xmlns:a="${a}"><p:cSld><p:spTree>
    ${shape("1", '<p:ph type="title"/>', xfrm(127000, 0, 127000, 127000))}
    ${shape("2", '<p:ph type="body" idx="9"/>', xfrm(254000, 0, 63500, 63500))}
    </p:spTree></p:cSld></p:sldMaster>`;

  const childFrame = rebuilt
    ? xfrm(165100, 304800, 127000, 50800)
    : xfrm(25400, 50800, 63500, 25400);
  const group = `<p:grpSp><p:grpSpPr><a:xfrm><a:off x="127000" y="254000"/>
    <a:ext cx="508000" cy="254000"/>
    <a:chOff x="${rebuilt ? "127000" : "12700"}" y="${rebuilt ? "254000" : "25400"}"/>
    <a:chExt cx="${rebuilt ? "508000" : "254000"}" cy="${rebuilt ? "254000" : "127000"}"/>
    </a:xfrm></p:grpSpPr>
    ${shape("5", "", childFrame, "", "!!child")}</p:grpSp>`;
  const zeroHeight = shape("6", "", xfrm(0, 0, 1000, 0), "");
  const title = shape("1", '<p:ph type="title"/>');
  const masterBody = shape(
    "2",
    '<p:ph type="body" idx="1"/>',
    rebuilt ? xfrm(254000, 25400, 63500, 63500) : "",
  );
  const localBody = shape(
    "3",
    '<p:ph type="body" idx="2"/>',
    xfrm(0, 0, 127000, 127000),
  );
  const text = shape(
    "4",
    "",
    xfrm(381000, 0, 127000, 127000),
    rebuilt ? "Editable text" : " Editable  text ",
  );
  const shapes = rebuilt
    ? [text, masterBody, group, title, localBody]
    : [title, zeroHeight, localBody, text, masterBody, group];
  parts["pkg/slides/a.xml"] =
    `<p:sld xmlns:p="${p}" xmlns:a="${a}"><p:cSld><p:spTree>
    ${shapes.join("")}</p:spTree></p:cSld></p:sld>`;
  return zipParts(parts);
}

void test("compares effective page geometry through placeholder inheritance and group coordinates", async () => {
  const source = await probeOoxml(geometryArchive(false));
  const rebuilt = await probeOoxml(geometryArchive(true));
  assert.ok(source.slideDetails && rebuilt.slideDetails);
  assert.deepEqual(
    matchShapeGeometry(source.slideDetails, source.slideDetails),
    {
      withinTolerance: 8,
      original: 8,
      rate: 1,
      maxDeviationPt: 0,
    },
  );
  assert.deepEqual(
    matchShapeGeometry(source.slideDetails, rebuilt.slideDetails),
    {
      withinTolerance: 6,
      original: 8,
      rate: 6 / 8,
      maxDeviationPt: 2,
    },
  );
});
