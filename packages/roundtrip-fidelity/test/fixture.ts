import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import { strToU8, zipSync } from "fflate";

const presentation =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const relationship =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationship =
  "http://schemas.openxmlformats.org/package/2006/relationships";

export const manifest = {
  case: "Native structures",
  size: { width: 2, height: 2 },
  pages: [1, 2],
  referenceEngine: { name: "PowerPoint", version: "1", note: "Slide.Export" },
  groups: { copy: { name: "Copy", version: "1", note: "Save as PPTX" } },
};

export function fixtureParts(): Record<string, string> {
  const kinds = [
    ["presentation", "presentation.main", "deck.xml"],
    ["slide", "slide", "slides/a.xml"],
    ["slide", "slide", "slides/b.xml"],
    ["slideMaster", "slideMaster", "masters/a.xml"],
    ["slideLayout", "slideLayout", "layouts/a.xml"],
    ["chart", "chart", "charts/a.xml"],
  ];
  const rels = (children: string) =>
    `<Relationships xmlns="${packageRelationship}">${children}</Relationships>`;
  const rel = (id: string, kind: string, target: string) =>
    `<Relationship Id="${id}" Type="${relationship}/${kind}" Target="${target}"/>`;
  const slide = (children: string) =>
    `<p:sld xmlns:p="${presentation}" xmlns:d="${drawing}"
        xmlns:x="http://schemas.microsoft.com/office/powerpoint/2015/09/main"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
       ${children}
     </p:sld>`;
  return {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="png" ContentType="image/png"/>
      ${kinds
        .map(
          ([kind, type, name]) =>
            `<Override PartName="/pkg/${name}" ContentType="application/vnd.openxmlformats-officedocument.${kind === "chart" ? "drawingml" : "presentationml"}.${type}+xml"/>`,
        )
        .join("")}
    </Types>`,
    "_rels/.rels": rels(rel("r1", "officeDocument", "pkg/deck.xml")),
    "pkg/deck.xml": `<p:presentation xmlns:p="${presentation}" xmlns:r="${relationship}" xmlns:d="${drawing}">
      <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="r3"/></p:sldMasterIdLst>
      <p:sldIdLst><p:sldId id="256" r:id="r1"/><p:sldId id="257" r:id="r2"/></p:sldIdLst>
      <p:defaultTextStyle><d:defPPr><d:defRPr><d:latin typeface="Fixture Latin"/></d:defRPr></d:defPPr></p:defaultTextStyle>
    </p:presentation>`,
    "pkg/_rels/deck.xml.rels": rels(
      rel("r1", "slide", "slides/a.xml") +
        rel("r2", "slide", "slides/b.xml") +
        rel("r3", "slideMaster", "masters/a.xml"),
    ),
    "pkg/masters/a.xml": `<p:sldMaster xmlns:p="${presentation}"/>`,
    "pkg/layouts/a.xml": `<p:sldLayout xmlns:p="${presentation}"/>`,
    "pkg/slides/a.xml": slide(
      `<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="!!Item"/></p:nvSpPr><p:spPr><d:xfrm><d:off x="0" y="0"/><d:ext cx="127000" cy="127000"/></d:xfrm></p:spPr><p:txBody>
        <d:p><d:r><d:t> Hello</d:t></d:r><d:r><d:t>   &amp; world </d:t></d:r></d:p>
        <d:p><d:r><d:t>  </d:t></d:r></d:p>
      </p:txBody></p:sp><p:graphicFrame><d:graphic><d:graphicData><d:tbl><d:tr>
        <d:tc><d:txBody><d:p><d:r><d:t>Cell</d:t></d:r></d:p></d:txBody></d:tc><d:tc/>
      </d:tr></d:tbl></d:graphicData></d:graphic></p:graphicFrame></p:spTree></p:cSld>
      <p:timing><p:tnLst>
        <p:par><p:cTn id="1" nodeType="clickEffect"/></p:par>
        <p:par><p:cTn id="2" nodeType="clickPar"><p:childTnLst>
          <p:par><p:cTn id="3" nodeType="clickEffect"/></p:par>
        </p:childTnLst></p:cTn></p:par>
        <p:par><p:cTn id="4" nodeType="clickPar"/></p:par>
      </p:tnLst></p:timing>`,
    ),
    "pkg/slides/b.xml": slide(`<p:cSld><p:spTree>
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="!!Item"/></p:nvSpPr><p:spPr><d:xfrm><d:off x="0" y="0"/><d:ext cx="127000" cy="127000"/></d:xfrm></p:spPr><p:txBody>
        <d:p><d:r><d:t>Cell</d:t></d:r></d:p></p:txBody></p:sp>
      </p:spTree></p:cSld><mc:AlternateContent>
        <mc:Choice Requires="x"><p:transition><x:morph option="byObject"/></p:transition></mc:Choice>
        <mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback>
      </mc:AlternateContent>`),
    "pkg/slides/_rels/a.xml.rels": rels(
      rel("r1", "slideLayout", "../layouts/a.xml") +
        rel("r2", "chart", "/pkg/charts/a.xml") +
        `<Relationship Id="r3" Type="${relationship}/hyperlink" Target="https://example.com" TargetMode="External"/>`,
    ),
    "pkg/charts/a.xml": `<c:chartSpace xmlns:c="${chart}"><c:chart>
      <c:plotArea><c:barChart><c:ser/><c:ser/></c:barChart></c:plotArea>
    </c:chart></c:chartSpace>`,
  };
}

export function zipParts(
  parts: Record<string, string | Uint8Array> = fixtureParts(),
): Uint8Array {
  return zipSync(
    Object.fromEntries(
      Object.entries(parts).map(([name, data]) => [
        name,
        typeof data === "string" ? strToU8(data) : data,
      ]),
    ),
    { level: 0 },
  );
}

export async function put(
  root: string,
  relative: string,
  bytes: string | Uint8Array,
) {
  const file = path.join(root, relative);
  await mkdir(path.dirname(file), { recursive: true });
  await writeFile(file, bytes);
}
