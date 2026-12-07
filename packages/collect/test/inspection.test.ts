import assert from "node:assert/strict";
import { test } from "node:test";

import { strToU8, zipSync } from "fflate";

import { verifyImages } from "../scripts/inspection.ts";

const presentation =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const documentRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationships =
  "http://schemas.openxmlformats.org/package/2006/relationships";

type Picture = {
  embed?: string;
  target?: string;
  external?: boolean;
  media?: Uint8Array | null;
  cx?: number;
  cy?: number;
  descr?: string;
};

const png = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4//8/AAX+Av4N70a4AAAAAElFTkSuQmCC",
  "base64",
);

function slideXml(picture: Picture): string {
  const descriptions =
    picture.descr === undefined ? "" : ` descr="${picture.descr}"`;
  return `<p:sld xmlns:p="${presentation}" xmlns:a="${drawing}" xmlns:r="${documentRelationships}">
    <p:cSld><p:spTree>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="2" name="Picture"${descriptions}/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="${picture.embed ?? "rId2"}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${picture.cx ?? 914400}" cy="${picture.cy ?? 914400}"/></a:xfrm></p:spPr>
      </p:pic>
    </p:spTree></p:cSld>
  </p:sld>`;
}

/** Build one slide per picture; an entry without a picture yields an empty slide. */
function deck(pictures: readonly (Picture | undefined)[]): Uint8Array {
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Default Extension="png" ContentType="image/png"/>
        <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
      </Types>`,
    ),
    "_rels/.rels": strToU8(
      `<Relationships xmlns="${packageRelationships}">
        <Relationship Id="rId1" Type="${documentRelationships}/officeDocument" Target="ppt/presentation.xml"/>
      </Relationships>`,
    ),
    "ppt/presentation.xml": strToU8(
      `<p:presentation xmlns:p="${presentation}" xmlns:r="${documentRelationships}">
        <p:sldIdLst>${pictures
          .map(
            (_, index) =>
              `<p:sldId id="${256 + index}" r:id="rId${index + 1}"/>`,
          )
          .join("")}</p:sldIdLst>
      </p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": strToU8(
      `<Relationships xmlns="${packageRelationships}">${pictures
        .map(
          (_, index) =>
            `<Relationship Id="rId${index + 1}" Type="${documentRelationships}/slide" Target="slides/slide${index + 1}.xml"/>`,
        )
        .join("")}</Relationships>`,
    ),
  };
  pictures.forEach((picture, index) => {
    const slide = index + 1;
    files[`ppt/slides/slide${slide}.xml`] = strToU8(
      picture ? slideXml(picture) : `<p:sld xmlns:p="${presentation}"/>`,
    );
    files[`ppt/slides/_rels/slide${slide}.xml.rels`] = strToU8(
      `<Relationships xmlns="${packageRelationships}">
        <Relationship Id="rId2" Type="${documentRelationships}/image" Target="${picture?.target ?? `../media/image${slide}.png`}"${picture?.external ? ' TargetMode="External"' : ""}/>
      </Relationships>`,
    );
    if (picture && picture.media !== null)
      files[`ppt/media/image${slide}.png`] = picture.media ?? png;
  });
  return zipSync(files);
}

void test("accepts a picture without alternative text when its media relationship and extent are valid", async () => {
  await verifyImages(deck([{ embed: "rId2" }]), [
    { number: 1, withImage: true },
  ]);
});

void test("rejects a picture whose media part is missing", async () => {
  await assert.rejects(
    verifyImages(deck([{ media: null }]), [{ number: 1, withImage: true }]),
    /media part/u,
  );
});

void test("rejects a picture whose embed relationship is absent", async () => {
  await assert.rejects(
    verifyImages(deck([{ embed: "rId9" }]), [{ number: 1, withImage: true }]),
    /relationship/u,
  );
});

void test("rejects a picture with a zero-width extent", async () => {
  await assert.rejects(
    verifyImages(deck([{ cx: 0 }]), [{ number: 1, withImage: true }]),
    /extent/u,
  );
});

void test("rejects a picture with a zero-height extent", async () => {
  await assert.rejects(
    verifyImages(deck([{ cy: 0 }]), [{ number: 1, withImage: true }]),
    /extent/u,
  );
});

void test("rejects a picture with a non-finite extent", async () => {
  await assert.rejects(
    verifyImages(deck([{ cx: Number.POSITIVE_INFINITY }]), [
      { number: 1, withImage: true },
    ]),
    /extent/u,
  );
});

void test("rejects an external image relationship", async () => {
  await assert.rejects(
    verifyImages(
      deck([
        {
          embed: "rId2",
          target: "https://example.test/image.png",
          external: true,
        },
      ]),
      [{ number: 1, withImage: true }],
    ),
    /external/u,
  );
});

void test("rejects a page with an unexpected picture", async () => {
  await assert.rejects(
    verifyImages(deck([{}]), [{ number: 1, withImage: false }]),
    /picture/u,
  );
});

void test("rejects a page that is missing its expected picture", async () => {
  await assert.rejects(
    verifyImages(deck([undefined]), [{ number: 1, withImage: true }]),
    /picture/u,
  );
});
