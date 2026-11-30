import type { PhrasingContent, Root, Table, Text, Link } from "mdast";
import { gfmStrikethroughToMarkdown } from "mdast-util-gfm-strikethrough";
import { gfmTableToMarkdown } from "mdast-util-gfm-table";
import { toMarkdown } from "mdast-util-to-markdown";

import { groupLabel, type Report } from "./model.ts";

function text(value: string): Text {
  return { type: "text", value };
}
function link(label: string, url: string): Link {
  return { type: "link", url, children: [text(label)] };
}
function table(rows: PhrasingContent[][]): Table {
  return {
    type: "table",
    children: rows.map((row) => ({
      type: "tableRow",
      children: row.map((cell) => ({ type: "tableCell", children: [cell] })),
    })),
  };
}

export function markdown(report: Report): string {
  const labels = report.groups.map(groupLabel);
  const matrix: PhrasingContent[][] = [
    [text("Mean distance · Coverage"), ...labels.map(text)],
  ];
  for (const group of report.groups) {
    matrix.push([
      text(groupLabel(group)),
      ...report.groups.map((other) => {
        if (other.id === group.id) {
          const valid = group.pages.filter(
            (page) => page.status === "ok",
          ).length;
          return text(
            `${valid ? "0.000" : "—"} · ${valid}/${group.pages.length}`,
          );
        }
        const pair = report.pairs.find(
          (p) =>
            (p.left === group.id && p.right === other.id) ||
            (p.right === group.id && p.left === other.id),
        )!;
        return text(
          `${pair.distance?.toFixed(3) ?? "—"} · ${pair.coverage.compared}/${pair.coverage.selected}`,
        );
      }),
    ]);
  }
  const titles = new Map(
    report.groups.map((group) => [group.id, groupLabel(group)]),
  );
  const index: PhrasingContent[][] = [
    [
      text("Slide"),
      ...labels.map(text),
      ...report.pairs.map((pair) =>
        text(titles.get(pair.left) + " × " + titles.get(pair.right)),
      ),
    ],
  ];
  for (const [indexInCase, page] of report.pages.entries()) {
    index.push([
      text(String(page)),
      ...report.groups.map((group) => {
        const capture = group.pages[indexInCase]!;
        return capture.status === "ok"
          ? link("PNG", capture.asset)
          : text(capture.status);
      }),
      ...report.pairs.map((pair) => {
        const result = pair.pages.find((p) => p.page === page);
        return result
          ? link(result.distance.toFixed(3), result.figure)
          : text("—");
      }),
    ]);
  }
  const tree: Root = {
    type: "root",
    children: [
      { type: "heading", depth: 1, children: [text(report.sample)] },
      table(matrix),
      { type: "heading", depth: 2, children: [text("Slides")] },
      table(index),
    ],
  };
  return toMarkdown(tree, {
    extensions: [
      gfmStrikethroughToMarkdown(),
      gfmTableToMarkdown({ tablePipeAlign: false }),
    ],
  });
}
