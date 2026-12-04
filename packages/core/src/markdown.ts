import type { PhrasingContent, Root, Table, Text, Link } from "mdast";
import { gfmStrikethroughToMarkdown } from "mdast-util-gfm-strikethrough";
import { gfmTableToMarkdown } from "mdast-util-gfm-table";
import { toMarkdown } from "mdast-util-to-markdown";

export function text(value: string): Text {
  return { type: "text", value };
}
export function link(label: string, url: string): Link {
  return { type: "link", url, children: [text(label)] };
}
export function table(rows: PhrasingContent[][]): Table {
  return {
    type: "table",
    children: rows.map((row) => ({
      type: "tableRow",
      children: row.map((cell) => ({ type: "tableCell", children: [cell] })),
    })),
  };
}

/** Serialize literal labels and links consistently across offline reports. */
export function renderMarkdown(tree: Root): string {
  return toMarkdown(tree, {
    extensions: [
      gfmStrikethroughToMarkdown(),
      gfmTableToMarkdown({ tablePipeAlign: false }),
    ],
  });
}
