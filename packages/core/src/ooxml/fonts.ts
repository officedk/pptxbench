import { child } from "./shapes.ts";
import {
  attribute,
  contentChildren,
  descendants,
  is,
  ns,
  type Xml,
} from "./xml.ts";

type Script = "latin" | "ea" | "cs";
type ThemeCollection = "major" | "minor";
type ThemeFonts = {
  slots: Record<Script, string | undefined>;
  supplemental: Map<string, string>;
};
type FontScheme = Record<ThemeCollection, ThemeFonts>;

export type FontSelection = { script: Script; family: string | null };

const themeSlots = { lt: "latin", ea: "ea", cs: "cs" } as const;
const eastAsianLanguage = new Map([
  ["Jpan", "Jpan"],
  ["Kore", "Hang"],
  ["Hang", "Hang"],
  ["Hans", "Hans"],
  ["Hant", "Hant"],
  ["Hani", "Hans"],
]);

// Unicode script names that differ from the ISO 15924 codes in DrawingML themes.
const complexScripts: [RegExp, string][] = [
  [/\p{Script=Arabic}/u, "Arab"],
  [/\p{Script=Hebrew}/u, "Hebr"],
  [/\p{Script=Thai}/u, "Thai"],
  [/\p{Script=Devanagari}/u, "Deva"],
  [/\p{Script=Bengali}/u, "Beng"],
  [/\p{Script=Gujarati}/u, "Gujr"],
  [/\p{Script=Gurmukhi}/u, "Guru"],
  [/\p{Script=Oriya}/u, "Orya"],
  [/\p{Script=Tamil}/u, "Taml"],
  [/\p{Script=Telugu}/u, "Telu"],
  [/\p{Script=Kannada}/u, "Knda"],
  [/\p{Script=Malayalam}/u, "Mlym"],
  [/\p{Script=Sinhala}/u, "Sinh"],
  [/\p{Script=Khmer}/u, "Khmr"],
  [/\p{Script=Lao}/u, "Laoo"],
  [/\p{Script=Myanmar}/u, "Mymr"],
  [/\p{Script=Tibetan}/u, "Tibt"],
  [/\p{Script=Syriac}/u, "Syrc"],
  [/\p{Script=Thaana}/u, "Thaa"],
  [/\p{Script=Mongolian}/u, "Mong"],
  [/\p{Script=Nko}/u, "Nkoo"],
];

function typeface(font: Xml | null): string | undefined {
  return (font && attribute(font, "typeface")?.trim()) || undefined;
}

function fontScheme(theme: Xml | null): FontScheme {
  const scheme = child(
    child(theme, ns.a, "themeElements") ?? theme,
    ns.a,
    "fontScheme",
  );
  const read = (name: ThemeCollection): ThemeFonts => {
    const group = child(scheme, ns.a, name + "Font");
    const supplemental = new Map<string, string>();
    for (const item of group?.children ?? []) {
      if (!is(item, ns.a, "font")) continue;
      const script = attribute(item, "script");
      const family = typeface(item);
      if (script && family) supplemental.set(script, family);
    }
    return {
      slots: {
        latin: typeface(child(group, ns.a, "latin")),
        ea: typeface(child(group, ns.a, "ea")),
        cs: typeface(child(group, ns.a, "cs")),
      },
      supplemental,
    };
  };
  return { major: read("major"), minor: read("minor") };
}

function localeScript(language: string | undefined) {
  if (!language) return undefined;
  try {
    return new Intl.Locale(language).maximize().script;
  } catch {
    return undefined;
  }
}

// Kana letters include the prolonged sound mark, while shared punctuation
// such as U+3002 must leave Han font selection to the locale.
const kana =
  /[\p{Letter}&&[\p{Script_Extensions=Hiragana}\p{Script_Extensions=Katakana}]]/v;
const hangul = /\p{Script=Hangul}/u;

function eastAsianLocale(stack: readonly (Xml | null)[]) {
  for (const properties of stack) {
    if (!properties) continue;
    for (const field of ["lang", "altLang"]) {
      const script = eastAsianLanguage.get(
        localeScript(attribute(properties, field)) ?? "",
      );
      if (script) return script;
    }
  }
  return "Hans";
}

function runScripts(value: string, stack: readonly (Xml | null)[]) {
  const scripts = new Map<string, Script>();
  let han: string | undefined;
  for (const char of value) {
    if (/\p{Decimal_Number}/u.test(char)) scripts.set("Latn", "latin");
    else if (!/\p{Letter}/u.test(char)) continue;
    else if (/\p{Script=Han}/u.test(char)) {
      han ??= kana.test(value)
        ? "Jpan"
        : hangul.test(value)
          ? "Hang"
          : eastAsianLocale(stack);
      scripts.set(han, "ea");
    } else if (kana.test(char)) scripts.set("Jpan", "ea");
    else if (hangul.test(char)) scripts.set("Hang", "ea");
    else if (/\p{Script=Bopomofo}/u.test(char)) scripts.set("Hant", "ea");
    else if (/\p{Script=Latin}/u.test(char)) scripts.set("Latn", "latin");
    else {
      const complex = complexScripts.find(([pattern]) => pattern.test(char));
      if (complex) scripts.set(complex[1], "cs");
      else if (/\p{Script=Cyrillic}/u.test(char)) scripts.set("Cyrl", "latin");
      else if (/\p{Script=Greek}/u.test(char)) scripts.set("Grek", "latin");
      else scripts.set("Latn", "latin");
    }
  }
  return scripts;
}

function levelProperties(style: Xml | null, level: number) {
  return [
    child(child(style, ns.a, `lvl${level + 1}pPr`), ns.a, "defRPr"),
    child(child(style, ns.a, "defPPr"), ns.a, "defRPr"),
  ];
}

function paragraphLevel(properties: Xml | null) {
  const level = Number(properties && attribute(properties, "lvl"));
  return Number.isInteger(level) && level >= 0 && level <= 8 ? level : 0;
}

function placeholderProperties(shape: Xml | null, level: number) {
  const body = child(shape, ns.p, "txBody");
  const paragraph = body?.children.find(
    (node) =>
      is(node, ns.a, "p") && paragraphLevel(child(node, ns.a, "pPr")) === level,
  );
  return [
    child(child(paragraph ?? null, ns.a, "pPr"), ns.a, "defRPr"),
    ...levelProperties(child(body, ns.a, "lstStyle"), level),
  ];
}

function fontRef(shapes: readonly (Xml | null)[]) {
  for (const shape of shapes) {
    const ref = child(child(shape, ns.p, "style"), ns.a, "fontRef");
    const idx = ref && attribute(ref, "idx");
    if (idx === "major" || idx === "minor") return idx;
  }
  return null;
}

function themeFamily(theme: ThemeFonts, script: Script, code: string) {
  return theme.slots[script] ?? theme.supplemental.get(code) ?? null;
}

function resolveFamily(
  stack: readonly (Xml | null)[],
  theme: FontScheme,
  collection: ThemeCollection,
  script: Script,
  code: string,
): string | null {
  for (const layer of stack) {
    const declared = typeface(child(layer, ns.a, script));
    if (!declared) continue;
    const token = /^\+(mj|mn)-(lt|ea|cs)$/u.exec(declared);
    if (!token) return declared;
    const group = token[1] === "mj" ? "major" : "minor";
    const slot = themeSlots[token[2] as keyof typeof themeSlots];
    return themeFamily(theme[group], slot, code);
  }
  return themeFamily(theme[collection], script, code);
}

function* textChildren(node: Xml): Generator<Xml> {
  for (const child of contentChildren(node)) {
    if (is(child, ns.mc, "AlternateContent")) yield* textChildren(child);
    else yield child;
  }
}

export function createFontProbe(
  presentation: Xml,
  master: Xml | null,
  theme: Xml | null,
) {
  const scheme = fontScheme(theme);
  const presentationDefaults = child(presentation, ns.p, "defaultTextStyle");
  const masterStyles = child(master, ns.p, "txStyles");
  return (
    shape: Xml,
    inherited: { layout: Xml | null; master: Xml | null; role: string | null },
    fonts: FontSelection[],
    chart: Xml | null,
  ) => {
    const { layout, master: masterShape, role } = inherited;
    const style =
      role === "title"
        ? "titleStyle"
        : role === "body"
          ? "bodyStyle"
          : "otherStyle";
    const masterDefaults = child(masterStyles, ns.p, style);
    const collection = fontRef([shape, layout, masterShape]);
    const body = child(shape, ns.p, "txBody");
    // Chart labels can contain DrawingML runs. The chart's cached string
    // values are plain data and do not declare a font per run.
    const bodies = chart
      ? Array.from(descendants(chart)).filter((node) => is(node, ns.c, "rich"))
      : body
        ? [body]
        : shape.local === "graphicFrame"
          ? Array.from(descendants(shape)).filter((node) =>
              is(node, ns.a, "txBody"),
            )
          : [];
    for (const textBody of bodies) {
      for (const paragraph of textChildren(textBody)) {
        if (!is(paragraph, ns.a, "p")) continue;
        const properties = child(paragraph, ns.a, "pPr");
        const level = paragraphLevel(properties);
        const paragraphStack = [
          child(properties, ns.a, "defRPr"),
          ...levelProperties(child(textBody, ns.a, "lstStyle"), level),
          ...placeholderProperties(layout, level),
          ...placeholderProperties(masterShape, level),
          ...levelProperties(masterDefaults, level),
        ];
        const defaults = levelProperties(presentationDefaults, level);
        for (const run of textChildren(paragraph)) {
          if (!is(run, ns.a, "r") && !is(run, ns.a, "fld")) continue;
          const value = child(run, ns.a, "t")?.text;
          if (!value) continue;
          const stack = [
            child(run, ns.a, "rPr"),
            child(child(run, ns.a, "pPr"), ns.a, "defRPr"),
            ...paragraphStack,
          ];
          // Presentation defaults can identify the script even when a shape
          // has already chosen a theme font collection.
          const withDefaults = [...stack, ...defaults];
          const seen = new Map<Script, Set<string | null>>();
          for (const [code, script] of runScripts(value, withDefaults)) {
            const family = resolveFamily(
              collection ? stack : withDefaults,
              scheme,
              collection ?? "minor",
              script,
              code,
            );
            const families = seen.get(script) ?? new Set<string | null>();
            if (families.has(family)) continue;
            families.add(family);
            seen.set(script, families);
            fonts.push({ script, family });
          }
        }
      }
    }
  };
}

/** Count exact family selections per slide as a multiset. Unresolved families
 * count in the original denominator but cannot establish a match. */
export function matchFontSelections(
  source: readonly ({ fonts: readonly FontSelection[] } | null)[],
  candidate: readonly ({ fonts: readonly FontSelection[] } | null)[],
) {
  let matched = 0;
  let original = 0;
  for (const [index, page] of source.entries()) {
    if (!page) continue;
    const remaining = new Map<string, number>();
    const keyOf = ({ script, family }: FontSelection) =>
      JSON.stringify([script, family]);
    for (const selection of candidate[index]?.fonts ?? []) {
      if (selection.family === null) continue;
      const key = keyOf(selection);
      remaining.set(key, (remaining.get(key) ?? 0) + 1);
    }
    original += page.fonts.length;
    for (const selection of page.fonts) {
      const key = keyOf(selection);
      const count = remaining.get(key) ?? 0;
      if (!count) continue;
      matched++;
      remaining.set(key, count - 1);
    }
  }
  return { matched, original, rate: original ? matched / original : null };
}
