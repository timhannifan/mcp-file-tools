import fs from "fs/promises";
import path from "path";
import JSZip from "jszip";
import { XMLParser } from "fast-xml-parser";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DOC_XML_DECL = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  trimValues: true,
  parseTagValue: false,
});

function asArray(v) {
  if (v == null) return [];
  return Array.isArray(v) ? v : [v];
}

function escapeXml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getAttr(node, ...names) {
  if (!node || typeof node !== "object") return undefined;
  for (const n of names) {
    const v = node[`@_${n}`];
    if (v !== undefined && v !== null) return String(v);
  }
  return undefined;
}

/** Word toggles like w:b may include w:val="0" to turn off inherited bold */
function ooxmlToggleOn(el) {
  if (el === undefined) return false;
  if (el === true) return true;
  if (typeof el !== "object" || el === null) return true;
  const v = getAttr(el, "w:val", "val");
  if (v === "0" || v === "false") return false;
  return true;
}

function summarizeRPr(rPr) {
  if (!rPr || typeof rPr !== "object") return {};
  const out = {};
  const fonts = rPr["w:rFonts"] || rPr.rFonts;
  if (fonts) {
    const ascii = getAttr(fonts, "w:ascii", "ascii", "val");
    const hAnsi = getAttr(fonts, "w:hAnsi", "hAnsi", "val");
    const eastAsia = getAttr(fonts, "w:eastAsia", "eastAsia", "val");
    const cs = getAttr(fonts, "w:cs", "cs", "val");
    if (ascii) out.fontAscii = ascii;
    if (hAnsi) out.fontHAnsi = hAnsi;
    if (eastAsia) out.fontEastAsia = eastAsia;
    if (cs) out.fontCs = cs;
    const asciiTheme = getAttr(fonts, "w:asciiTheme", "asciiTheme");
    const hAnsiTheme = getAttr(fonts, "w:hAnsiTheme", "hAnsiTheme");
    const eastAsiaTheme = getAttr(fonts, "w:eastAsiaTheme", "eastAsiaTheme");
    const csTheme = getAttr(fonts, "w:cstheme", "cstheme", "csTheme");
    if (asciiTheme) out.fontAsciiTheme = asciiTheme;
    if (hAnsiTheme) out.fontHAnsiTheme = hAnsiTheme;
    if (eastAsiaTheme) out.fontEastAsiaTheme = eastAsiaTheme;
    if (csTheme) out.fontCsTheme = csTheme;
    const hint = getAttr(fonts, "w:hint", "hint");
    if (hint) out.fontHint = hint;
  }
  const sz = rPr["w:sz"] || rPr.sz;
  if (sz) {
    const halfPoints = getAttr(sz, "w:val", "val");
    if (halfPoints !== undefined && halfPoints !== "") {
      const n = Number(halfPoints);
      if (Number.isFinite(n)) out.fontSizeHalfPoints = n;
    }
  }
  const szCs = rPr["w:szCs"] || rPr.szCs;
  if (szCs) {
    const v = getAttr(szCs, "w:val", "val");
    if (v !== undefined && v !== "") {
      const n = Number(v);
      if (Number.isFinite(n)) out.fontSizeCsHalfPoints = n;
    }
  }
  const color = rPr["w:color"] || rPr.color;
  if (color) {
    const hex = getAttr(color, "w:val", "val");
    const theme = getAttr(color, "w:themeColor", "themeColor");
    const tint = getAttr(color, "w:themeTint", "themeTint");
    const shade = getAttr(color, "w:themeShade", "themeShade");
    if (hex) out.colorHex = hex;
    if (theme) {
      out.colorTheme = theme;
      if (tint) out.colorThemeTint = tint;
      if (shade) out.colorThemeShade = shade;
    }
  }
  if (
    ooxmlToggleOn(rPr["w:b"] ?? rPr.b) ||
    ooxmlToggleOn(rPr["w:bCs"] ?? rPr.bCs)
  )
    out.bold = true;
  if (
    ooxmlToggleOn(rPr["w:i"] ?? rPr.i) ||
    ooxmlToggleOn(rPr["w:iCs"] ?? rPr.iCs)
  )
    out.italic = true;
  if (rPr["w:u"] !== undefined || rPr.u !== undefined) {
    const u = rPr["w:u"] || rPr.u;
    out.underline = getAttr(u, "w:val", "val") || "single";
  }
  const highlight = rPr["w:highlight"] || rPr.highlight;
  if (highlight) out.highlight = getAttr(highlight, "w:val", "val");
  if (ooxmlToggleOn(rPr["w:strike"] ?? rPr.strike)) out.strikethrough = true;
  if (ooxmlToggleOn(rPr["w:caps"] ?? rPr.caps)) out.allCaps = true;
  if (ooxmlToggleOn(rPr["w:smallCaps"] ?? rPr.smallCaps)) out.smallCaps = true;
  const lang = rPr["w:lang"] || rPr.lang;
  if (lang) {
    const v = getAttr(lang, "w:val", "val");
    const east = getAttr(lang, "w:eastAsia", "eastAsia");
    const bidi = getAttr(lang, "w:bidi", "bidi");
    if (v) out.lang = v;
    if (east) out.langEastAsia = east;
    if (bidi) out.langBidi = bidi;
  }
  const rStyle = rPr["w:rStyle"] || rPr.rStyle;
  if (rStyle) {
    const id = getAttr(rStyle, "w:val", "val");
    if (id) out.linkedParagraphCharacterStyle = id;
  }
  const charSpacing = rPr["w:spacing"] || rPr.spacing;
  if (charSpacing && getAttr(charSpacing, "w:val", "val") !== undefined) {
    const v = getAttr(charSpacing, "w:val", "val");
    if (v !== undefined) out.characterSpacingTwips = Number(v);
  }
  const position = rPr["w:position"] || rPr.position;
  if (position) {
    const v = getAttr(position, "w:val", "val");
    if (v !== undefined) out.positionHalfPoints = Number(v);
  }
  const vertAlign = rPr["w:vertAlign"] || rPr.vertAlign;
  if (vertAlign) {
    const v = getAttr(vertAlign, "w:val", "val");
    if (v) out.verticalAlign = v;
  }
  return out;
}

function summarizePPr(pPr) {
  if (!pPr || typeof pPr !== "object") return {};
  const out = {};
  const jc = pPr["w:jc"] || pPr.jc;
  if (jc) out.alignment = getAttr(jc, "w:val", "val");
  const spacing = pPr["w:spacing"] || pPr.spacing;
  if (spacing) {
    const before = getAttr(spacing, "w:before", "before");
    const after = getAttr(spacing, "w:after", "after");
    const line = getAttr(spacing, "w:line", "line");
    const lineRule = getAttr(spacing, "w:lineRule", "lineRule");
    if (before) out.spacingBeforeTwips = Number(before);
    if (after) out.spacingAfterTwips = Number(after);
    if (line) out.lineSpacing = Number(line);
    if (lineRule) out.lineRule = lineRule;
  }
  const ind = pPr["w:ind"] || pPr.ind;
  if (ind) {
    const left = getAttr(ind, "w:left", "left");
    const right = getAttr(ind, "w:right", "right");
    const firstLine = getAttr(ind, "w:firstLine", "firstLine");
    const hanging = getAttr(ind, "w:hanging", "hanging");
    if (left) out.indentLeftTwips = Number(left);
    if (right) out.indentRightTwips = Number(right);
    if (firstLine) out.indentFirstLineTwips = Number(firstLine);
    if (hanging) out.indentHangingTwips = Number(hanging);
  }
  const shd = pPr["w:shd"] || pPr.shd;
  if (shd) {
    const fill = getAttr(shd, "w:fill", "fill");
    if (fill) out.shadingFill = fill;
  }
  const outlineLvl = pPr["w:outlineLvl"] || pPr.outlineLvl;
  if (outlineLvl) {
    const ol = getAttr(outlineLvl, "w:val", "val");
    if (ol !== undefined) out.outlineLevel = Number(ol);
  }
  if (ooxmlToggleOn(pPr["w:keepNext"] ?? pPr.keepNext)) out.keepWithNext = true;
  if (ooxmlToggleOn(pPr["w:keepLines"] ?? pPr.keepLines))
    out.keepLinesTogether = true;
  if (ooxmlToggleOn(pPr["w:pageBreakBefore"] ?? pPr.pageBreakBefore))
    out.pageBreakBefore = true;
  if (ooxmlToggleOn(pPr["w:widowControl"] ?? pPr.widowControl))
    out.widowControl = true;
  const numPr = pPr["w:numPr"] || pPr.numPr;
  if (numPr) {
    const numId = numPr["w:numId"] || numPr.numId;
    const ilvl = numPr["w:ilvl"] || numPr.ilvl;
    const n = numId ? getAttr(numId, "w:val", "val") : undefined;
    const lv = ilvl ? getAttr(ilvl, "w:val", "val") : undefined;
    if (n !== undefined || lv !== undefined) {
      out.numbering = {};
      if (n !== undefined) out.numbering.numId = Number(n);
      if (lv !== undefined) out.numbering.ilvl = Number(lv);
    }
  }
  return out;
}

function xmlStyleNodeRichness(styleNode) {
  if (!styleNode || typeof styleNode !== "object") return 0;
  const rPr = styleNode["w:rPr"] || styleNode.rPr;
  const pPr = styleNode["w:pPr"] || styleNode.pPr;
  const tblPr = styleNode["w:tblPr"] || styleNode.tblPr;
  return (
    JSON.stringify(rPr ?? "").length +
    JSON.stringify(pPr ?? "").length +
    JSON.stringify(tblPr ?? "").length
  );
}

/** Word often repeats identical w:style blocks; keep one per styleId (prefer richer / later). */
function dedupeRawStyleNodes(rawStyles) {
  const map = new Map();
  const order = [];
  for (const s of rawStyles) {
    if (!s || typeof s !== "object") continue;
    const id = getAttr(s, "w:styleId", "styleId") || "(unknown)";
    if (!map.has(id)) order.push(id);
    const prev = map.get(id);
    if (!prev) {
      map.set(id, s);
      continue;
    }
    const pick =
      xmlStyleNodeRichness(s) > xmlStyleNodeRichness(prev)
        ? s
        : xmlStyleNodeRichness(s) === xmlStyleNodeRichness(prev)
          ? s
          : prev;
    map.set(id, pick);
  }
  return {
    nodes: order.map((id) => map.get(id)),
    duplicateStyleIdsRemoved: rawStyles.length - order.length,
  };
}

function shallowMergeDefined(base, overlay) {
  const out = { ...base };
  if (!overlay || typeof overlay !== "object") return out;
  for (const k of Object.keys(overlay)) {
    const v = overlay[k];
    if (v !== undefined && v !== null) out[k] = v;
  }
  return out;
}

function enrichRunDisplayProps(run) {
  if (!run || typeof run !== "object") return;
  const sz =
    typeof run.fontSizeHalfPoints === "number" &&
    Number.isFinite(run.fontSizeHalfPoints)
      ? run.fontSizeHalfPoints
      : typeof run.fontSizeCsHalfPoints === "number" &&
          Number.isFinite(run.fontSizeCsHalfPoints)
        ? run.fontSizeCsHalfPoints
        : undefined;
  if (sz !== undefined) {
    run.primaryFontSizeHalfPoints = sz;
    run.primaryFontSizePt = sz / 2;
    run.fontSizePt = run.primaryFontSizePt;
    if (run.fontSizeHalfPoints == null && run.fontSizeCsHalfPoints != null) {
      run.primaryFontSizeSource = "szCs";
    } else {
      run.primaryFontSizeSource = "sz";
    }
  }
  if (run.colorHex) {
    const h = String(run.colorHex).replace(/^#/, "");
    if (/^[0-9A-Fa-f]{6}$/.test(h)) run.colorDisplay = `#${h.toUpperCase()}`;
  }
}

function applyThemeColorResolution(run, themeColors) {
  if (!run || typeof run !== "object" || !themeColors) return;
  enrichRunDisplayProps(run);
  if (run.colorDisplay) return;
  if (run.colorTheme && themeColors[run.colorTheme]) {
    const slot = themeColors[run.colorTheme];
    const raw = slot?.srgb || slot?.lastClr;
    if (raw && /^[0-9A-Fa-f]{6}$/i.test(String(raw).replace(/^#/, ""))) {
      const h = String(raw).replace(/^#/, "");
      run.colorResolvedFromTheme = `#${h.toUpperCase()}`;
    }
  }
}

/**
 * Pass 1: docDefaults + basedOn + this style's run/paragraph (no paragraph→linkedChar merge).
 * Pass 2: paragraph styles merge linked character style run on top (Word UI behavior).
 */
function computeEffectiveStyleMaps(styles, documentDefaults) {
  const byId = new Map(styles.map((s) => [s.styleId, s]));
  const baseCache = new Map();
  const defaultRun = documentDefaults?.run ? { ...documentDefaults.run } : {};
  const defaultPara = documentDefaults?.paragraph
    ? { ...documentDefaults.paragraph }
    : {};

  function baseEffective(id, visiting) {
    if (!id || !byId.has(id)) {
      return { run: { ...defaultRun }, paragraph: { ...defaultPara } };
    }
    if (baseCache.has(id)) return baseCache.get(id);
    if (visiting.has(id)) {
      return { run: { ...defaultRun }, paragraph: { ...defaultPara } };
    }
    visiting.add(id);
    const s = byId.get(id);
    let run = { ...defaultRun };
    let paragraph = { ...defaultPara };
    if (s.basedOn && byId.has(s.basedOn)) {
      const parent = baseEffective(s.basedOn, visiting);
      run = { ...parent.run };
      paragraph = { ...parent.paragraph };
    }
    visiting.delete(id);
    const merged = {
      run: shallowMergeDefined(run, s.run),
      paragraph: shallowMergeDefined(paragraph, s.paragraph),
    };
    baseCache.set(id, merged);
    return merged;
  }

  for (const s of styles) {
    if (!baseCache.has(s.styleId)) baseEffective(s.styleId, new Set());
  }

  const final = new Map();
  for (const s of styles) {
    const b = baseCache.get(s.styleId);
    let run = { ...b.run };
    const paragraph = { ...b.paragraph };
    if (
      s.type === "paragraph" &&
      s.linkedCharacterStyle &&
      byId.has(s.linkedCharacterStyle)
    ) {
      const linked = byId.get(s.linkedCharacterStyle);
      if (linked?.type === "character") {
        const lb = baseCache.get(s.linkedCharacterStyle);
        if (lb) run = shallowMergeDefined(run, lb.run);
      }
    }
    final.set(s.styleId, { run, paragraph });
  }
  return final;
}

/** Theme font keys on w:rFonts → slot in fontScheme (Office Open XML). */
const THEME_FONT_SLOT = {
  majorAscii: ["major", "latin"],
  majorHAnsi: ["major", "latin"],
  majorEastAsia: ["major", "ea"],
  majorBidi: ["major", "cs"],
  minorAscii: ["minor", "latin"],
  minorHAnsi: ["minor", "latin"],
  minorEastAsia: ["minor", "ea"],
  minorBidi: ["minor", "cs"],
};

function parseThemeFontScheme(themeXml) {
  if (!themeXml) return null;
  try {
    const doc = xmlParser.parse(themeXml);
    const theme = doc["a:theme"] || doc.theme;
    const scheme =
      theme?.["a:themeElements"]?.["a:fontScheme"] ||
      theme?.themeElements?.fontScheme;
    if (!scheme || typeof scheme !== "object") return null;
    const readFont = (node) => {
      if (!node || typeof node !== "object")
        return { latin: undefined, ea: undefined, cs: undefined };
      const latin = node["a:latin"] || node.latin;
      const ea = node["a:ea"] || node.ea;
      const cs = node["a:cs"] || node.cs;
      return {
        latin: latin ? getAttr(latin, "typeface", "w:typeface") : undefined,
        ea: ea ? getAttr(ea, "typeface", "w:typeface") : undefined,
        cs: cs ? getAttr(cs, "typeface", "w:typeface") : undefined,
      };
    };
    const major = readFont(scheme["a:majorFont"] || scheme.majorFont);
    const minor = readFont(scheme["a:minorFont"] || scheme.minorFont);
    if (
      !major.latin &&
      !minor.latin &&
      !major.ea &&
      !minor.ea &&
      !major.cs &&
      !minor.cs
    )
      return null;
    return { major, minor };
  } catch {
    return null;
  }
}

function resolveThemeFontKey(themeKey, scheme) {
  if (!themeKey || !scheme) return undefined;
  const path = THEME_FONT_SLOT[themeKey];
  if (!path) return undefined;
  const [mj, script] = path;
  const face = scheme[mj]?.[script];
  if (face && String(face).trim()) return String(face).trim();
  return undefined;
}

/** Resolve font*Theme via theme1 fontScheme; set *ResolvedFromTheme and primaryLatinFont. */
function applyThemeFontResolution(run, fontScheme) {
  if (!run || typeof run !== "object") return;
  if (fontScheme) {
    if (run.fontAsciiTheme && !run.fontAscii) {
      const t = resolveThemeFontKey(run.fontAsciiTheme, fontScheme);
      if (t) run.fontAsciiResolvedFromTheme = t;
    }
    if (run.fontHAnsiTheme && !run.fontHAnsi) {
      const t = resolveThemeFontKey(run.fontHAnsiTheme, fontScheme);
      if (t) run.fontHAnsiResolvedFromTheme = t;
    }
    if (run.fontEastAsiaTheme && !run.fontEastAsia) {
      const t = resolveThemeFontKey(run.fontEastAsiaTheme, fontScheme);
      if (t) run.fontEastAsiaResolvedFromTheme = t;
    }
    if (run.fontCsTheme && !run.fontCs) {
      const t = resolveThemeFontKey(run.fontCsTheme, fontScheme);
      if (t) run.fontCsResolvedFromTheme = t;
    }
  }
  run.primaryLatinFont =
    run.fontHAnsi ||
    run.fontAscii ||
    run.fontHAnsiResolvedFromTheme ||
    run.fontAsciiResolvedFromTheme ||
    run.fontEastAsia ||
    run.fontEastAsiaResolvedFromTheme ||
    undefined;
}

function themeFontsSummaryFromScheme(fontScheme) {
  if (!fontScheme) return null;
  return {
    majorLatin: fontScheme.major?.latin,
    minorLatin: fontScheme.minor?.latin,
    majorEastAsia: fontScheme.major?.ea,
    minorEastAsia: fontScheme.minor?.ea,
    majorCs: fontScheme.major?.cs,
    minorCs: fontScheme.minor?.cs,
  };
}

/** First w:rPr in paragraph that uses this w:pStyle (captures hard-coded run formatting). */
function extractFirstRunPrSnippetForParagraphStyle(documentXml, styleId) {
  if (!documentXml || !styleId) return null;
  const esc = styleId.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const pOpen = /<w:p\b[^>]*>/gi;
  let m;
  while ((m = pOpen.exec(documentXml)) !== null) {
    const start = m.index;
    const close = documentXml.indexOf("</w:p>", start);
    if (close === -1) break;
    const block = documentXml.slice(start, close + 6);
    if (!new RegExp(`<w:pStyle\\b[^>]*\\bw:val="${esc}"`, "i").test(block))
      continue;
    const rPrM = block.match(/<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/);
    if (rPrM) return rPrM[1];
  }
  return null;
}

function summarizeRPrFromXmlString(innerXml) {
  if (!innerXml) return {};
  const fake = `<w:rPr xmlns:w="${W_NS}">${innerXml}</w:rPr>`;
  try {
    const parsed = xmlParser.parse(fake);
    const rPr = parsed["w:rPr"] || parsed.rPr;
    return summarizeRPr(rPr);
  } catch {
    return {};
  }
}

function mergeFontSizeFromSample(baseRun, sampleRun) {
  const out = { ...baseRun };
  if (!sampleRun || typeof sampleRun !== "object") return out;
  const fontKeys = [
    "fontAscii",
    "fontHAnsi",
    "fontEastAsia",
    "fontCs",
    "fontAsciiTheme",
    "fontHAnsiTheme",
    "fontEastAsiaTheme",
    "fontCsTheme",
    "fontAsciiResolvedFromTheme",
    "fontHAnsiResolvedFromTheme",
    "fontEastAsiaResolvedFromTheme",
    "fontCsResolvedFromTheme",
    "fontHint",
  ];
  for (const k of fontKeys) {
    const v = sampleRun[k];
    if (v !== undefined && v !== null && v !== "") out[k] = v;
  }
  if (sampleRun.fontSizeHalfPoints != null)
    out.fontSizeHalfPoints = sampleRun.fontSizeHalfPoints;
  if (sampleRun.fontSizeCsHalfPoints != null)
    out.fontSizeCsHalfPoints = sampleRun.fontSizeCsHalfPoints;
  const appearanceKeys = [
    "bold",
    "italic",
    "underline",
    "colorHex",
    "colorTheme",
    "colorThemeTint",
    "colorThemeShade",
    "highlight",
    "strikethrough",
    "allCaps",
    "smallCaps",
  ];
  for (const k of appearanceKeys) {
    if (sampleRun[k] !== undefined && sampleRun[k] !== null)
      out[k] = sampleRun[k];
  }
  return out;
}

/**
 * When word/document.xml has explicit w:rPr on the first paragraph using a style,
 * merge those font/size (and theme hints) on top of the style-derived effective run.
 * That matches what users often see after direct formatting, which styles.xml alone can miss.
 */
function mergeDocumentSamplesIntoRuns(
  styles,
  documentXml,
  fontScheme,
  themeColorMap,
) {
  if (!documentXml) return;
  for (const st of styles) {
    if (st.type !== "paragraph") continue;
    const snippet = extractFirstRunPrSnippetForParagraphStyle(
      documentXml,
      st.styleId,
    );
    if (!snippet) continue;
    const sampled = summarizeRPrFromXmlString(snippet);
    if (!sampled || Object.keys(sampled).length === 0) continue;
    applyThemeFontResolution(sampled, fontScheme);
    applyThemeColorResolution(sampled, themeColorMap);
    enrichRunDisplayProps(sampled);
    st.sampleRunFromDocument = sampled;
    const er = st.effectiveRun;
    if (!er) continue;
    const sampleHasFont =
      sampled.fontHAnsi ||
      sampled.fontAscii ||
      sampled.fontHAnsiTheme ||
      sampled.fontAsciiTheme ||
      sampled.fontHAnsiResolvedFromTheme ||
      sampled.fontAsciiResolvedFromTheme;
    const sampleHasSize =
      sampled.fontSizeHalfPoints != null ||
      sampled.fontSizeCsHalfPoints != null;
    if (!sampleHasFont && !sampleHasSize) continue;
    let next = mergeFontSizeFromSample({ ...er }, sampled);
    applyThemeFontResolution(next, fontScheme);
    enrichRunDisplayProps(next);
    applyThemeColorResolution(next, themeColorMap);
    st.effectiveRun = next;
  }
}

function extractUsedParagraphStyleIdsFromXml(xml) {
  if (!xml) return [];
  const ids = new Set();
  const re = /<w:pStyle\b[^>]*?\bw:val="([^"]*)"/g;
  let m = re.exec(xml);
  while (m) {
    ids.add(m[1]);
    m = re.exec(xml);
  }
  return [...ids].sort();
}

function parseThemeColors(themeXml) {
  if (!themeXml) return {};
  try {
    const doc = xmlParser.parse(themeXml);
    const theme = doc["a:theme"] || doc.theme;
    const clrScheme =
      theme?.["a:themeElements"]?.["a:clrScheme"] ||
      theme?.themeElements?.clrScheme;
    if (!clrScheme || typeof clrScheme !== "object") return {};
    const out = {};
    for (const [k, v] of Object.entries(clrScheme)) {
      if (!k.startsWith("a:") || k === "a:clrScheme") continue;
      const name = k.replace(/^a:/, "");
      const srgb = v?.["a:srgbClr"] || v?.srgbClr;
      const sys = v?.["a:sysClr"] || v?.sysClr;
      const hex = srgb ? getAttr(srgb, "val", "w:val") : undefined;
      const last = sys ? getAttr(sys, "lastClr", "w:lastClr") : undefined;
      if (hex) out[name] = { srgb: hex };
      else if (last) out[name] = { lastClr: last };
    }
    return out;
  } catch {
    return {};
  }
}

/**
 * Read a .docx and return structured style information (fonts, colors, paragraph styles).
 */
export async function extractDocxStyles(docxPath) {
  const buf = await fs.readFile(docxPath);
  const zip = await JSZip.loadAsync(buf);
  const stylesEntry = zip.file("word/styles.xml");
  if (!stylesEntry) {
    throw new Error("word/styles.xml missing — not a valid Word document");
  }
  const stylesXml = await stylesEntry.async("string");
  const stylesDoc = xmlParser.parse(stylesXml);
  const root = stylesDoc["w:styles"] || stylesDoc.styles || stylesDoc;

  let documentDefaults = null;
  const dd = root["w:docDefaults"] || root.docDefaults;
  if (dd) {
    const rPrDefault = dd["w:rPrDefault"]?.["w:rPr"] || dd.rPrDefault?.rPr;
    const pPrDefault = dd["w:pPrDefault"]?.["w:pPr"] || dd.pPrDefault?.pPr;
    documentDefaults = {
      run: summarizeRPr(rPrDefault),
      paragraph: summarizePPr(pPrDefault),
    };
  }

  const rawStylesAll = asArray(root["w:style"] || root.style);
  const { nodes: rawStyles, duplicateStyleIdsRemoved } =
    dedupeRawStyleNodes(rawStylesAll);

  const styles = [];
  for (const s of rawStyles) {
    if (!s || typeof s !== "object") continue;
    const styleId = getAttr(s, "w:styleId", "styleId");
    const type = getAttr(s, "w:type", "type");
    const nameNode = s["w:name"] || s.name;
    const name = nameNode ? getAttr(nameNode, "w:val", "val") : undefined;
    const basedOn = s["w:basedOn"] || s.basedOn;
    const basedOnId = basedOn ? getAttr(basedOn, "w:val", "val") : undefined;
    const next = s["w:next"] || s.next;
    const nextId = next ? getAttr(next, "w:val", "val") : undefined;
    const link = s["w:link"] || s.link;
    const linkId = link ? getAttr(link, "w:val", "val") : undefined;
    const rPr = s["w:rPr"] || s.rPr;
    const pPr = s["w:pPr"] || s.pPr;
    const isDefault =
      getAttr(s, "w:default", "default") === "1" ||
      getAttr(s, "default", "default") === "1";
    const isCustom = getAttr(s, "w:customStyle", "customStyle") === "1";

    styles.push({
      styleId: styleId || "(unknown)",
      uiName: formatStyleUiName(name, styleId),
      name: name || styleId || "(unnamed)",
      type: type || "paragraph",
      isDefault: Boolean(isDefault),
      isCustom: Boolean(isCustom),
      basedOn: basedOnId,
      next: nextId,
      linkedCharacterStyle: linkId,
      run: summarizeRPr(rPr),
      paragraph: summarizePPr(pPr),
    });
  }

  let themeColors = {};
  let themeFonts = null;
  let fontScheme = null;
  const themeFile = zip.file("word/theme/theme1.xml");
  if (themeFile) {
    const themeXml = await themeFile.async("string");
    fontScheme = parseThemeFontScheme(themeXml);
    themeColors = parseThemeColors(themeXml);
    themeFonts = themeFontsSummaryFromScheme(fontScheme);
  }

  const themeColorMap = Object.keys(themeColors).length ? themeColors : null;
  if (documentDefaults?.run) {
    applyThemeFontResolution(documentDefaults.run, fontScheme);
    applyThemeColorResolution(documentDefaults.run, themeColorMap);
    enrichRunDisplayProps(documentDefaults.run);
  }
  for (const st of styles) {
    applyThemeFontResolution(st.run, fontScheme);
    enrichRunDisplayProps(st.run);
    applyThemeColorResolution(st.run, themeColorMap);
  }

  const effectiveMap = computeEffectiveStyleMaps(styles, documentDefaults);
  for (const st of styles) {
    const eff = effectiveMap.get(st.styleId);
    if (!eff) continue;
    const effRun = { ...eff.run };
    const effPara = { ...eff.paragraph };
    applyThemeFontResolution(effRun, fontScheme);
    enrichRunDisplayProps(effRun);
    applyThemeColorResolution(effRun, themeColorMap);
    st.effectiveRun = effRun;
    st.effectiveParagraph = effPara;
  }

  const docEntry = zip.file("word/document.xml");
  const documentXml = docEntry ? await docEntry.async("string") : "";
  mergeDocumentSamplesIntoRuns(styles, documentXml, fontScheme, themeColorMap);

  const paragraphStylesInDocument =
    extractUsedParagraphStyleIdsFromXml(documentXml);

  const styleQuickReference = styles
    .filter((s) => s.type === "paragraph" || s.type === "character")
    .map((s) => ({
      styleId: s.styleId,
      uiName: s.uiName,
      type: s.type,
      oneLine:
        s.effectiveRun &&
        formatRunSummaryLine(s.effectiveRun, s.effectiveParagraph),
    }))
    .filter((row) => row.oneLine);

  const summary = {
    sourceFile: docxPath,
    documentDefaults,
    themeFonts: themeFonts || undefined,
    themeColors: Object.keys(themeColors).length ? themeColors : undefined,
    duplicateStyleEntriesRemoved: duplicateStyleIdsRemoved || undefined,
    paragraphStylesUsedInDocument: paragraphStylesInDocument.length
      ? paragraphStylesInDocument
      : undefined,
    styleQuickReference,
    styles,
    notes: [
      "Each style includes `run` / `paragraph` from styles.xml; `effectiveRun` merges docDefaults, basedOn, linked character styles (w:link), theme font themes (asciiTheme etc. → *ResolvedFromTheme), and optional `sampleRunFromDocument` when body text carries explicit w:rPr.",
      "`primaryLatinFont` and `primaryFontSizePt` / `primaryFontSizeHalfPoints` summarize the usual Latin face and point size (sz, else szCs).",
      "Duplicate w:style nodes with the same styleId are collapsed to one entry per id.",
      "`paragraphStylesUsedInDocument` lists w:pStyle values seen in word/document.xml.",
      "Theme-only colors resolve to `colorResolvedFromTheme` when the theme defines sRGB or lastClr for that slot.",
      "For markdown_to_docx, pass the same file as style_docx_path so the package keeps styles.xml and theme.",
    ],
  };

  return summary;
}

function formatStyleUiName(storedName, styleId) {
  if (!storedName) return styleId || "(unnamed)";
  const n = String(storedName).trim();
  if (/^heading\s*[1-9]$/i.test(n))
    return `Heading ${n.replace(/^heading\s*/i, "")}`;
  if (n.toLowerCase() === "normal" || n.toLowerCase() === "正文")
    return "Normal";
  return n;
}

function formatRunSummaryLine(run, para) {
  if (!run || typeof run !== "object") return "";
  const parts = [];
  const font = run.primaryLatinFont || run.fontHAnsi || run.fontAscii;
  if (font) parts.push(font);
  const pt = run.primaryFontSizePt ?? run.fontSizePt;
  if (typeof pt === "number" && Number.isFinite(pt)) parts.push(`${pt}pt`);
  else if (typeof run.fontSizeHalfPoints === "number")
    parts.push(`${run.fontSizeHalfPoints / 2}pt`);
  const color =
    run.colorDisplay ||
    run.colorResolvedFromTheme ||
    run.colorHex ||
    run.colorTheme;
  if (color) parts.push(String(color));
  if (run.bold) parts.push("bold");
  if (run.italic) parts.push("italic");
  if (para?.alignment) parts.push(`align:${para.alignment}`);
  if (para?.spacingBeforeTwips)
    parts.push(`spaceBefore:${para.spacingBeforeTwips}twip`);
  if (para?.spacingAfterTwips)
    parts.push(`spaceAfter:${para.spacingAfterTwips}twip`);
  if (para?.keepWithNext) parts.push("keepWithNext");
  return parts.join(", ") || "(no run summary)";
}

function extractSectPrFromDocument(documentXml) {
  const match = documentXml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/);
  return match
    ? match[0]
    : `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
}

function normalizeStyleName(name) {
  return String(name || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function buildHeadingStyleMap(styles) {
  const byName = new Map();
  const byId = new Map();
  for (const s of styles) {
    byName.set(normalizeStyleName(s.name), s.styleId);
    byId.set(normalizeStyleName(s.styleId), s.styleId);
  }
  const pick = (...candidates) => {
    for (const c of candidates) {
      const id =
        byName.get(normalizeStyleName(c)) || byId.get(normalizeStyleName(c));
      if (id) return id;
    }
    return null;
  };
  const h = [];
  for (let level = 1; level <= 9; level += 1) {
    const id =
      pick(
        `heading ${level}`,
        `Heading ${level}`,
        `heading${level}`,
        `Heading${level}`,
      ) || pick(`标题 ${level}`);
    h.push(id);
  }
  const title = pick("Title", "title");
  const normal = pick("Normal", "normal", "正文") || "Normal";
  const quote = pick("Quote", "Intense Quote", "Block Text");
  return { headings: h, title, normal, quote, byName, byId };
}

/** Split inline **bold** and *italic* into segments */
function parseInlineSegments(line) {
  const segments = [];
  let i = 0;
  while (i < line.length) {
    if (line.slice(i, i + 2) === "**") {
      const end = line.indexOf("**", i + 2);
      if (end === -1) {
        segments.push({ text: line.slice(i), bold: false, italic: false });
        break;
      }
      segments.push({
        text: line.slice(i + 2, end),
        bold: true,
        italic: false,
      });
      i = end + 2;
      continue;
    }
    if (line[i] === "*" && line[i + 1] !== "*") {
      const end = line.indexOf("*", i + 1);
      if (end === -1) {
        segments.push({ text: line.slice(i), bold: false, italic: false });
        break;
      }
      segments.push({
        text: line.slice(i + 1, end),
        bold: false,
        italic: true,
      });
      i = end + 1;
      continue;
    }
    const nextBold = line.indexOf("**", i);
    const nextItalic = (() => {
      const j = line.indexOf("*", i);
      if (j === -1) return -1;
      if (line[j + 1] === "*") return line.indexOf("*", j + 2);
      return j;
    })();
    let next = line.length;
    if (nextBold !== -1) next = Math.min(next, nextBold);
    if (nextItalic !== -1) next = Math.min(next, nextItalic);
    segments.push({ text: line.slice(i, next), bold: false, italic: false });
    i = next;
  }
  return segments.filter((s) => s.text.length > 0);
}

function runsXmlForSegments(segments) {
  return segments
    .map((seg) => {
      const t = escapeXml(seg.text);
      const rPr =
        (seg.bold ? "<w:b/>" : "") +
        (seg.italic ? "<w:i/>" : "") +
        (seg.bold ? "<w:bCs/>" : "") +
        (seg.italic ? "<w:iCs/>" : "");
      const rPrWrapped = rPr ? `<w:rPr>${rPr}</w:rPr>` : "";
      return `<w:r>${rPrWrapped}<w:t xml:space="preserve">${t}</w:t></w:r>`;
    })
    .join("");
}

function paragraphXml(styleId, textLine) {
  const safeStyle = styleId ? escapeXml(styleId) : "";
  const pStyle = safeStyle
    ? `<w:pPr><w:pStyle w:val="${safeStyle}"/></w:pPr>`
    : "";
  const segs =
    textLine.trim() === ""
      ? '<w:r><w:t xml:space="preserve"></w:t></w:r>'
      : runsXmlForSegments(parseInlineSegments(textLine));
  return `<w:p>${pStyle}${segs}</w:p>`;
}

function blockquoteXml(styleId, lines) {
  const sid = styleId || null;
  return lines.map((ln) => paragraphXml(sid, ln)).join("");
}

/**
 * Parse minimal markdown: ATX headings, paragraphs, blank lines, bullet/ordered lists, blockquotes (>), inline ** and *.
 */
function parseMarkdownBlocks(markdown) {
  const lines = String(markdown).replace(/\r\n/g, "\n").split("\n");
  const blocks = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trimEnd();
    const t = trimmed.trimStart();
    if (t === "") {
      i += 1;
      continue;
    }
    if (t.startsWith(">")) {
      const q = [];
      while (i < lines.length) {
        const L = lines[i].trimEnd();
        const u = L.trim();
        if (u === "") break;
        if (!u.startsWith(">")) break;
        q.push(u.replace(/^>\s?/, ""));
        i += 1;
      }
      blocks.push({ type: "blockquote", lines: q });
      continue;
    }
    const headingMatch = /^(#{1,6})\s+(.*)$/.exec(t);
    if (headingMatch) {
      blocks.push({
        type: "heading",
        level: headingMatch[1].length,
        text: headingMatch[2],
      });
      i += 1;
      continue;
    }
    if (/^[-*]\s+/.test(t)) {
      const items = [];
      while (i < lines.length) {
        const L = lines[i].trimEnd();
        const u = L.trim();
        if (u === "") break;
        const m = /^[-*]\s+(.*)$/.exec(u);
        if (!m) break;
        items.push(m[1]);
        i += 1;
      }
      blocks.push({ type: "ul", items });
      continue;
    }
    const olMatch = /^(\d+)\.\s+(.*)$/.exec(t);
    if (olMatch) {
      const items = [];
      while (i < lines.length) {
        const L = lines[i].trimEnd();
        const u = L.trim();
        if (u === "") break;
        const m = /^(\d+)\.\s+(.*)$/.exec(u);
        if (!m) break;
        items.push(m[2]);
        i += 1;
      }
      blocks.push({ type: "ol", items });
      continue;
    }
    const para = [t];
    i += 1;
    while (i < lines.length) {
      const L = lines[i].trimEnd();
      const u = L.trim();
      if (u === "") break;
      if (/^(#{1,6})\s/.test(u)) break;
      if (/^[-*]\s+/.test(u)) break;
      if (/^\d+\.\s+/.test(u)) break;
      if (u.startsWith(">")) break;
      para.push(u);
      i += 1;
    }
    blocks.push({ type: "p", lines: para });
  }
  return blocks;
}

/**
 * Clone style_docx and replace word/document.xml with content from markdown using template style IDs.
 */
export async function markdownToDocx({ markdown, outputPath, styleDocxPath }) {
  const styleSummary = await extractDocxStyles(styleDocxPath);
  const map = buildHeadingStyleMap(styleSummary.styles);
  const templateBuf = await fs.readFile(styleDocxPath);
  const zip = await JSZip.loadAsync(templateBuf);
  const docEntry = zip.file("word/document.xml");
  if (!docEntry) throw new Error("word/document.xml missing in template");
  const documentXml = await docEntry.async("string");
  const sectPr = extractSectPrFromDocument(documentXml);

  const blocks = parseMarkdownBlocks(markdown);
  const parts = [];

  for (const b of blocks) {
    if (b.type === "heading") {
      const level = Math.min(Math.max(b.level, 1), 9);
      const styleId = map.headings[level - 1] || map.headings[0] || map.normal;
      parts.push(paragraphXml(styleId, b.text));
    } else if (b.type === "title") {
      parts.push(
        paragraphXml(map.title || map.headings[0] || map.normal, b.text),
      );
    } else if (b.type === "p") {
      for (const ln of b.lines) {
        parts.push(paragraphXml(map.normal, ln));
      }
    } else if (b.type === "ul") {
      for (const item of b.items) {
        parts.push(paragraphXml(map.normal, `• ${item}`));
      }
    } else if (b.type === "ol") {
      b.items.forEach((item, idx) => {
        parts.push(paragraphXml(map.normal, `${idx + 1}. ${item}`));
      });
    } else if (b.type === "blockquote") {
      parts.push(blockquoteXml(map.quote, b.lines));
    }
  }

  if (parts.length === 0) {
    parts.push(paragraphXml(map.normal, ""));
  }

  const bodyInner = parts.join("") + sectPr;
  const newDocument = `${DOC_XML_DECL}
<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <w:body>
    ${bodyInner}
  </w:body>
</w:document>`;

  zip.file("word/document.xml", newDocument);
  const out = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
  });
  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  await fs.writeFile(outputPath, out);
  return { outputPath, styleDocxPath, styleSummary };
}
