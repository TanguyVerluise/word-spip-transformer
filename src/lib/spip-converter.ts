/**
 * Convertisseur Word (.docx) -> SPIP
 *
 * Reproduction fidele de la macro VBA "Word2spip v3" (Alexis Dupont-Roc / Tony Gheeraert)
 * contenue dans le modele "Document Spip.dot".
 *
 * Regles (cf. macro versSpip) :
 *  - Titre 1            -> {{{texte}}}
 *  - Titre 2            -> {{texte}}<br />
 *  - Titre 3            -> {texte}<br />
 *  - style "Citation"   -> <blockquote>texte</blockquote>
 *  - style "Poesie"     -> <poesie>texte</poesie>
 *  - gras + italique    -> {{ {texte} }}
 *  - italique           -> {texte}
 *  - gras               -> {{texte}}
 *  - style/couleur Code -> <code>texte</code>
 *  - style/couleur Html -> <html>texte</html>
 *  - style "Liste"/puces -> - texte
 *  - notes de bas de page -> [[texte]] (italique des notes -> {...})
 *  - liens hypertexte   -> [ancre->url]  (ou [ancre->#signet])
 *  - tableaux           -> |cell |cell |  (avec lignes vides avant/apres)
 *  - images             -> <IMGn|left>
 *
 * Les guillemets ne sont PAS convertis (spip_guil est commente dans la macro d'origine).
 */

import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import type { Element as XmlElement, Node as XmlNode } from "@xmldom/xmldom";

export interface ConvertResult {
  spip: string;
  imageCount: number;
  warnings: string[];
}

type Semantic =
  | "h1"
  | "h2"
  | "h3"
  | "citation"
  | "poesie"
  | "code"
  | "html"
  | "list"
  | "liencode"
  | "normal";

interface StyleInfo {
  name: string;
  basedOn?: string;
  color?: string;
}

// ---------------------------------------------------------------------------
// Helpers XML (xmldom)
// ---------------------------------------------------------------------------

function childElements(node: XmlNode): XmlElement[] {
  const out: XmlElement[] = [];
  let c = node.firstChild;
  while (c) {
    if (c.nodeType === 1) out.push(c as XmlElement);
    c = c.nextSibling;
  }
  return out;
}

/** Premier descendant direct ou indirect du tag donne (premier rencontre). */
function firstDescendant(el: XmlElement, tag: string): XmlElement | null {
  const list = el.getElementsByTagName(tag);
  return list.length ? (list.item(0) as XmlElement) : null;
}

/** true si l'element booleen ON/OFF de Word est actif (w:b, w:i...). */
function isToggleOn(el: XmlElement | null): boolean {
  if (!el) return false;
  const v = el.getAttribute("w:val");
  if (v === null || v === "") return true; // present sans val => actif
  return !(v === "0" || v === "false" || v === "off");
}

// ---------------------------------------------------------------------------
// Detection couleurs Code / Html
// ---------------------------------------------------------------------------

const GRAY_SET = new Set([
  "808080",
  "7f7f7f",
  "999999",
  "a6a6a6",
  "bfbfbf",
  "666666",
  "595959",
  "898989",
]);

function colorSemantic(hex: string | null | undefined): "code" | "html" | null {
  if (!hex) return null;
  const h = hex.toLowerCase();
  if (h === "008080") return "html"; // wdTeal
  if (GRAY_SET.has(h)) return "code"; // wdGray50 et nuances de gris
  return null;
}

// ---------------------------------------------------------------------------
// Liens externes (ouverture dans un nouvel onglet)
// ---------------------------------------------------------------------------

/** Domaine considere comme interne (ses liens restent en raccourci SPIP, meme onglet). */
const INTERNAL_DOMAIN = "diploweb.com";

/**
 * Un lien est "externe" s'il pointe vers un domaine autre que INTERNAL_DOMAIN.
 * Les ancres (#...), liens relatifs et schemas non http(s) (mailto:, tel:...) sont internes.
 */
function isExternalUrl(url: string): boolean {
  if (!url) return false;
  const u = url.trim();
  if (u.startsWith("#") || u.startsWith("/")) return false; // ancre / relatif
  const m = u.match(/^https?:\/\/([^/?#]+)/i);
  if (!m) return false; // pas une URL absolue http(s) (mailto:, tel:, relatif...)
  const host = m[1].toLowerCase().replace(/:\d+$/, ""); // retire le port
  return !(host === INTERNAL_DOMAIN || host.endsWith(`.${INTERNAL_DOMAIN}`));
}

/** Echappe les caracteres sensibles pour une valeur d'attribut HTML (href). */
function escapeAttr(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/"/g, "&quot;");
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

function buildStyleMap(stylesXml: string | null): Map<string, StyleInfo> {
  const map = new Map<string, StyleInfo>();
  if (!stylesXml) return map;
  const doc = new DOMParser().parseFromString(stylesXml, "text/xml");
  const styles = doc.getElementsByTagName("w:style");
  for (let i = 0; i < styles.length; i++) {
    const s = styles.item(i) as XmlElement;
    const id = s.getAttribute("w:styleId");
    if (!id) continue;
    const nameEl = firstDescendant(s, "w:name");
    const basedOnEl = firstDescendant(s, "w:basedOn");
    const colorEl = firstDescendant(s, "w:color");
    map.set(id, {
      name: nameEl?.getAttribute("w:val") ?? id,
      basedOn: basedOnEl?.getAttribute("w:val") ?? undefined,
      color: colorEl?.getAttribute("w:val") ?? undefined,
    });
  }
  return map;
}

/** Couleur resolue d'un style en remontant la chaine basedOn. */
function resolveStyleColor(
  styleId: string | undefined,
  styles: Map<string, StyleInfo>,
  guard = 0
): string | undefined {
  if (!styleId || guard > 20) return undefined;
  const info = styles.get(styleId);
  if (!info) return undefined;
  if (info.color) return info.color;
  return resolveStyleColor(info.basedOn, styles, guard + 1);
}

/** Determine la semantique SPIP d'un style de paragraphe. */
function paragraphSemantic(
  styleId: string | undefined,
  styles: Map<string, StyleInfo>
): Semantic {
  if (!styleId) return "normal";
  const info = styles.get(styleId);
  const rawName = (info?.name ?? styleId).trim().toLowerCase();
  const id = styleId.toLowerCase();

  const isH = (n: number) =>
    rawName === `heading ${n}` ||
    rawName === `titre ${n}` ||
    id === `heading${n}` ||
    id === `titre${n}`;

  if (isH(1)) return "h1";
  if (isH(2)) return "h2";
  if (isH(3)) return "h3";
  if (rawName === "citation" || rawName === "quote") return "citation";
  if (rawName === "poesie" || rawName === "poésie") return "poesie";
  if (rawName === "code") return "code";
  if (rawName === "html") return "html";
  if (rawName === "lien en code spip") return "liencode";
  if (
    rawName === "list" ||
    rawName === "liste" ||
    rawName === "list paragraph" ||
    rawName === "paragraphe de liste" ||
    rawName.startsWith("list bullet") ||
    rawName.startsWith("list number")
  )
    return "list";
  return "normal";
}

/** Semantique d'un style de caractere (run). */
function runStyleSemantic(
  styleId: string | undefined,
  styles: Map<string, StyleInfo>
): "code" | "html" | "liencode" | null {
  if (!styleId) return null;
  const info = styles.get(styleId);
  const name = (info?.name ?? styleId).trim().toLowerCase();
  if (name === "code") return "code";
  if (name === "html") return "html";
  if (name === "lien en code spip") return "liencode";
  return null;
}

// ---------------------------------------------------------------------------
// Relations (liens hypertexte)
// ---------------------------------------------------------------------------

function buildRelMap(relsXml: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  const doc = new DOMParser().parseFromString(relsXml, "text/xml");
  const rels = doc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const r = rels.item(i) as XmlElement;
    const id = r.getAttribute("Id");
    const target = r.getAttribute("Target");
    if (id && target) map.set(id, target);
  }
  return map;
}

// ---------------------------------------------------------------------------
// Conversion inline (runs)
// ---------------------------------------------------------------------------

interface RunFlags {
  bold: boolean;
  italic: boolean;
  code: boolean;
  html: boolean;
}

type Token =
  | { kind: "fmt"; text: string; f: RunFlags }
  | { kind: "literal"; text: string };

interface InlineContext {
  styles: Map<string, StyleInfo>;
  rels: Map<string, string>;
  footnotes: Map<string, string>;
  imageCounter: { n: number };
}

/** Extrait le texte brut (w:t / w:tab / w:br) d'un run. */
function runText(run: XmlElement): string {
  let out = "";
  const walk = (node: XmlNode) => {
    let c = node.firstChild;
    while (c) {
      if (c.nodeType === 1) {
        const name = c.nodeName;
        if (name === "w:t") {
          out += (c.textContent ?? "");
        } else if (name === "w:tab") {
          out += "\t";
        } else if (name === "w:br" || name === "w:cr") {
          out += "\n";
        } else if (name === "w:noBreakHyphen") {
          out += "-";
        }
      }
      c = c.nextSibling;
    }
  };
  walk(run);
  return out;
}

function runFlags(run: XmlElement, ctx: InlineContext): RunFlags {
  const rPr = firstDescendant(run, "w:rPr");
  let bold = false;
  let italic = false;
  let codeFlag = false;
  let htmlFlag = false;

  if (rPr) {
    // direct formatting uniquement (le gras herite d'un style de titre
    // disparait quand le paragraphe repasse en Normal, cf. macro)
    bold = isToggleOn(childByName(rPr, "w:b"));
    italic = isToggleOn(childByName(rPr, "w:i"));

    const colorEl = childByName(rPr, "w:color");
    const cSem = colorSemantic(colorEl?.getAttribute("w:val"));
    if (cSem === "code") codeFlag = true;
    if (cSem === "html") htmlFlag = true;

    const rStyle = childByName(rPr, "w:rStyle");
    const rSem = runStyleSemantic(rStyle?.getAttribute("w:val") ?? undefined, ctx.styles);
    if (rSem === "code") codeFlag = true;
    if (rSem === "html") htmlFlag = true;
  }
  return { bold, italic, code: codeFlag, html: htmlFlag };
}

function childByName(parent: XmlElement, name: string): XmlElement | null {
  let c = parent.firstChild;
  while (c) {
    if (c.nodeType === 1 && c.nodeName === name) return c as XmlElement;
    c = c.nextSibling;
  }
  return null;
}

function isRawRun(run: XmlElement, ctx: InlineContext): boolean {
  const rPr = firstDescendant(run, "w:rPr");
  if (!rPr) return false;
  const rStyle = childByName(rPr, "w:rStyle");
  return (
    runStyleSemantic(rStyle?.getAttribute("w:val") ?? undefined, ctx.styles) ===
    "liencode"
  );
}

function hasImage(run: XmlElement): boolean {
  return (
    run.getElementsByTagName("w:drawing").length > 0 ||
    run.getElementsByTagName("w:pict").length > 0 ||
    run.getElementsByTagName("w:object").length > 0 ||
    run.getElementsByTagName("wp:inline").length > 0
  );
}

function hasFootnoteRef(run: XmlElement): XmlElement | null {
  const fn = run.getElementsByTagName("w:footnoteReference");
  if (fn.length) return fn.item(0) as XmlElement;
  const en = run.getElementsByTagName("w:endnoteReference");
  if (en.length) return en.item(0) as XmlElement;
  return null;
}

/** Construit la liste des tokens d'un paragraphe en parcourant ses enfants dans l'ordre. */
function tokenizeParagraph(p: XmlElement, ctx: InlineContext): Token[] {
  const tokens: Token[] = [];

  const handleRun = (run: XmlElement) => {
    // image ?
    if (hasImage(run)) {
      ctx.imageCounter.n += 1;
      tokens.push({ kind: "literal", text: `\n<IMG${ctx.imageCounter.n}|left>\n` });
      return;
    }
    // note de bas de page ?
    const fnRef = hasFootnoteRef(run);
    if (fnRef) {
      const id = fnRef.getAttribute("w:id");
      const note = (id && ctx.footnotes.get(id)) || "";
      tokens.push({ kind: "literal", text: `[[${note}]]` });
      return;
    }
    const text = runText(run);
    if (text === "") return;
    if (isRawRun(run, ctx)) {
      tokens.push({ kind: "literal", text }); // style "Lien en code SPIP" : laisse tel quel
      return;
    }
    tokens.push({ kind: "fmt", text, f: runFlags(run, ctx) });
  };

  const handleHyperlink = (link: XmlElement) => {
    // texte interne (concatenation simple des runs)
    let inner = "";
    const runs = link.getElementsByTagName("w:r");
    for (let i = 0; i < runs.length; i++) {
      inner += runText(runs.item(i) as XmlElement);
    }
    inner = inner.trim();
    const rid = link.getAttribute("r:id");
    const anchor = link.getAttribute("w:anchor");
    let url = rid ? ctx.rels.get(rid) ?? "" : "";
    if (!url && anchor) url = `#${anchor}`;

    if (isExternalUrl(url)) {
      // lien externe : ouverture dans un nouvel onglet (HTML brut)
      tokens.push({
        kind: "literal",
        text: `<a href="${escapeAttr(url)}" class="spip_out" target="_blank" rel="noopener">${inner}</a>`,
      });
    } else {
      // lien interne (diploweb.com, ancre, relatif) : raccourci SPIP classique
      tokens.push({ kind: "literal", text: `[${inner}->${url}]` });
    }
  };

  for (const child of childElements(p)) {
    if (child.nodeName === "w:r") handleRun(child);
    else if (child.nodeName === "w:hyperlink") handleHyperlink(child);
  }
  return tokens;
}

/** Applique la mise en forme SPIP a un groupe de texte formate. */
function wrapFmt(text: string, f: RunFlags): string {
  if (text === "") return text;
  const hasContent = text.trim() !== "";
  if (!hasContent) return text; // n'enrobe pas du blanc pur
  if (f.code) return `<code>${text}</code>`;
  if (f.html) return `<html>${text}</html>`;
  if (f.bold && f.italic) return `{{ {${text}} }}`;
  if (f.italic) return `{${text}}`;
  if (f.bold) return `{{${text}}}`;
  return text;
}

function sameFlags(a: RunFlags, b: RunFlags): boolean {
  return (
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.code === b.code &&
    a.html === b.html
  );
}

/** Fusionne les tokens fmt adjacents de meme format puis enrobe. */
function renderTokens(tokens: Token[]): string {
  let out = "";
  let i = 0;
  while (i < tokens.length) {
    const t = tokens[i];
    if (t.kind === "literal") {
      out += t.text;
      i += 1;
      continue;
    }
    // fmt : accumuler les suivants de meme format
    let text = t.text;
    let j = i + 1;
    while (j < tokens.length) {
      const nxt = tokens[j];
      if (nxt.kind === "fmt" && sameFlags(nxt.f, t.f)) {
        text += nxt.text;
        j += 1;
      } else break;
    }
    out += wrapFmt(text, t.f);
    i = j;
  }
  return out;
}

/** Conversion inline simplifiee pour les notes : italique uniquement (cf. macro). */
function renderFootnoteInline(p: XmlElement, ctx: InlineContext): string {
  let out = "";
  for (const child of childElements(p)) {
    if (child.nodeName !== "w:r") continue;
    // ignore la marque de reference de la note
    if (child.getElementsByTagName("w:footnoteRef").length > 0) continue;
    if (child.getElementsByTagName("w:endnoteRef").length > 0) continue;
    const text = runText(child);
    if (text === "") continue;
    const rPr = firstDescendant(child, "w:rPr");
    const italic = rPr ? isToggleOn(childByName(rPr, "w:i")) : false;
    out += italic && text.trim() !== "" ? `{${text}}` : text;
  }
  return out;
}

// ---------------------------------------------------------------------------
// Footnotes
// ---------------------------------------------------------------------------

function buildFootnotes(
  footnotesXml: string | null,
  endnotesXml: string | null,
  ctx: Omit<InlineContext, "footnotes">
): Map<string, string> {
  const map = new Map<string, string>();
  const fullCtx: InlineContext = { ...ctx, footnotes: map };
  const parse = (xml: string | null, tag: string) => {
    if (!xml) return;
    const doc = new DOMParser().parseFromString(xml, "text/xml");
    const notes = doc.getElementsByTagName(tag);
    for (let i = 0; i < notes.length; i++) {
      const note = notes.item(i) as XmlElement;
      const id = note.getAttribute("w:id");
      const type = note.getAttribute("w:type");
      if (!id || type === "separator" || type === "continuationSeparator")
        continue;
      const paras = note.getElementsByTagName("w:p");
      let txt = "";
      for (let k = 0; k < paras.length; k++) {
        txt += renderFootnoteInline(paras.item(k) as XmlElement, fullCtx);
        if (k < paras.length - 1) txt += " ";
      }
      map.set(id, txt.trim());
    }
  };
  parse(footnotesXml, "w:footnote");
  parse(endnotesXml, "w:endnote");
  return map;
}

// ---------------------------------------------------------------------------
// Tableaux
// ---------------------------------------------------------------------------

function convertTable(tbl: XmlElement, ctx: InlineContext): string {
  const rows: string[] = [];
  for (const tr of childElements(tbl)) {
    if (tr.nodeName !== "w:tr") continue;
    const cells: string[] = [];
    for (const tc of childElements(tr)) {
      if (tc.nodeName !== "w:tc") continue;
      // concatene le texte de toutes les cellules-paragraphes
      let cellText = "";
      for (const p of childElements(tc)) {
        if (p.nodeName !== "w:p") continue;
        const tokens = tokenizeParagraph(p, ctx);
        const t = renderTokens(tokens).replace(/\n/g, " ").trim();
        cellText += (cellText && t ? " " : "") + t;
      }
      // les | litteraux sont echappes (cf. macro)
      cellText = cellText.replace(/\|/g, "<html>|</html>");
      cells.push(cellText);
    }
    if (cells.length) rows.push("|" + cells.join(" |") + " |");
  }
  return rows.join("\n");
}

// ---------------------------------------------------------------------------
// Conversion principale
// ---------------------------------------------------------------------------

interface Block {
  kind: "block" | "list" | "table";
  text: string;
}

function isListParagraph(p: XmlElement, semantic: Semantic): boolean {
  if (semantic === "list") return true;
  // listes a puces / numerotees via numPr
  const pPr = firstDescendant(p, "w:pPr");
  if (pPr && childByName(pPr, "w:numPr")) return true;
  return false;
}

export async function convertDocxToSpip(
  buffer: ArrayBuffer | Uint8Array
): Promise<ConvertResult> {
  const zip = await JSZip.loadAsync(buffer);

  const read = async (path: string): Promise<string | null> => {
    const f = zip.file(path);
    return f ? await f.async("string") : null;
  };

  const documentXml = await read("word/document.xml");
  if (!documentXml) {
    throw new Error(
      "Fichier .docx invalide : word/document.xml introuvable. Si votre fichier est un ancien .doc, ouvrez-le dans Word et enregistrez-le au format .docx."
    );
  }
  const stylesXml = await read("word/styles.xml");
  const relsXml = await read("word/_rels/document.xml.rels");
  const footnotesXml = await read("word/footnotes.xml");
  const endnotesXml = await read("word/endnotes.xml");

  const styles = buildStyleMap(stylesXml);
  const rels = buildRelMap(relsXml);

  const imageCounter = { n: 0 };
  const baseCtx = { styles, rels, imageCounter };
  const footnotes = buildFootnotes(footnotesXml, endnotesXml, baseCtx);
  const ctx: InlineContext = { ...baseCtx, footnotes };

  // couleur effective des styles "code"/"html" : on enrichit la detection
  // (au cas ou la couleur n'est definie que sur le style)
  // -> deja gere par paragraphSemantic (par nom).

  const doc = new DOMParser().parseFromString(documentXml, "text/xml");
  const bodyList = doc.getElementsByTagName("w:body");
  if (!bodyList.length) {
    throw new Error("Document Word vide (pas de corps).");
  }
  const body = bodyList.item(0) as XmlElement;

  const blocks: Block[] = [];

  for (const node of childElements(body)) {
    if (node.nodeName === "w:tbl") {
      const t = convertTable(node, ctx);
      if (t.trim()) blocks.push({ kind: "table", text: t });
      continue;
    }
    if (node.nodeName !== "w:p") continue;

    const p = node;
    const pPr = firstDescendant(p, "w:pPr");
    const pStyleEl = pPr ? childByName(pPr, "w:pStyle") : null;
    const styleId = pStyleEl?.getAttribute("w:val") ?? undefined;
    const semantic = paragraphSemantic(styleId, styles);

    const isList = isListParagraph(p, semantic);

    // couleur de paragraphe -> code/html si non detecte par le nom
    let effSemantic = semantic;
    if (effSemantic === "normal") {
      const col = colorSemantic(resolveStyleColor(styleId, styles));
      if (col) effSemantic = col;
    }

    const tokens = tokenizeParagraph(p, ctx);
    let text = renderTokens(tokens);

    // paragraphe vide -> ignore (la separation est geree au join)
    if (text.trim() === "") continue;

    // construction selon la semantique
    let blockKind: Block["kind"] = "block";
    let outText: string;

    if (isList) {
      outText = "- " + text.trim();
      blockKind = "list";
    } else {
      switch (effSemantic) {
        case "h1":
          outText = `{{{${text.trim()}}}}`;
          break;
        case "h2":
          outText = `{{${text.trim()}}}<br />`;
          break;
        case "h3":
          outText = `{${text.trim()}}<br />`;
          break;
        case "citation":
          outText = `<blockquote>${text.trim()}</blockquote>`;
          break;
        case "poesie":
          outText = `<poesie>${text.trim()}</poesie>`;
          break;
        case "code":
          outText = `<code>${stripSpip(text).trim()}</code>`;
          break;
        case "html":
          outText = `<html>${stripSpip(text).trim()}</html>`;
          break;
        case "liencode":
          outText = text; // brut
          break;
        default:
          // Normal
          outText = text;
      }
    }

    blocks.push({ kind: blockKind, text: outText });
  }

  // Assemblage : items de liste consecutifs sur lignes contigues, sinon ligne vide
  let spip = "";
  for (let i = 0; i < blocks.length; i++) {
    const cur = blocks[i];
    if (i > 0) {
      const prev = blocks[i - 1];
      spip += prev.kind === "list" && cur.kind === "list" ? "\n" : "\n\n";
    }
    spip += cur.text;
  }
  spip = spip.replace(/\n{3,}/g, "\n\n").trim();

  const warnings: string[] = [];
  if (imageCounter.n === 1) {
    warnings.push(
      "1 image detectee : pensez a la transferer lors de la creation de l'article SPIP (placeholder <IMG1|left>)."
    );
  } else if (imageCounter.n > 1) {
    warnings.push(
      `${imageCounter.n} images detectees : pensez a les transferer lors de la creation de l'article SPIP (placeholders <IMG1|left> ... <IMG${imageCounter.n}|left>).`
    );
  }

  return { spip, imageCount: imageCounter.n, warnings };
}

/** Retire les raccourcis SPIP de mise en forme d'un fragment (pour code/html). */
function stripSpip(s: string): string {
  return s
    .replace(/\{\{\s*\{([^}]*)\}\s*\}\}/g, "$1")
    .replace(/\{\{([^}]*)\}\}/g, "$1")
    .replace(/\{([^}]*)\}/g, "$1");
}
