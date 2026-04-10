"use strict";
// import { DOMParser, XMLSerializer } from "xmldom";
// import {
//   ParsedSlide,
//   SlideLayout,
//   LayoutMapping,
//   Relationship,
//   TransferResult,
//   NS,
//   REL_TYPES,
// } from "./types";
// import {
//   processSlideRelationships,
//   generateUniqueRId,
//   buildRelsXml,
// } from "./mediaHandler";
// import JSZip from "jszip";
Object.defineProperty(exports, "__esModule", { value: true });
exports.transferSlide = transferSlide;
// const domParser = new DOMParser();
// const xmlSerializer = new XMLSerializer();
// const KEEP_SOURCE_FORMATTING = true;
// /**
// * Transfer content from a source slide into a new slide based on the destination layout.
// *
// * This is the core function: it clones the source shape tree, remaps rIds,
// * maps placeholders, and produces the new slide XML + rels.
// */
// export async function transferSlide(
//   sourceZip: JSZip,
//   mapping: LayoutMapping,
//   destSlideNumber: number,
//   destLayoutRelTarget: string, // relative path from new slide to layout, e.g., "../slideLayouts/slideLayout1.xml"
//   sourceThemeXml?: string
// ): Promise<TransferResult> {
//   const { sourceSlide, destinationLayout } = mapping;
//   const preserveCoverDesign =
//     !KEEP_SOURCE_FORMATTING && isCoverLayoutName(destinationLayout.name);
//   // Parse source slide XML
//   const sourceDoc = domParser.parseFromString(sourceSlide.xml, "text/xml");
//   // Build the new slide XML starting from a clean slide template
//   const newSlideDoc = createBlankSlideDoc();
//   const newSpTree = getOrCreateSpTree(newSlideDoc);
//   // Get the source spTree
//   const sourceSpTree = sourceDoc.getElementsByTagNameNS(NS.p, "spTree");
//   if (sourceSpTree.length === 0) {
//     throw new Error(`Slide ${sourceSlide.index}: No <p:spTree> found`);
//   }
//   const srcTree = sourceSpTree[0];
//   // Copy the spTree's <p:nvGrpSpPr> and <p:grpSpPr> (group shape properties) from source
//   const nvGrpSpPr = srcTree.getElementsByTagNameNS(NS.p, "nvGrpSpPr");
//   const grpSpPr = srcTree.getElementsByTagNameNS(NS.p, "grpSpPr");
//   // Clear newSpTree and add group shape properties
//   while (newSpTree.firstChild) {
//     newSpTree.removeChild(newSpTree.firstChild);
//   }
//   if (nvGrpSpPr.length > 0) {
//     newSpTree.appendChild(
//       newSlideDoc.importNode(nvGrpSpPr[0], true)
//     );
//   }
//   if (grpSpPr.length > 0) {
//     newSpTree.appendChild(
//       newSlideDoc.importNode(grpSpPr[0], true)
//     );
//   }
//   // Build placeholder map for destination layout
//   const destPlaceholderMap = new Map<string, typeof destinationLayout.placeholders[0]>();
//   for (const ph of destinationLayout.placeholders) {
//     const key = `${ph.type}_${ph.idx}`;
//     destPlaceholderMap.set(key, ph);
//   }
//   // Process each child of the source spTree
//   const children = srcTree.childNodes;
//   for (let i = 0; i < children.length; i++) {
//     const child = children[i];
//     if (child.nodeType !== 1) continue; // skip non-element nodes
//     const element = child as Element;
//     const localName = element.localName;
//     // Skip nvGrpSpPr and grpSpPr — already handled
//     if (localName === "nvGrpSpPr" || localName === "grpSpPr") continue;
//     // For cover layouts, keep template visuals and only import placeholder text boxes.
//     if (preserveCoverDesign) {
//       if (localName !== "sp") continue;
//       const isPlaceholderShape = shapeHasPlaceholder(element);
//       const hasTextShape = shapeHasText(element);
//       // Keep title/content text for first slide even when it is not a placeholder.
//       if (!isPlaceholderShape && !hasTextShape) continue;
//     }
//     // Import the node into the new document
//     const cloned = newSlideDoc.importNode(element, true) as Element;
//     // Handle placeholder shapes
//     if (localName === "sp") {
//       // Keep template-managed footer/page-number placeholders at the bottom.
//       // If we import these from source, they can override layout placement.
//       const phType = getPlaceholderType(cloned);
//       if (!KEEP_SOURCE_FORMATTING && phType && isTemplateFooterPlaceholder(phType)) {
//         continue;
//       }
//       const handled = handlePlaceholderShape(
//         cloned,
//         destPlaceholderMap,
//         newSlideDoc,
//         KEEP_SOURCE_FORMATTING
//       );
//       newSpTree.appendChild(handled);
//     } else {
//       // For all other shape types (pic, graphicFrame, grpSp, cxnSp), copy as-is
//       newSpTree.appendChild(cloned);
//     }
//   }
//   // Copy any elements outside spTree (like <p:transition>, <p:timing>, etc.)
//   // but skip <p:bg> (background) — let the layout/master handle it
//   const cSld = sourceDoc.getElementsByTagNameNS(NS.p, "cSld");
//   if (cSld.length > 0) {
//     const newCsld = newSlideDoc.getElementsByTagNameNS(NS.p, "cSld")[0];
//     if (newCsld) {
//       // Copy name attribute if present
//       const nameAttr = cSld[0].getAttribute("name");
//       if (nameAttr) {
//         newCsld.setAttribute("name", nameAttr);
//       }
//     }
//   }
//   // Copy <p:transition> if present
//   const transitions = sourceDoc.getElementsByTagNameNS(NS.p, "transition");
//   if (transitions.length > 0) {
//     const newSld = newSlideDoc.documentElement;
//     newSld.appendChild(
//       newSlideDoc.importNode(transitions[0], true)
//     );
//   }
//   // Copy <p:timing> if present
//   const timings = sourceDoc.getElementsByTagNameNS(NS.p, "timing");
//   if (timings.length > 0) {
//     const newSld = newSlideDoc.documentElement;
//     newSld.appendChild(
//       newSlideDoc.importNode(timings[0], true)
//     );
//   }
//   // Preserve source slide color mapping so copied content keeps original colors.
//   // Removing these nodes causes recoloring through destination theme slots.
//   // Now handle relationship remapping
//   const sourceSlideDir = sourceSlide.path.substring(
//     0,
//     sourceSlide.path.lastIndexOf("/")
//   );
//   // Collect existing rIds (will be populated as we create new ones)
//   const destExistingRIds = new Set<string>();
//   // Create the layout relationship first
//   const layoutRId = generateUniqueRId(destExistingRIds);
//   const {
//     rIdMap,
//     newRelationships,
//     mediaFiles,
//     chartFiles,
//     embeddedFiles,
//   } = await processSlideRelationships(
//     sourceZip,
//     sourceSlide.relationships,
//     sourceSlideDir,
//     destExistingRIds,
//     layoutRId
//   );
//   // Add layout relationship
//   newRelationships.unshift({
//     id: layoutRId,
//     type: REL_TYPES.slideLayout,
//     target: destLayoutRelTarget,
//   });
//   // Freeze theme-based colors to source RGB values so they don't shift in destination theme.
//   if (!KEEP_SOURCE_FORMATTING && sourceThemeXml) {
//     applyAbsoluteThemeColors(newSlideDoc, sourceThemeXml);
//   }
//   // Rewrite all rId references in the new slide XML
//   const slideXmlStr = xmlSerializer.serializeToString(newSlideDoc);
//   const rewrittenXml = rewriteRIds(slideXmlStr, rIdMap);
//   // Build the rels XML
//   const slideRelsXml = buildRelsXml(newRelationships);
//   return {
//     slideXml: rewrittenXml,
//     slideRelsXml,
//     mediaFiles,
//     chartFiles,
//     embeddedFiles,
//   };
// }
// function shapeHasPlaceholder(sp: Element): boolean {
//   const nvPr = sp.getElementsByTagNameNS(NS.p, "nvPr");
//   if (nvPr.length === 0) return false;
//   const ph = nvPr[0].getElementsByTagNameNS(NS.p, "ph");
//   return ph.length > 0;
// }
// function shapeHasText(sp: Element): boolean {
//   const textNodes = sp.getElementsByTagNameNS(NS.a, "t");
//   for (let i = 0; i < textNodes.length; i++) {
//     const value = (textNodes[i].textContent || "").trim();
//     if (value.length > 0) return true;
//   }
//   return false;
// }
// function isCoverLayoutName(name: string): boolean {
//   const n = name.toLowerCase().trim();
//   return n === "cover option 1" || n === "cover option 2";
// }
// function applyAbsoluteThemeColors(doc: Document, sourceThemeXml: string): void {
//   const schemeMap = parseThemeSchemeColors(sourceThemeXml);
//   if (schemeMap.size === 0) return;
//   // Only freeze colors for text run properties; do NOT touch shape/background fills.
//   const runPropTags = ["rPr", "defRPr", "endParaRPr"];
//   for (const tag of runPropTags) {
//     const runProps = doc.getElementsByTagNameNS(NS.a, tag);
//     for (let i = 0; i < runProps.length; i++) {
//       replaceSchemeColorsInSubtree(runProps[i] as Element, schemeMap);
//     }
//   }
//   // Some text inherits color from shape style fontRef (not from run props).
//   // Freeze only fontRef colors to preserve source text appearance.
//   const fontRefs = doc.getElementsByTagNameNS(NS.a, "fontRef");
//   for (let i = 0; i < fontRefs.length; i++) {
//     replaceSchemeColorsInSubtree(fontRefs[i] as Element, schemeMap);
//   }
// }
// function replaceSchemeColorsInSubtree(
//   root: Element,
//   schemeMap: Map<string, string>
// ): void {
//   const schemeNodes = root.getElementsByTagNameNS(NS.a, "schemeClr");
//   const toReplace: Element[] = [];
//   for (let i = 0; i < schemeNodes.length; i++) {
//     toReplace.push(schemeNodes[i] as Element);
//   }
//   for (const schemeNode of toReplace) {
//     const key = (schemeNode.getAttribute("val") || "").trim();
//     const rgb = schemeMap.get(key);
//     if (!rgb) continue;
//     const srgb = schemeNode.ownerDocument!.createElementNS(NS.a, "a:srgbClr");
//     srgb.setAttribute("val", rgb);
//     const parent = schemeNode.parentNode;
//     if (parent) parent.replaceChild(srgb, schemeNode);
//   }
// }
// function parseThemeSchemeColors(themeXml: string): Map<string, string> {
//   const map = new Map<string, string>();
//   const themeDoc = domParser.parseFromString(themeXml, "text/xml");
//   const clrSchemeNodes = themeDoc.getElementsByTagNameNS(NS.a, "clrScheme");
//   if (clrSchemeNodes.length === 0) return map;
//   const clrScheme = clrSchemeNodes[0];
//   const keys = [
//     "dk1",
//     "lt1",
//     "dk2",
//     "lt2",
//     "accent1",
//     "accent2",
//     "accent3",
//     "accent4",
//     "accent5",
//     "accent6",
//     "hlink",
//     "folHlink",
//     "tx1",
//     "tx2",
//     "bg1",
//     "bg2",
//   ];
//   for (const key of keys) {
//     const bucket = clrScheme.getElementsByTagNameNS(NS.a, key);
//     if (bucket.length === 0) continue;
//     const srgb = bucket[0].getElementsByTagNameNS(NS.a, "srgbClr");
//     if (srgb.length > 0) {
//       const val = (srgb[0].getAttribute("val") || "").toUpperCase();
//       if (val) map.set(key, val);
//       continue;
//     }
//     const sys = bucket[0].getElementsByTagNameNS(NS.a, "sysClr");
//     if (sys.length > 0) {
//       const val = (sys[0].getAttribute("lastClr") || "").toUpperCase();
//       if (val) map.set(key, val);
//     }
//   }
//   // Provide common aliases used in runs.
//   if (map.has("dk1")) map.set("tx1", map.get("dk1")!);
//   if (map.has("lt1")) map.set("bg1", map.get("lt1")!);
//   if (map.has("dk2")) map.set("tx2", map.get("dk2")!);
//   if (map.has("lt2")) map.set("bg2", map.get("lt2")!);
//   return map;
// }
// /**
// * Handle a <p:sp> element that may be a placeholder.
// * If it has <p:ph>, try to map it to a destination layout placeholder.
// */
// function handlePlaceholderShape(
//   sp: Element,
//   destPlaceholderMap: Map<string, { type: string; idx: number; x: number; y: number; cx: number; cy: number }>,
//   doc: Document,
//   keepSourceFormatting: boolean
// ): Element {
//   // Check if this sp has a <p:ph> child (inside <p:nvSpPr> -> <p:nvPr>)
//   const nvPr = sp.getElementsByTagNameNS(NS.p, "nvPr");
//   if (nvPr.length === 0) return sp;
//   const phElements = nvPr[0].getElementsByTagNameNS(NS.p, "ph");
//   if (phElements.length === 0) return sp;
//   const ph = phElements[0];
//   const phType = ph.getAttribute("type") || "body";
//   const phIdx = parseInt(ph.getAttribute("idx") || "0", 10);
//   const key = `${phType}_${phIdx}`;
//   // Also try matching by type only (idx=0 is common for title)
//   const destPh = destPlaceholderMap.get(key) ||
//     destPlaceholderMap.get(`${phType}_0`) ||
//     findByType(destPlaceholderMap, phType);
//   if (keepSourceFormatting) {
//     // "Keep Source Formatting": detach placeholder linkage so destination
//     // placeholder/theme text styles do not override source appearance.
//     const parent = ph.parentNode;
//     if (parent) parent.removeChild(ph);
//     ensureExplicitPosition(sp);
//     return sp;
//   }
//   if (destPh) {
//     // Match found: use destination placeholder's position/size,
//     // but keep source text styling/content as much as possible.
//     updateShapePosition(sp, destPh.x, destPh.y, destPh.cx, destPh.cy);
//     // Detach placeholder binding to avoid inheriting destination placeholder
//     // text styles/sizes (keeps source typography closer to original).
//     const parent = ph.parentNode;
//     if (parent) parent.removeChild(ph);
//   } else {
//     // No match: convert to freeform text box by removing the <p:ph> element
//     const parent = ph.parentNode;
//     if (parent) parent.removeChild(ph);
//     // Make sure the shape has explicit position values
//     // (it should already since we copied from source, but verify)
//     ensureExplicitPosition(sp);
//   }
//   return sp;
// }
// function getPlaceholderType(sp: Element): string | null {
//   const nvPr = sp.getElementsByTagNameNS(NS.p, "nvPr");
//   if (nvPr.length === 0) return null;
//   const phElements = nvPr[0].getElementsByTagNameNS(NS.p, "ph");
//   if (phElements.length === 0) return null;
//   return (phElements[0].getAttribute("type") || "body").trim();
// }
// function isTemplateFooterPlaceholder(phType: string): boolean {
//   const t = phType.toLowerCase();
//   return t === "sldnum" || t === "ftr" || t === "dt";
// }
// /**
// * Find a placeholder in the map matching by type (ignoring idx).
// */
// function findByType(
//   map: Map<string, { type: string; idx: number; x: number; y: number; cx: number; cy: number }>,
//   type: string
// ): { type: string; idx: number; x: number; y: number; cx: number; cy: number } | undefined {
//   for (const [, ph] of map) {
//     if (ph.type === type) return ph;
//   }
//   return undefined;
// }
// /**
// * Update the position (a:off) and extent (a:ext) of a shape element.
// */
// function updateShapePosition(
//   sp: Element,
//   x: number,
//   y: number,
//   cx: number,
//   cy: number
// ): void {
//   // Position lives inside <p:spPr> -> <a:xfrm> -> <a:off> and <a:ext>
//   const spPr = sp.getElementsByTagNameNS(NS.p, "spPr");
//   if (spPr.length === 0) return;
//   let xfrm = spPr[0].getElementsByTagNameNS(NS.a, "xfrm");
//   if (xfrm.length === 0) {
//     // Create xfrm element
//     const xfrmEl = sp.ownerDocument!.createElementNS(NS.a, "a:xfrm");
//     const offEl = sp.ownerDocument!.createElementNS(NS.a, "a:off");
//     offEl.setAttribute("x", x.toString());
//     offEl.setAttribute("y", y.toString());
//     const extEl = sp.ownerDocument!.createElementNS(NS.a, "a:ext");
//     extEl.setAttribute("cx", cx.toString());
//     extEl.setAttribute("cy", cy.toString());
//     xfrmEl.appendChild(offEl);
//     xfrmEl.appendChild(extEl);
//     spPr[0].insertBefore(xfrmEl, spPr[0].firstChild);
//     return;
//   }
//   const off = xfrm[0].getElementsByTagNameNS(NS.a, "off");
//   const ext = xfrm[0].getElementsByTagNameNS(NS.a, "ext");
//   if (off.length > 0 && x > 0 && y > 0) {
//     off[0].setAttribute("x", x.toString());
//     off[0].setAttribute("y", y.toString());
//   }
//   if (ext.length > 0 && cx > 0 && cy > 0) {
//     ext[0].setAttribute("cx", cx.toString());
//     ext[0].setAttribute("cy", cy.toString());
//   }
// }
// /**
// * Ensure a shape has explicit position values (not inherited from layout).
// * If a:off or a:ext is missing, this means the shape was relying on layout-level positioning.
// * We leave it as-is since the source had these values.
// */
// function ensureExplicitPosition(sp: Element): void {
//   // Already in the XML from source — no action needed unless they're truly missing
//   const spPr = sp.getElementsByTagNameNS(NS.p, "spPr");
//   if (spPr.length === 0) return;
//   const xfrm = spPr[0].getElementsByTagNameNS(NS.a, "xfrm");
//   if (xfrm.length === 0) {
//     // No transform at all — shape will be invisible. Add a default.
//     console.warn(
//       "[WARN] Shape converted from placeholder has no explicit position — may appear at (0,0)"
//     );
//   }
// }
// /**
// * Rewrite all rId references in an XML string using the provided mapping.
// */
// function rewriteRIds(xml: string, rIdMap: Map<string, string>): string {
//   let result = xml;
//   // Sort by rId length (longest first) to avoid partial replacements
//   // e.g., rId10 should be replaced before rId1
//   const sortedEntries = Array.from(rIdMap.entries()).sort(
//     (a, b) => b[0].length - a[0].length
//   );
//   for (const [oldRId, newRId] of sortedEntries) {
//     if (oldRId === newRId) continue;
//     // Replace in attribute values: r:embed="rId1", r:link="rId2", r:id="rId3"
//     // Use word boundary-aware replacement
//     const escapedOld = escapeRegex(oldRId);
//     // Match rId in attribute values — surrounded by quotes or as exact token
//     const pattern = new RegExp(`"${escapedOld}"`, "g");
//     result = result.replace(pattern, `"${newRId}"`);
//   }
//   return result;
// }
// function escapeRegex(str: string): string {
//   return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
// }
// /**
// * Create a blank slide XML document.
// */
// function createBlankSlideDoc(): Document {
//   const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
// <p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
//       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
//       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
//  <p:cSld>
//    <p:spTree>
//      <p:nvGrpSpPr>
//        <p:cNvPr id="1" name=""/>
//        <p:cNvGrpSpPr/>
//        <p:nvPr/>
//      </p:nvGrpSpPr>
//      <p:grpSpPr>
//        <a:xfrm>
//          <a:off x="0" y="0"/>
//          <a:ext cx="0" cy="0"/>
//          <a:chOff x="0" y="0"/>
//          <a:chExt cx="0" cy="0"/>
//        </a:xfrm>
//      </p:grpSpPr>
//    </p:spTree>
//  </p:cSld>
// </p:sld>`;
//   return domParser.parseFromString(xml, "text/xml");
// }
// /**
// * Get or create the <p:spTree> element in a slide document.
// */
// function getOrCreateSpTree(doc: Document): Element {
//   const spTree = doc.getElementsByTagNameNS(NS.p, "spTree");
//   if (spTree.length > 0) return spTree[0];
//   const cSld = doc.getElementsByTagNameNS(NS.p, "cSld");
//   if (cSld.length === 0) {
//     throw new Error("Invalid slide document: no <p:cSld> found");
//   }
//   const tree = doc.createElementNS(NS.p, "p:spTree");
//   cSld[0].appendChild(tree);
//   return tree;
// }
const xmldom_1 = require("xmldom");
const types_1 = require("./types");
const mediaHandler_1 = require("./mediaHandler");
const domParser = new xmldom_1.DOMParser();
const xmlSerializer = new xmldom_1.XMLSerializer();
// ─── KEY FLAG ────────────────────────────────────────────────────────────────
// true  → bake source RGB colors into the XML so they never shift, and keep
//         all shape/text positioning from the source slide.
// false → let destination theme/layout drive colors and placeholder positions.
const KEEP_SOURCE_FORMATTING = true;
// ─────────────────────────────────────────────────────────────────────────────
/**
 * Transfer content from a source slide into a new slide based on the destination layout.
 *
 * Core behavior with KEEP_SOURCE_FORMATTING = true
 * ─────────────────────────────────────────────────
 * 1. All shapes (placeholder or not) are copied as-is from source.
 * 2. <p:ph> tags are NOT removed — they stay to keep the OOXML inheritance
 *    chain intact. Without <p:ph>, schemeClr values resolve against the
 *    DESTINATION theme → colors shift. We avoid that.
 * 3. After the shape tree is built, applyAbsoluteThemeColors() freezes every
 *    schemeClr in the document to its concrete sRGB value from the SOURCE
 *    theme. This makes colors completely immune to destination theme slots.
 * 4. Shape fills, lines, effects, and text runs are all frozen.
 */
async function transferSlide(sourceZip, mapping, destSlideNumber, destLayoutRelTarget, sourceThemeXml) {
    const { sourceSlide, destinationLayout } = mapping;
    const preserveCoverDesign = !KEEP_SOURCE_FORMATTING && isCoverLayoutName(destinationLayout.name);
    // Parse source slide XML
    const sourceDoc = domParser.parseFromString(sourceSlide.xml, "text/xml");
    // Build the new slide XML starting from a clean slide template
    const newSlideDoc = createBlankSlideDoc();
    const newSpTree = getOrCreateSpTree(newSlideDoc);
    // Get the source spTree
    const sourceSpTree = sourceDoc.getElementsByTagNameNS(types_1.NS.p, "spTree");
    if (sourceSpTree.length === 0) {
        throw new Error(`Slide ${sourceSlide.index}: No <p:spTree> found`);
    }
    const srcTree = sourceSpTree[0];
    // Copy the spTree's <p:nvGrpSpPr> and <p:grpSpPr> from source
    const nvGrpSpPr = srcTree.getElementsByTagNameNS(types_1.NS.p, "nvGrpSpPr");
    const grpSpPr = srcTree.getElementsByTagNameNS(types_1.NS.p, "grpSpPr");
    while (newSpTree.firstChild) {
        newSpTree.removeChild(newSpTree.firstChild);
    }
    if (nvGrpSpPr.length > 0) {
        newSpTree.appendChild(newSlideDoc.importNode(nvGrpSpPr[0], true));
    }
    if (grpSpPr.length > 0) {
        newSpTree.appendChild(newSlideDoc.importNode(grpSpPr[0], true));
    }
    // Build placeholder map for destination layout
    const destPlaceholderMap = new Map();
    for (const ph of destinationLayout.placeholders) {
        const key = `${ph.type}_${ph.idx}`;
        destPlaceholderMap.set(key, ph);
    }
    // Process each child of the source spTree
    const children = srcTree.childNodes;
    for (let i = 0; i < children.length; i++) {
        const child = children[i];
        if (child.nodeType !== 1)
            continue;
        const element = child;
        const localName = element.localName;
        if (localName === "nvGrpSpPr" || localName === "grpSpPr")
            continue;
        if (preserveCoverDesign) {
            if (localName !== "sp")
                continue;
            const isPlaceholderShape = shapeHasPlaceholder(element);
            const hasTextShape = shapeHasText(element);
            if (!isPlaceholderShape && !hasTextShape)
                continue;
        }
        const cloned = newSlideDoc.importNode(element, true);
        if (localName === "sp") {
            const phType = getPlaceholderType(cloned);
            if (!KEEP_SOURCE_FORMATTING && phType && isTemplateFooterPlaceholder(phType)) {
                continue;
            }
            const handled = handlePlaceholderShape(cloned, destPlaceholderMap, newSlideDoc, KEEP_SOURCE_FORMATTING);
            newSpTree.appendChild(handled);
        }
        else {
            newSpTree.appendChild(cloned);
        }
    }
    // Copy <p:cSld> name attribute
    const cSld = sourceDoc.getElementsByTagNameNS(types_1.NS.p, "cSld");
    if (cSld.length > 0) {
        const newCsld = newSlideDoc.getElementsByTagNameNS(types_1.NS.p, "cSld")[0];
        if (newCsld) {
            const nameAttr = cSld[0].getAttribute("name");
            if (nameAttr)
                newCsld.setAttribute("name", nameAttr);
        }
    }
    // Copy <p:bg> (background) — IMPORTANT for source formatting preservation.
    // Previously this was skipped ("let the layout handle it"), but that causes
    // background colors to shift to the destination theme's background slot.
    if (KEEP_SOURCE_FORMATTING) {
        const bgElements = sourceDoc.getElementsByTagNameNS(types_1.NS.p, "bg");
        if (bgElements.length > 0) {
            const newCsld = newSlideDoc.getElementsByTagNameNS(types_1.NS.p, "cSld")[0];
            if (newCsld) {
                const spTreeEl = newCsld.getElementsByTagNameNS(types_1.NS.p, "spTree")[0];
                newCsld.insertBefore(newSlideDoc.importNode(bgElements[0], true), spTreeEl || null);
            }
        }
    }
    // Copy <p:transition>
    const transitions = sourceDoc.getElementsByTagNameNS(types_1.NS.p, "transition");
    if (transitions.length > 0) {
        newSlideDoc.documentElement.appendChild(newSlideDoc.importNode(transitions[0], true));
    }
    // Copy <p:timing>
    const timings = sourceDoc.getElementsByTagNameNS(types_1.NS.p, "timing");
    if (timings.length > 0) {
        newSlideDoc.documentElement.appendChild(newSlideDoc.importNode(timings[0], true));
    }
    // ── COLOR FREEZING ────────────────────────────────────────────────────────
    // Convert every schemeClr in the new slide to its concrete sRGB value from
    // the SOURCE theme. This must happen BEFORE we serialize to XML, and must
    // run regardless of KEEP_SOURCE_FORMATTING so colors never shift.
    //
    // Why this is necessary even with <p:ph> kept intact:
    //   The <p:ph> tag keeps the shape linked to its layout/master, but once
    //   this slide lives in a different PPTX the theme resolver follows the
    //   DESTINATION theme. Freezing to RGB severs that dependency entirely.
    if (sourceThemeXml) {
        applyAbsoluteThemeColors(newSlideDoc, sourceThemeXml);
    }
    // ─────────────────────────────────────────────────────────────────────────
    // Relationship remapping
    const sourceSlideDir = sourceSlide.path.substring(0, sourceSlide.path.lastIndexOf("/"));
    const destExistingRIds = new Set();
    const layoutRId = (0, mediaHandler_1.generateUniqueRId)(destExistingRIds);
    const { rIdMap, newRelationships, mediaFiles, chartFiles, embeddedFiles } = await (0, mediaHandler_1.processSlideRelationships)(sourceZip, sourceSlide.relationships, sourceSlideDir, destExistingRIds, layoutRId);
    newRelationships.unshift({
        id: layoutRId,
        type: types_1.REL_TYPES.slideLayout,
        target: destLayoutRelTarget,
    });
    const slideXmlStr = xmlSerializer.serializeToString(newSlideDoc);
    const rewrittenXml = rewriteRIds(slideXmlStr, rIdMap);
    const slideRelsXml = (0, mediaHandler_1.buildRelsXml)(newRelationships);
    return {
        slideXml: rewrittenXml,
        slideRelsXml,
        mediaFiles,
        chartFiles,
        embeddedFiles,
    };
}
// ─── COLOR FREEZING ──────────────────────────────────────────────────────────
/**
 * Walk the entire slide document and replace every <a:schemeClr> node with
 * an <a:srgbClr> node using the concrete hex value from the source theme.
 *
 * Covers:
 *  - Text run colors (rPr, defRPr, endParaRPr, fontRef)
 *  - Shape fills (solidFill inside spPr, bg, grpSpPr)
 *  - Line colors (ln)
 *  - Effect colors (effectLst, effectDag)
 *  - Table cell fills
 *  - Gradient stops (gs)
 *  - Any other element that may contain schemeClr
 *
 * Child modifier nodes (<a:lumMod>, <a:lumOff>, <a:alpha>, etc.) are
 * preserved by moving them into the new <a:srgbClr> element.
 */
function applyAbsoluteThemeColors(doc, sourceThemeXml) {
    const schemeMap = parseThemeSchemeColors(sourceThemeXml);
    if (schemeMap.size === 0)
        return;
    // Collect ALL schemeClr nodes in the document in one pass
    const allSchemeNodes = doc.getElementsByTagNameNS(types_1.NS.a, "schemeClr");
    // We must snapshot the list first because replacing nodes invalidates the
    // live HTMLCollection as we iterate.
    const snapshot = [];
    for (let i = 0; i < allSchemeNodes.length; i++) {
        snapshot.push(allSchemeNodes[i]);
    }
    for (const schemeNode of snapshot) {
        const key = (schemeNode.getAttribute("val") || "").trim();
        const rgb = schemeMap.get(key);
        // Build the replacement <a:srgbClr> node
        const srgb = schemeNode.ownerDocument.createElementNS(types_1.NS.a, "a:srgbClr");
        if (rgb) {
            srgb.setAttribute("val", rgb);
        }
        else {
            // Unknown scheme slot — default to black so the shape is still visible
            srgb.setAttribute("val", "000000");
        }
        // Preserve child modifier nodes (lumMod, lumOff, shade, tint, alpha, etc.)
        // These describe transformations on top of the base color and must be kept.
        const childModifiers = Array.from(schemeNode.childNodes);
        for (const child of childModifiers) {
            srgb.appendChild(schemeNode.ownerDocument.importNode(child, true));
        }
        const parent = schemeNode.parentNode;
        if (parent)
            parent.replaceChild(srgb, schemeNode);
    }
}
/**
 * Parse the source theme XML and return a map of scheme color slot → hex RGB.
 * Handles both <a:srgbClr> and <a:sysClr lastClr="..."> entries.
 * Also registers common aliases (dk1→tx1, lt1→bg1, dk2→tx2, lt2→bg2).
 */
function parseThemeSchemeColors(themeXml) {
    const map = new Map();
    const themeDoc = domParser.parseFromString(themeXml, "text/xml");
    const clrSchemeNodes = themeDoc.getElementsByTagNameNS(types_1.NS.a, "clrScheme");
    if (clrSchemeNodes.length === 0)
        return map;
    const clrScheme = clrSchemeNodes[0];
    const slots = [
        "dk1", "lt1", "dk2", "lt2",
        "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
        "hlink", "folHlink",
    ];
    for (const slot of slots) {
        const bucket = clrScheme.getElementsByTagNameNS(types_1.NS.a, slot);
        if (bucket.length === 0)
            continue;
        const srgb = bucket[0].getElementsByTagNameNS(types_1.NS.a, "srgbClr");
        if (srgb.length > 0) {
            const val = (srgb[0].getAttribute("val") || "").toUpperCase();
            if (val)
                map.set(slot, val);
            continue;
        }
        const sys = bucket[0].getElementsByTagNameNS(types_1.NS.a, "sysClr");
        if (sys.length > 0) {
            const val = (sys[0].getAttribute("lastClr") || "").toUpperCase();
            if (val)
                map.set(slot, val);
        }
    }
    // Register aliases used in run/shape color references
    if (map.has("dk1"))
        map.set("tx1", map.get("dk1"));
    if (map.has("lt1"))
        map.set("bg1", map.get("lt1"));
    if (map.has("dk2"))
        map.set("tx2", map.get("dk2"));
    if (map.has("lt2"))
        map.set("bg2", map.get("lt2"));
    return map;
}
// ─── SHAPE HANDLING ──────────────────────────────────────────────────────────
function shapeHasPlaceholder(sp) {
    const nvPr = sp.getElementsByTagNameNS(types_1.NS.p, "nvPr");
    if (nvPr.length === 0)
        return false;
    return nvPr[0].getElementsByTagNameNS(types_1.NS.p, "ph").length > 0;
}
function shapeHasText(sp) {
    const textNodes = sp.getElementsByTagNameNS(types_1.NS.a, "t");
    for (let i = 0; i < textNodes.length; i++) {
        if ((textNodes[i].textContent || "").trim().length > 0)
            return true;
    }
    return false;
}
function isCoverLayoutName(name) {
    const n = name.toLowerCase().trim();
    return n === "cover option 1" || n === "cover option 2";
}
function getPlaceholderType(sp) {
    const nvPr = sp.getElementsByTagNameNS(types_1.NS.p, "nvPr");
    if (nvPr.length === 0)
        return null;
    const phElements = nvPr[0].getElementsByTagNameNS(types_1.NS.p, "ph");
    if (phElements.length === 0)
        return null;
    return (phElements[0].getAttribute("type") || "body").trim();
}
function isTemplateFooterPlaceholder(phType) {
    const t = phType.toLowerCase();
    return t === "sldnum" || t === "ftr" || t === "dt";
}
/**
 * Handle a <p:sp> element that may be a placeholder.
 *
 * KEEP_SOURCE_FORMATTING = true behavior:
 *   - <p:ph> is NOT removed. Removing it was the original bug that caused
 *     colors to shift, because schemeClr values then resolved against the
 *     destination theme. We keep <p:ph> intact and rely on applyAbsoluteThemeColors
 *     to freeze colors instead.
 *   - Explicit position is ensured so the shape appears where the source had it.
 *
 * KEEP_SOURCE_FORMATTING = false behavior (destination-driven layout):
 *   - Try to map to a destination placeholder by type+idx.
 *   - If matched, use destination position/size.
 *   - If not matched, convert to freeform textbox by removing <p:ph>.
 *   - Footer/page-number placeholders from source are dropped entirely.
 */
function handlePlaceholderShape(sp, destPlaceholderMap, doc, keepSourceFormatting) {
    const nvPr = sp.getElementsByTagNameNS(types_1.NS.p, "nvPr");
    if (nvPr.length === 0)
        return sp;
    const phElements = nvPr[0].getElementsByTagNameNS(types_1.NS.p, "ph");
    if (phElements.length === 0)
        return sp;
    const ph = phElements[0];
    const phType = ph.getAttribute("type") || "body";
    const phIdx = parseInt(ph.getAttribute("idx") || "0", 10);
    if (keepSourceFormatting) {
        // ── KEEP SOURCE FORMATTING ────────────────────────────────────────────
        // Do NOT remove <p:ph>. Keep it so schemeClr still has a valid
        // inheritance path (even if applyAbsoluteThemeColors will freeze it).
        // Just make sure we have an explicit position so the shape doesn't
        // collapse to (0,0) if the destination layout lacks this placeholder.
        ensureExplicitPosition(sp);
        return sp;
    }
    // ── DESTINATION-DRIVEN LAYOUT ─────────────────────────────────────────
    const key = `${phType}_${phIdx}`;
    const destPh = destPlaceholderMap.get(key) ||
        destPlaceholderMap.get(`${phType}_0`) ||
        findByType(destPlaceholderMap, phType);
    if (destPh) {
        updateShapePosition(sp, destPh.x, destPh.y, destPh.cx, destPh.cy);
        // Remove ph linkage to avoid inheriting destination text styles
        const parent = ph.parentNode;
        if (parent)
            parent.removeChild(ph);
    }
    else {
        // No match — convert to freeform textbox
        const parent = ph.parentNode;
        if (parent)
            parent.removeChild(ph);
        ensureExplicitPosition(sp);
    }
    return sp;
}
function findByType(map, type) {
    for (const [, ph] of map) {
        if (ph.type === type)
            return ph;
    }
    return undefined;
}
// ─── POSITION UTILITIES ──────────────────────────────────────────────────────
function updateShapePosition(sp, x, y, cx, cy) {
    const spPr = sp.getElementsByTagNameNS(types_1.NS.p, "spPr");
    if (spPr.length === 0)
        return;
    const xfrmList = spPr[0].getElementsByTagNameNS(types_1.NS.a, "xfrm");
    if (xfrmList.length === 0) {
        const xfrmEl = sp.ownerDocument.createElementNS(types_1.NS.a, "a:xfrm");
        const offEl = sp.ownerDocument.createElementNS(types_1.NS.a, "a:off");
        offEl.setAttribute("x", x.toString());
        offEl.setAttribute("y", y.toString());
        const extEl = sp.ownerDocument.createElementNS(types_1.NS.a, "a:ext");
        extEl.setAttribute("cx", cx.toString());
        extEl.setAttribute("cy", cy.toString());
        xfrmEl.appendChild(offEl);
        xfrmEl.appendChild(extEl);
        spPr[0].insertBefore(xfrmEl, spPr[0].firstChild);
        return;
    }
    const off = xfrmList[0].getElementsByTagNameNS(types_1.NS.a, "off");
    const ext = xfrmList[0].getElementsByTagNameNS(types_1.NS.a, "ext");
    if (off.length > 0 && x > 0 && y > 0) {
        off[0].setAttribute("x", x.toString());
        off[0].setAttribute("y", y.toString());
    }
    if (ext.length > 0 && cx > 0 && cy > 0) {
        ext[0].setAttribute("cx", cx.toString());
        ext[0].setAttribute("cy", cy.toString());
    }
}
function ensureExplicitPosition(sp) {
    const spPr = sp.getElementsByTagNameNS(types_1.NS.p, "spPr");
    if (spPr.length === 0)
        return;
    const xfrm = spPr[0].getElementsByTagNameNS(types_1.NS.a, "xfrm");
    if (xfrm.length === 0) {
        console.warn("[WARN] Placeholder shape has no explicit position — may appear at (0,0). " +
            "Consider adding a default xfrm in the source slide.");
    }
}
// ─── RID REMAPPING ───────────────────────────────────────────────────────────
function rewriteRIds(xml, rIdMap) {
    let result = xml;
    // Sort longest-first to prevent partial replacement (rId10 before rId1)
    const sortedEntries = Array.from(rIdMap.entries()).sort((a, b) => b[0].length - a[0].length);
    for (const [oldRId, newRId] of sortedEntries) {
        if (oldRId === newRId)
            continue;
        const escapedOld = escapeRegex(oldRId);
        const pattern = new RegExp(`"${escapedOld}"`, "g");
        result = result.replace(pattern, `"${newRId}"`);
    }
    return result;
}
function escapeRegex(str) {
    return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
// ─── SLIDE DOCUMENT BOOTSTRAP ────────────────────────────────────────────────
function createBlankSlideDoc() {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>
</p:sld>`;
    return domParser.parseFromString(xml, "text/xml");
}
function getOrCreateSpTree(doc) {
    const spTree = doc.getElementsByTagNameNS(types_1.NS.p, "spTree");
    if (spTree.length > 0)
        return spTree[0];
    const cSld = doc.getElementsByTagNameNS(types_1.NS.p, "cSld");
    if (cSld.length === 0) {
        throw new Error("Invalid slide document: no <p:cSld> found");
    }
    const tree = doc.createElementNS(types_1.NS.p, "p:spTree");
    cSld[0].appendChild(tree);
    return tree;
}
//# sourceMappingURL=transferrer.js.map