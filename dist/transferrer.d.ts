import { LayoutMapping, TransferResult } from "./types";
import JSZip from "jszip";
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
export declare function transferSlide(sourceZip: JSZip, mapping: LayoutMapping, destSlideNumber: number, destLayoutRelTarget: string, sourceThemeXml?: string): Promise<TransferResult>;
//# sourceMappingURL=transferrer.d.ts.map