"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.mapLayouts = mapLayouts;
const types_1 = require("./types");
const xmldom_1 = require("xmldom");
const types_2 = require("./types");
const domParser = new xmldom_1.DOMParser();
/**
* For each source slide, find the best-matching layout in the destination template.
*
* Strategy:
* 1. Try exact match by layout name (compare source slide's layout name to dest layout names)
* 2. Try match by placeholder count similarity
* 3. Fallback to "Blank" layout or first available layout
*/
function mapLayouts(source, destination, sourceSlides) {
    const destLayouts = destination.slideLayouts;
    const allowedByUserLayouts = destLayouts.filter((l) => isUserAllowedLayoutName(l.name));
    const allowedSource = allowedByUserLayouts.length > 0 ? allowedByUserLayouts : destLayouts;
    const basePreferredLayouts = allowedSource.filter((l) => !isClosingLayoutName(l.name) && !isWhiteCanvasLayoutName(l.name));
    const candidateLayouts = basePreferredLayouts.length > 0 ? basePreferredLayouts : destLayouts;
    const dateFriendlyLayouts = candidateLayouts.filter((l) => isDateFriendlyLayoutName(l.name));
    const sourceLayoutCache = new Map();
    let fallbackCursor = 0;
    let nonWhiteCursor = 0;
    let lastChosenLayoutName = "";
    const mappings = [];
    for (const slide of sourceSlides) {
        const prefersWhiteCanvas = false;
        const hasImages = slideHasImages(slide);
        const hasCharts = slideHasCharts(slide);
        const textStats = getSlideTextStats(slide);
        const prefersSimpleTextLayout = !prefersWhiteCanvas &&
            !hasCharts &&
            (textStats.nonEmptyLines >= 2 || textStats.characters >= 40);
        const nonFrontMatterLayouts = candidateLayouts;
        // Rule: first slide should always use a cover layout.
        if (slide.index === 1) {
            const coverLayout = candidateLayouts.find((l) => isCoverLayoutName(l.name)) ||
                candidateLayouts.find((l) => l.name.toLowerCase().trim() === "cover option 1") ||
                candidateLayouts[0] ||
                null;
            if (coverLayout) {
                lastChosenLayoutName = coverLayout.name;
                mappings.push({
                    sourceSlide: slide,
                    destinationLayout: coverLayout,
                    matchType: "exact-name",
                });
                continue;
            }
        }
        let perSlideCandidates = nonFrontMatterLayouts;
        // Keep date/page-number visible from theme: prefer layouts that support both.
        if (slide.index > 1) {
            const footerReady = perSlideCandidates.filter((l) => layoutSupportsDateAndSlideNumber(l));
            if (footerReady.length > 0) {
                perSlideCandidates = footerReady;
            }
        }
        // Rule: all non-cover slides use date-capable layouts from the new theme.
        if (slide.index > 1 && dateFriendlyLayouts.length > 0) {
            const chosen = dateFriendlyLayouts[(slide.index - 2) % dateFriendlyLayouts.length];
            lastChosenLayoutName = chosen.name;
            mappings.push({
                sourceSlide: slide,
                destinationLayout: chosen,
                matchType: "blank-fallback",
            });
            continue;
        }
        if (prefersSimpleTextLayout) {
            const simpleTextLayouts = perSlideCandidates.filter((l) => isTextContentLayoutName(l.name));
            if (simpleTextLayouts.length > 0) {
                perSlideCandidates = simpleTextLayouts;
            }
        }
        const activeCandidates = perSlideCandidates.length > 0
            ? perSlideCandidates
            : nonFrontMatterLayouts.length > 0
                ? nonFrontMatterLayouts
                : candidateLayouts;
        let bestMatch = null;
        let matchType = "blank-fallback";
        // Get source slide's layout info
        const sourceLayout = getSourceSlideLayout(source, slide, sourceLayoutCache);
        const sourceLayoutName = sourceLayout?.name?.toLowerCase().trim() || "";
        const sourcePlaceholders = sourceLayout?.placeholders || [];
        // Strategy 1: Exact name match
        if (sourceLayoutName) {
            bestMatch =
                activeCandidates.find((dl) => dl.name.toLowerCase().trim() === sourceLayoutName) || null;
            if (bestMatch) {
                matchType = "exact-name";
            }
        }
        // Strategy 1b: Partial name match (e.g., "Title Slide" matches "Title Slide")
        if (!bestMatch && sourceLayoutName) {
            bestMatch =
                activeCandidates.find((dl) => dl.name.toLowerCase().trim().includes(sourceLayoutName) ||
                    sourceLayoutName.includes(dl.name.toLowerCase().trim())) || null;
            if (bestMatch) {
                matchType = "exact-name";
            }
        }
        // Strategy 2: Match by placeholder types
        if (!bestMatch && sourcePlaceholders.length > 0) {
            const sourcePhTypes = new Set(sourcePlaceholders.map((p) => p.type));
            const sourceHasVisualPriority = prefersWhiteCanvas || hasCharts;
            let bestScore = -1;
            for (const dl of activeCandidates) {
                const destPhTypes = new Set(dl.placeholders.map((p) => p.type));
                // Count matching placeholder types
                let score = 0;
                for (const t of sourcePhTypes) {
                    if (destPhTypes.has(t))
                        score++;
                }
                // Penalize extra placeholders in dest
                const extraInDest = dl.placeholders.length - score;
                let adjustedScore = score - extraInDest * 0.1;
                if (sourceHasVisualPriority && isImageFriendlyLayout(dl)) {
                    adjustedScore += 1.5;
                }
                if (adjustedScore > bestScore) {
                    bestScore = adjustedScore;
                    bestMatch = dl;
                    matchType = "placeholder-count";
                }
            }
            // Enforce footer/date-capable layouts for non-cover slides.
            if (slide.index > 1 &&
                bestMatch &&
                !layoutSupportsDateAndSlideNumber(bestMatch)) {
                bestMatch = null;
            }
            // Only accept if at least one placeholder matched
            if (bestScore <= 0) {
                bestMatch = null;
            }
        }
        // Simple rule: for non-image-heavy slides, avoid repeating the same layout.
        if (!prefersWhiteCanvas) {
            const diversified = pickNextNonWhiteLayout(activeCandidates, bestMatch, lastChosenLayoutName, nonWhiteCursor);
            if (diversified) {
                bestMatch = diversified;
                nonWhiteCursor++;
            }
        }
        // Strategy 3: Fallback
        if (!bestMatch) {
            const fallbackCandidates = prefersSimpleTextLayout
                ? activeCandidates.filter((l) => isTextContentLayoutName(l.name))
                : activeCandidates;
            const fallbackPool = fallbackCandidates.length > 0 ? fallbackCandidates : activeCandidates;
            bestMatch =
                pickRotatingFallbackLayout(fallbackPool, fallbackCursor) ||
                    fallbackPool[0] ||
                    destLayouts[0] ||
                    null;
            fallbackCursor++;
            matchType = "blank-fallback";
            if (!bestMatch) {
                console.error(`[ERROR] No layouts available in destination template for slide ${slide.index}`);
                // Use first layout anyway
                bestMatch = destLayouts[0];
            }
            console.warn(`[WARN] Slide ${slide.index}: No matching layout found, using "${bestMatch?.name || "unknown"}" as fallback`);
        }
        if (bestMatch) {
            lastChosenLayoutName = bestMatch.name;
            mappings.push({
                sourceSlide: slide,
                destinationLayout: bestMatch,
                matchType,
            });
        }
    }
    return mappings;
}
/**
* Find a "Blank" layout in the destination's layouts.
*/
function findBlankLayout(layouts) {
    // Try exact match first
    const blank = layouts.find((l) => l.name.toLowerCase().trim() === "blank");
    if (blank)
        return blank;
    // Try contains match
    const blankish = layouts.find((l) => l.name.toLowerCase().includes("blank"));
    if (blankish)
        return blankish;
    // Find layout with fewest placeholders
    if (layouts.length > 0) {
        return layouts.reduce((min, l) => l.placeholders.length < min.placeholders.length ? l : min);
    }
    return null;
}
/**
* Get the layout used by a source slide (from the source presentation's parsed layouts).
*/
function getSourceSlideLayout(source, slide, cache) {
    const layoutPath = slide.layoutResolvedPath;
    if (!layoutPath)
        return null;
    if (cache.has(layoutPath)) {
        return cache.get(layoutPath);
    }
    const layout = source.slideLayouts.find((l) => l.path === layoutPath) || null;
    cache.set(layoutPath, layout);
    return layout;
}
function isDividerLayoutName(name) {
    const n = name.toLowerCase();
    return (n.includes("divider") ||
        n.includes("separator") ||
        n.includes("seperator"));
}
function isClosingLayoutName(name) {
    const n = name.toLowerCase();
    return (n.includes("thank you") ||
        n.includes("thankyou") ||
        n.includes("thanks") ||
        n.includes("closing") ||
        n.includes("end slide") ||
        n === "end");
}
function slideHasImages(slide) {
    for (const [, rel] of slide.relationships) {
        if (rel.type === types_1.REL_TYPES.image)
            return true;
    }
    return false;
}
function isImageFriendlyLayout(layout) {
    const types = new Set(layout.placeholders.map((p) => p.type.toLowerCase()));
    return (types.has("pic") ||
        types.has("obj") ||
        types.has("chart") ||
        layout.name.toLowerCase().includes("picture") ||
        layout.name.toLowerCase().includes("photo") ||
        layout.name.toLowerCase().includes("image"));
}
function isWhiteCanvasLayoutName(name) {
    const n = name.toLowerCase();
    return n.includes("white canvas") || n === "canvas";
}
function isFrontMatterLayoutName(name) {
    const n = name.toLowerCase();
    return (n.includes("cover") ||
        n.includes("title slide") ||
        n === "title" ||
        n.includes("statement") ||
        n.includes("agenda") ||
        n.includes("intro"));
}
function pickRotatingFallbackLayout(layouts, cursor) {
    if (layouts.length === 0)
        return null;
    const preferred = layouts.filter((l) => !isWhiteCanvasLayoutName(l.name) && !isFrontMatterLayoutName(l.name));
    const pool = preferred.length > 0 ? preferred : layouts;
    return pool[cursor % pool.length] || null;
}
function isChartLayoutName(name) {
    const n = name.toLowerCase();
    return n.includes("chart") || n.includes("data");
}
function isImageContentLayoutName(name) {
    const n = name.toLowerCase();
    return (n.includes("image") ||
        n.includes("picture") ||
        n.includes("photo") ||
        n.includes("headshot") ||
        n.includes("case study") ||
        n.includes("content layout 3") ||
        n.includes("content layout 4") ||
        n.includes("content layout 5"));
}
function isTextContentLayoutName(name) {
    const n = name.toLowerCase();
    return (n.includes("basic layout") ||
        n.includes("gray basic") ||
        n.includes("content layout") ||
        n.includes("creative layout") ||
        n.includes("schedule") ||
        n.includes("statement"));
}
function slideHasCharts(slide) {
    for (const [, rel] of slide.relationships) {
        if (rel.type === types_1.REL_TYPES.chart)
            return true;
    }
    return false;
}
function getSlideTextStats(slide) {
    const doc = domParser.parseFromString(slide.xml, "text/xml");
    const textNodes = doc.getElementsByTagNameNS(types_2.NS.a, "t");
    let characters = 0;
    let nonEmptyLines = 0;
    for (let i = 0; i < textNodes.length; i++) {
        const value = (textNodes[i].textContent || "").trim();
        if (!value)
            continue;
        nonEmptyLines++;
        characters += value.length;
    }
    return { characters, nonEmptyLines };
}
function slideNeedsWhiteCanvas(slide) {
    const doc = domParser.parseFromString(slide.xml, "text/xml");
    const slideArea = 9144000 * 6858000; // default 16:9 EMU area
    const largeImageRatio = 0.24;
    let hasLargePicture = false;
    const pics = doc.getElementsByTagNameNS(types_2.NS.p, "pic");
    for (let i = 0; i < pics.length; i++) {
        const pic = pics[i];
        const ext = pic.getElementsByTagNameNS(types_2.NS.a, "ext");
        if (ext.length === 0)
            continue;
        const cx = parseInt(ext[0].getAttribute("cx") || "0", 10);
        const cy = parseInt(ext[0].getAttribute("cy") || "0", 10);
        if (cx > 0 && cy > 0 && (cx * cy) / slideArea >= largeImageRatio) {
            hasLargePicture = true;
            break;
        }
    }
    return hasLargePicture;
}
function pickNextNonWhiteLayout(layouts, currentBest, lastLayoutName, cursor) {
    const nonWhite = layouts.filter((l) => !isWhiteCanvasLayoutName(l.name));
    if (nonWhite.length === 0)
        return currentBest;
    // Prefer rotating through different layouts.
    const rotated = nonWhite[cursor % nonWhite.length];
    if (!currentBest)
        return rotated;
    if (currentBest.name !== lastLayoutName)
        return currentBest;
    if (rotated.name !== lastLayoutName)
        return rotated;
    const alt = nonWhite.find((l) => l.name !== lastLayoutName);
    return alt || currentBest;
}
function isPlainContentLayoutName(name) {
    const n = name.toLowerCase();
    if (isWhiteCanvasLayoutName(name))
        return false;
    if (n.includes("creative"))
        return false;
    if (n.includes("case study"))
        return false;
    if (n.includes("image"))
        return false;
    if (n.includes("picture"))
        return false;
    if (n.includes("photo"))
        return false;
    if (n.includes("headshot"))
        return false;
    return (n.includes("basic layout") ||
        n.includes("gray basic") ||
        n.includes("content layout") ||
        n.includes("schedule") ||
        n.includes("statement"));
}
function isUserAllowedLayoutName(name) {
    const n = name.toLowerCase().trim();
    return (n === "cover option 1" ||
        n === "cover option 2" ||
        n === "executive summary" ||
        n === "executive summary divider" ||
        n === "divider 1" ||
        n === "divider 2" ||
        n === "divider 3" ||
        n === "divider 4" ||
        n === "divider 5" ||
        n === "subdivider 1" ||
        n === "subdivider 2" ||
        n === "subdivider 3" ||
        n === "subdivider 4" ||
        n === "subdivider 5" ||
        n === "statement" ||
        n === "basic layout");
}
function isCoverLayoutName(name) {
    const n = name.toLowerCase().trim();
    return n === "cover option 1" || n === "cover option 2";
}
function isDateFriendlyLayoutName(name) {
    const n = name.toLowerCase().trim();
    return (n === "statement" ||
        n === "basic layout" ||
        n === "subdivider 1" ||
        n === "subdivider 2" ||
        n === "subdivider 3" ||
        n === "subdivider 4" ||
        n === "subdivider 5");
}
function layoutSupportsDateAndSlideNumber(layout) {
    const hasSlideNum = layout.placeholders.some((p) => p.type.toLowerCase() === "sldnum");
    const xmlLower = layout.xml.toLowerCase();
    const hasDateField = xmlLower.includes(":fld") && xmlLower.includes("datetime");
    return hasSlideNum && hasDateField;
}
//# sourceMappingURL=mapper.js.map