// HighlightOversetText.jsx
// Finds all text frames with overset text and highlights them.
// Automatically removes the highlight from any frame that is
// no longer overset — safe to run repeatedly as you fix issues.

// ── Configuration ────────────────────────────────────────
var HIGHLIGHT_COLOR = [100, 0, 0, 0];  // CMYK: Cyan 100%
var STROKE_WEIGHT   = 2;               // pt
var COLOR_NAME      = "_OversetHighlight";

// ── Main ─────────────────────────────────────────────────
main();

function main() {
    if (app.documents.length === 0) {
        alert("No document open.");
        return;
    }

    var doc    = app.activeDocument;
    var color  = getOrCreateColor(doc);
    var frames = doc.allPageItems;

    var flagged = [];
    var cleared = [];

    for (var i = 0; i < frames.length; i++) {
        var item = frames[i];
        if (item.constructor.name !== "TextFrame") continue;
        if (!item.isValid) continue;

        if (item.overflows) {
            // Frame is overset — highlight it
            highlightFrame(item, color);
            flagged.push(item);
        } else {
            // Frame is not overset — remove highlight if it has one
            if (hasOversetHighlight(item, doc)) {
                clearHighlight(item, doc);
                cleared.push(item);
            }
        }
    }

    // Clean up swatch if no overset frames remain
    if (flagged.length === 0) {
        removeSwatchIfUnused(doc);
    }

    showReport(flagged, cleared, doc);
}

// ── Apply highlight stroke ────────────────────────────────
function highlightFrame(frame, color) {
    frame.strokeColor     = color;
    frame.strokeWeight    = STROKE_WEIGHT;
    frame.strokeAlignment = StrokeAlignment.INSIDE_ALIGNMENT;
}

// ── Check if a frame currently has our highlight swatch ──
function hasOversetHighlight(frame, doc) {
    try {
        var swatch = doc.colors.itemByName(COLOR_NAME);
        if (!swatch.isValid) return false;
        return frame.strokeColor.isValid &&
               frame.strokeColor.name === COLOR_NAME;
    } catch(e) { return false; }
}

// ── Remove highlight — restore to no stroke ───────────────
function clearHighlight(frame, doc) {
    try {
        frame.strokeColor  = doc.swatches.itemByName("None");
        frame.strokeWeight = 0;
    } catch(e) {}
}

// ── Remove swatch from panel if nothing uses it anymore ──
function removeSwatchIfUnused(doc) {
    try {
        var swatch = doc.colors.itemByName(COLOR_NAME);
        if (swatch.isValid) {
            swatch.remove(doc.swatches.itemByName("None"));
        }
    } catch(e) {}
}

// ── Get or create the highlight swatch ───────────────────
function getOrCreateColor(doc) {
    try {
        var existing = doc.colors.itemByName(COLOR_NAME);
        if (existing.isValid) return existing;
    } catch(e) {}

    var swatch        = doc.colors.add();
    swatch.name       = COLOR_NAME;
    swatch.model      = ColorModel.PROCESS;
    swatch.space      = ColorSpace.CMYK;
    swatch.colorValue = HIGHLIGHT_COLOR;
    return swatch;
}

// ── Results dialog ────────────────────────────────────────
function showReport(flagged, cleared, doc) {
    var lines = [];

    if (flagged.length === 0 && cleared.length === 0) {
        alert("✓ No overset text found. Document is clean.");
        return;
    }

    if (flagged.length === 0 && cleared.length > 0) {
        alert("✓ All overset text has been fixed!\n" +
              cleared.length + " highlight(s) removed.\n" +
              "Swatch \"" + COLOR_NAME + "\" removed from Swatches panel.");
        return;
    }

    lines.push("OVERSET TEXT REPORT");
    lines.push("");

    if (flagged.length > 0) {
        lines.push("Still overset: " + flagged.length);
        lines.push("Page  |  Story excerpt");
        lines.push("──────┼──────────────────────────────────");
        for (var i = 0; i < flagged.length; i++) {
            var f       = flagged[i];
            var pg      = getPageNum(f);
            var label   = f.label || "(unlabelled)";
            var excerpt = storyExcerpt(f);
            lines.push(pg + "  |  " + label + "  — " + excerpt);
        }
        lines.push("");
    }

    if (cleared.length > 0) {
        lines.push("Fixed and cleared: " + cleared.length);
        for (var j = 0; j < cleared.length; j++) {
            lines.push("   " + getPageNum(cleared[j]) +
                       "  " + storyExcerpt(cleared[j]));
        }
        lines.push("");
    }

    lines.push("Cyan stroke = still overset.");
    lines.push("Run again after each round of fixes.");

    alert(lines.join("\n"));
}

// ── Helpers ───────────────────────────────────────────────
function getPageNum(frame) {
    try { return "p." + frame.parentPage.name; }
    catch(e) { return "(pasteboard)"; }
}

function storyExcerpt(frame) {
    try {
        var txt = frame.parentStory.contents;
        return txt.length > 50
            ? txt.substring(0, 50).replace(/\r|\n/g, " ") + "…"
            : txt.replace(/\r|\n/g, " ");
    } catch(e) { return ""; }
}
