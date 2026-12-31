/**
 * CenterGuidesAndArtwork.jsx
 * InDesign 2026 Script
 *
 * - Reads the current document page size
 * - Places a horizontal guide at the vertical center (Y midpoint)
 * - Places a vertical guide at the horizontal center (X midpoint)
 * - Centers all placed artwork frames to the document center.
 *   The FRAME moves. The GRAPHIC inside moves by the exact same delta.
 *   The artwork's position/crop/scale inside the frame is completely unchanged.
 *
 * Target: Adobe InDesign 2026 (v21+)
 */

(function () {

    // ─── Sanity Check ────────────────────────────────────────────────────────────
    if (app.documents.length === 0) {
        alert("No document is open.\nPlease open a document and try again.");
        exit();
    }

    var doc  = app.activeDocument;
    var page = doc.pages[0];

    var rulerUnits = getRulerUnits(doc);

    // ─── Undo Group ──────────────────────────────────────────────────────────────
    app.doScript(mainRoutine, ScriptLanguage.JAVASCRIPT, undefined,
                 UndoModes.ENTIRE_SCRIPT, "Center Guides & Artwork");

    function mainRoutine() {

        // ── 1. Page Dimensions ───────────────────────────────────────────────────
        var pageWidth  = page.bounds[3] - page.bounds[1];
        var pageHeight = page.bounds[2] - page.bounds[0];
        var pageLeft   = page.bounds[1];
        var pageTop    = page.bounds[0];
        var centerX    = pageLeft + (pageWidth  / 2);
        var centerY    = pageTop  + (pageHeight / 2);

        // ── 2. Remove existing center guides ─────────────────────────────────────
        removeExistingCenterGuides(page, centerX, centerY);

        // ── 3. Add center guides ─────────────────────────────────────────────────
        addCenterGuides(page, centerX, centerY);

        // ── 4. Center placed artwork ─────────────────────────────────────────────
        var artworkCount = centerPlacedArtwork(page, centerX, centerY);

        // ── 5. Report ────────────────────────────────────────────────────────────
        var msg  = "Center guides added.\n";
            msg += "Document: " + fmtVal(pageWidth) + " x " + fmtVal(pageHeight) + "\n";
            msg += "Center X: " + fmtVal(centerX - pageLeft) + " from left\n";
            msg += "Center Y: " + fmtVal(centerY - pageTop)  + " from top\n\n";
        msg += (artworkCount > 0)
            ? artworkCount + " placed item(s) centered to the document."
            : "No placed artwork found on page 1.\n(Run DebugPageItems.jsx to inspect item types.)";
        alert(msg);
    }

    // ─── centerPlacedArtwork ─────────────────────────────────────────────────────
    function centerPlacedArtwork(page, centerX, centerY) {
        var count = 0;
        var items = getAllPageItems(page);

        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            if (!isPlacedArtwork(item)) { continue; }

            try {
                // ── Current frame bounds ─────────────────────────────────────────
                var fb      = item.geometricBounds; // [top, left, bottom, right]
                var fWidth  = fb[3] - fb[1];
                var fHeight = fb[2] - fb[0];

                // ── How far do we need to move the frame? ────────────────────────
                var newFrameLeft = centerX - (fWidth  / 2);
                var newFrameTop  = centerY - (fHeight / 2);
                var deltaX = newFrameLeft - fb[1];  // horizontal shift in points
                var deltaY = newFrameTop  - fb[0];  // vertical shift in points

                // ── Move the FRAME ────────────────────────────────────────────────
                item.geometricBounds = [
                    newFrameTop,
                    newFrameLeft,
                    newFrameTop  + fHeight,
                    newFrameLeft + fWidth
                ];

                // ── Move the GRAPHIC by the same delta ───────────────────────────
                // This keeps the artwork's position, crop and scale inside the
                // frame completely intact — only its absolute page position changes.
                moveGraphicContent(item, deltaX, deltaY);

                count++;
            } catch (e) {}
        }
        return count;
    }

    // ─── moveGraphicContent ───────────────────────────────────────────────────────
    // Shifts the placed graphic's geometricBounds by deltaX/deltaY.
    // The graphic's own bounds are in the same coordinate space as the frame,
    // so adding the same delta keeps its visual relationship to the frame identical.
    function moveGraphicContent(frame, deltaX, deltaY) {

        // Collect any graphic objects inside the frame
        var graphics = [];
        try { for (var i = 0; i < frame.graphics.length; i++) { graphics.push(frame.graphics[i]); } } catch(e) {}
        // Fallback collections in case graphics[] is empty
        if (graphics.length === 0) {
            try { for (var i = 0; i < frame.images.length; i++) { graphics.push(frame.images[i]); } } catch(e) {}
            try { for (var i = 0; i < frame.pdfs.length;   i++) { graphics.push(frame.pdfs[i]);   } } catch(e) {}
            try { for (var i = 0; i < frame.epss.length;   i++) { graphics.push(frame.epss[i]);   } } catch(e) {}
        }

        for (var g = 0; g < graphics.length; g++) {
            try {
                var gb = graphics[g].geometricBounds; // [top, left, bottom, right]
                graphics[g].geometricBounds = [
                    gb[0] + deltaY,
                    gb[1] + deltaX,
                    gb[2] + deltaY,
                    gb[3] + deltaX
                ];
            } catch (e) {}
        }
    }

    // ─── isPlacedArtwork ─────────────────────────────────────────────────────────
    function isPlacedArtwork(item) {
        var tn = "";
        try { tn = item.typename; } catch (e) {}

        var validTypes = ["Rectangle", "Oval", "Polygon", "GraphicLine", "SplineItem", "PageItem"];
        var typeMatch  = false;
        for (var t = 0; t < validTypes.length; t++) {
            if (tn === validTypes[t]) { typeMatch = true; break; }
        }
        if (!typeMatch) {
            var cn = "";
            try { cn = item.constructor.name; } catch (e) {}
            for (var t = 0; t < validTypes.length; t++) {
                if (cn === validTypes[t]) { typeMatch = true; break; }
            }
        }
        if (!typeMatch) { return false; }

        try { if (item.contentType === ContentType.GRAPHIC_TYPE) { return true; } } catch (e) {}
        try { if (item.graphics.length > 0) { return true; } } catch (e) {}
        try { if (item.pdfs.length     > 0) { return true; } } catch (e) {}
        try { if (item.images.length   > 0) { return true; } } catch (e) {}
        try { if (item.epss.length     > 0) { return true; } } catch (e) {}
        try { if (item.links.length    > 0) { return true; } } catch (e) {}

        return false;
    }

    // ─── getAllPageItems ──────────────────────────────────────────────────────────
    function getAllPageItems(page) {
        var result = [];
        function harvest(container) {
            var col;
            try { col = container.pageItems; } catch (e) { return; }
            for (var i = 0; i < col.length; i++) {
                var item = col[i];
                result.push(item);
                try {
                    if (item.constructor.name === "Group" || item.typename === "Group") {
                        harvest(item);
                    }
                } catch (e) {}
            }
        }
        harvest(page);
        return result;
    }

    // ─── removeExistingCenterGuides ──────────────────────────────────────────────
    function removeExistingCenterGuides(page, cx, cy) {
        for (var i = page.guides.length - 1; i >= 0; i--) {
            try {
                var g = page.guides[i];
                if (g.orientation === HorizontalOrVertical.VERTICAL   && Math.abs(g.location - cx) < 0.001) { g.remove(); }
                if (g.orientation === HorizontalOrVertical.HORIZONTAL && Math.abs(g.location - cy) < 0.001) { g.remove(); }
            } catch (e) {}
        }
    }

    // ─── addCenterGuides ─────────────────────────────────────────────────────────
    function addCenterGuides(page, cx, cy) {
        var vGuide         = page.guides.add();
        vGuide.orientation = HorizontalOrVertical.VERTICAL;
        vGuide.location    = cx;
        vGuide.fitToPage   = true;
        try { vGuide.guideColor = UIColors.CYAN; } catch (e) {}

        var hGuide         = page.guides.add();
        hGuide.orientation = HorizontalOrVertical.HORIZONTAL;
        hGuide.location    = cy;
        hGuide.fitToPage   = true;
        try { hGuide.guideColor = UIColors.CYAN; } catch (e) {}
    }

    // ─── getRulerUnits ────────────────────────────────────────────────────────────
    function getRulerUnits(doc) {
        try { var u = doc.viewPreferences.horizontalMeasurementUnits; if (u != null) return u; } catch(e) {}
        try { var u = doc.horizontalMeasurementUnits;                 if (u != null) return u; } catch(e) {}
        try { var u = doc.viewPreferences.rulerUnits;                 if (u != null) return u; } catch(e) {}
        return null;
    }

    // ─── fmtVal ───────────────────────────────────────────────────────────────────
    function fmtVal(pts) {
        try {
            if (rulerUnits === MeasurementUnits.INCHES ||
                rulerUnits === MeasurementUnits.INCHES_DECIMAL)  { return (pts / 72).toFixed(4) + '"'; }
            if (rulerUnits === MeasurementUnits.MILLIMETERS)     { return (pts / 2.834645669).toFixed(2) + " mm"; }
            if (rulerUnits === MeasurementUnits.CENTIMETERS)     { return (pts / 28.34645669).toFixed(3) + " cm"; }
            if (rulerUnits === MeasurementUnits.PICAS)           { return (pts / 12).toFixed(2) + " pc"; }
            if (rulerUnits === MeasurementUnits.PIXELS)          { return Math.round(pts) + " px"; }
        } catch (e) {}
        return pts.toFixed(2) + " pt";
    }

})();
