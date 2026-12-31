// Guides Preview: a clean, preview-like view that keeps guides visible.
// Run once to turn it on, run again to go back to how you had it.
(function () {
    if (app.documents.length === 0) { alert("Open a document first."); return; }

    var doc = app.activeDocument;
    var win = app.activeWindow;
    if (!win.hasOwnProperty("screenMode")) { alert("Switch to a layout window first."); return; }

    // Guide colors are either a named UIColors value or an [r, g, b] list
    function textToColor(t) {
        if (t.indexOf(",") < 0) return UIColors[t];
        var p = t.split(",");
        return [Number(p[0]), Number(p[1]), Number(p[2])];
    }

    var key = "GuidesPreview_" + doc.name;
    var saved = app.extractLabel(key);

    var isOn = saved !== "" &&
        win.screenMode === ScreenModeOptions.PREVIEW_OFF &&
        doc.viewPreferences.showFrameEdges === false &&
        doc.guidePreferences.guidesShown === true;

    if (isOn) {
        var s = saved.split("|");
        doc.viewPreferences.showFrameEdges   = s[1] === "true";
        doc.guidePreferences.guidesShown     = s[2] === "true";
        doc.textPreferences.showInvisibles   = s[3] === "true";
        doc.gridPreferences.documentGridShown = s[4] === "true";
        doc.gridPreferences.baselineGridShown = s[5] === "true";
        if (s.length > 7) {   // undoes white margins left by the earlier version
            doc.documentPreferences.marginGuideColor = textToColor(s[6]);
            doc.documentPreferences.columnGuideColor = textToColor(s[7]);
        }
        win.screenMode = ScreenModeOptions[s[0]];
        app.insertLabel(key, "");
        return;
    }

    // Remember your current view before changing it
    if (saved === "") {
        app.insertLabel(key, [
            String(win.screenMode),
            doc.viewPreferences.showFrameEdges,
            doc.guidePreferences.guidesShown,
            doc.textPreferences.showInvisibles,
            doc.gridPreferences.documentGridShown,
            doc.gridPreferences.baselineGridShown
        ].join("|"));
    }

    win.screenMode = ScreenModeOptions.PREVIEW_OFF;   // guides only draw in Normal mode
    doc.viewPreferences.showFrameEdges = false;
    doc.guidePreferences.guidesShown = true;
    doc.textPreferences.showInvisibles = false;
    doc.gridPreferences.documentGridShown = false;
    doc.gridPreferences.baselineGridShown = false;
})();
