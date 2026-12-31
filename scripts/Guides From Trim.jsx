#target indesign
/*
  Guides From Trim.jsx
  Places guides a set distance in from the trim (page edge) on Top, Bottom, Right and Left.

  - Leave a box blank to skip that side.
  - Values are inches by default. You can also type a unit: 6mm, 0.25in, 18pt, 1p6
    (plain number = inches).
  - Negative values go outside trim (into the bleed).
  - "Sync all to Top" copies the Top value into every box and keeps them matched.
  - Guides are page-length only (not across the pasteboard) and the whole run is ONE undo.
  - Trim = the page edge. Bleed sits outside it, so this works for any page size.
*/
(function () {
    if (app.documents.length === 0) {
        alert("Open a document first.");
        return;
    }
    var doc = app.activeDocument;

    // ---------- Dialog ----------
    var dlg = new Window("dialog", "Guides from Trim");
    dlg.orientation = "column";
    dlg.alignChildren = "fill";

    var pnl = dlg.add("panel", undefined, "Distance in from trim");
    pnl.orientation = "column";
    pnl.alignChildren = "left";
    pnl.margins = [15, 20, 15, 12];

    function addRow(label) {
        var g = pnl.add("group");
        g.orientation = "row";
        var st = g.add("statictext", undefined, label);
        st.preferredSize.width = 50;
        var et = g.add("edittext", undefined, "");
        et.characters = 9;
        g.add("statictext", undefined, "in");
        return et;
    }

    var fTop = addRow("Top");
    var fBottom = addRow("Bottom");
    var fRight = addRow("Right");
    var fLeft = addRow("Left");
    var others = [fBottom, fRight, fLeft];

    var chkSync = pnl.add("checkbox", undefined, "Sync all to Top");
    chkSync.helpTip = "Applies the Top amount to Bottom, Right and Left.";

    function syncNow() {
        if (!chkSync.value) return;
        for (var i = 0; i < others.length; i++) others[i].text = fTop.text;
    }
    chkSync.onClick = function () {
        for (var i = 0; i < others.length; i++) others[i].enabled = !chkSync.value;
        syncNow();
    };
    fTop.onChanging = syncNow;

    var pnlScope = dlg.add("panel", undefined, "Apply to");
    pnlScope.orientation = "row";
    pnlScope.alignChildren = "left";
    pnlScope.margins = [15, 20, 15, 12];
    var rbCurrent = pnlScope.add("radiobutton", undefined, "Current page");
    var rbAll = pnlScope.add("radiobutton", undefined, "All pages");
    rbCurrent.value = true;

    dlg.add("statictext", undefined, "Blank = skip that side.  Units: in (default), mm, cm, pt, p");

    var btns = dlg.add("group");
    btns.alignment = "right";
    btns.add("button", undefined, "Cancel", { name: "cancel" });
    btns.add("button", undefined, "Place Guides", { name: "ok" });

    fTop.active = true;
    if (dlg.show() !== 1) return;

    // ---------- Parse ----------
    // Returns null (blank), NaN (bad), or points
    function toPoints(s) {
        s = String(s).replace(/^\s+|\s+$/g, "");
        if (s === "") return null;
        var pica = s.match(/^(-?\d+)p(\d*\.?\d*)$/i); // 1p6
        if (pica) {
            var sign = pica[1].charAt(0) === "-" ? -1 : 1;
            return sign * (Math.abs(parseInt(pica[1], 10)) * 12 + (pica[2] ? parseFloat(pica[2]) : 0));
        }
        var m = s.match(/^(-?(?:\d+\.?\d*|\.\d+))\s*(in|"|mm|cm|pt|p)?$/i);
        if (!m) return NaN;
        var n = parseFloat(m[1]);
        var u = (m[2] || "in").toLowerCase();
        if (u === "in" || u === '"') return n * 72;
        if (u === "mm") return n * 72 / 25.4;
        if (u === "cm") return n * 72 / 2.54;
        if (u === "pt") return n;
        if (u === "p") return n * 12;
        return NaN;
    }

    var vTop = toPoints(fTop.text);
    var vBottom = toPoints(fBottom.text);
    var vRight = toPoints(fRight.text);
    var vLeft = toPoints(fLeft.text);

    var vals = [vTop, vBottom, vRight, vLeft];
    var names = ["Top", "Bottom", "Right", "Left"];
    var any = false;
    for (var i = 0; i < vals.length; i++) {
        if (vals[i] !== null && isNaN(vals[i])) {
            alert("Couldn't read the " + names[i] + " value. Use a number like .5 or 6mm.");
            return;
        }
        if (vals[i] !== null) any = true;
    }
    if (!any) {
        alert("Enter at least one distance.");
        return;
    }

    // ---------- Pages ----------
    var pages = [];
    if (rbAll.value) {
        for (var p = 0; p < doc.pages.length; p++) pages.push(doc.pages[p]);
    } else {
        var pg = null;
        try { pg = app.activeWindow.activePage; } catch (e) {}
        if (!pg) pg = doc.pages[0];
        pages.push(pg);
    }

    // ---------- Place guides ----------
    function run() {
        var vp = doc.viewPreferences;
        var oldH = vp.horizontalMeasurementUnits;
        var oldV = vp.verticalMeasurementUnits;
        var oldOrigin = vp.rulerOrigin;
        try {
            vp.horizontalMeasurementUnits = MeasurementUnits.POINTS;
            vp.verticalMeasurementUnits = MeasurementUnits.POINTS;
            vp.rulerOrigin = RulerOrigin.PAGE_ORIGIN; // guide positions measured from each page's own edge

            for (var k = 0; k < pages.length; k++) {
                var page = pages[k];
                var b = page.bounds; // [top, left, bottom, right]
                var w = b[3] - b[1];
                var h = b[2] - b[0];

                if (vTop !== null) {
                    page.guides.add(undefined, { orientation: HorizontalOrVertical.HORIZONTAL, location: vTop, fitToPage: true });
                }
                if (vBottom !== null) {
                    page.guides.add(undefined, { orientation: HorizontalOrVertical.HORIZONTAL, location: h - vBottom, fitToPage: true });
                }
                if (vLeft !== null) {
                    page.guides.add(undefined, { orientation: HorizontalOrVertical.VERTICAL, location: vLeft, fitToPage: true });
                }
                if (vRight !== null) {
                    page.guides.add(undefined, { orientation: HorizontalOrVertical.VERTICAL, location: w - vRight, fitToPage: true });
                }
            }
        } finally {
            vp.horizontalMeasurementUnits = oldH;
            vp.verticalMeasurementUnits = oldV;
            vp.rulerOrigin = oldOrigin;
        }
    }

    try {
        app.doScript(run, ScriptLanguage.JAVASCRIPT, [], UndoModes.ENTIRE_SCRIPT, "Guides from Trim");
    } catch (err) {
        alert("Couldn't place guides:\n" + err);
    }
})();
