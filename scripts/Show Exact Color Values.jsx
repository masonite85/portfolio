// Show Exact Color Values.jsx
// InDesign ExtendScript: reports the exact stored values of colors,
// including decimals the Color Picker / Color panel round off.
//
// - With objects or text selected: reports their fill and stroke colors.
// - With nothing selected: reports every named color in the document.
// Colors whose values aren't whole numbers are flagged with  <-- FRACTIONAL
// Results appear in a window you can select and copy from.

#target indesign

(function () {
    if (app.documents.length === 0) {
        alert("Open a document first.");
        return;
    }

    var doc = app.activeDocument;
    var lines = [];
    var fracCount = 0;
    var checked = 0;

    function typeOf(obj) {
        try { return obj.reflect.name; } catch (e) { return ""; }
    }

    function fmt(v) {
        // Show up to 4 decimals, trimmed; hides float noise like 12.50000001
        return String(Math.round(v * 10000) / 10000);
    }

    function hasFraction(arr) {
        for (var i = 0; i < arr.length; i++) {
            if (Math.abs(arr[i] - Math.round(arr[i])) > 0.00001) return true;
        }
        return false;
    }

    function formatValues(space, v) {
        if (space === ColorSpace.CMYK) {
            return "CMYK  C " + fmt(v[0]) + "  M " + fmt(v[1]) +
                   "  Y " + fmt(v[2]) + "  K " + fmt(v[3]);
        }
        if (space === ColorSpace.RGB) {
            return "RGB   R " + fmt(v[0]) + "  G " + fmt(v[1]) + "  B " + fmt(v[2]);
        }
        if (space === ColorSpace.LAB) {
            return "Lab   L " + fmt(v[0]) + "  a " + fmt(v[1]) + "  b " + fmt(v[2]);
        }
        return "values: " + v.join(", ");
    }

    function describe(c, label) {
        var t = typeOf(c);
        try {
            if (t === "Color") {
                if (c.space === ColorSpace.MIXEDINK) {
                    lines.push(label + c.name + "  (mixed ink - skipped)");
                    return;
                }
                var v = c.colorValue;
                var frac = hasFraction(v);
                var model = (c.model === ColorModel.SPOT) ? "Spot" :
                            (c.model === ColorModel.REGISTRATION) ? "Registration" : "Process";
                var name = c.name ? c.name : "[unnamed]";
                checked++;
                if (frac) fracCount++;
                lines.push(label + name + "  [" + model + "]");
                lines.push("      " + formatValues(c.space, v) + (frac ? "    <-- FRACTIONAL" : ""));
            } else if (t === "Tint") {
                describe(c.baseColor, label + "Tint " + fmt(c.tintValue) + "% of ");
            } else if (t === "Gradient") {
                lines.push(label + "Gradient: " + c.name);
                for (var s = 0; s < c.gradientStops.length; s++) {
                    describe(c.gradientStops[s].stopColor, "      stop " + (s + 1) + ": ");
                }
            } else if (t === "MixedInk") {
                lines.push(label + c.name + "  (mixed ink - skipped)");
            } else if (t === "Swatch") {
                // [None], [Paper] as base Swatch etc.
                lines.push(label + c.name);
            } else {
                lines.push(label + (c && c.name ? c.name : "(unknown)"));
            }
        } catch (e) {
            lines.push(label + "(could not read: " + e.message + ")");
        }
    }

    var sel = app.selection;

    if (sel.length > 0) {
        lines.push("SELECTION (" + sel.length + " item" + (sel.length > 1 ? "s" : "") + ")");
        lines.push("");
        for (var i = 0; i < sel.length; i++) {
            var item = sel[i];
            var itemName = typeOf(item) + " " + (i + 1);
            lines.push(itemName + ":");
            try { if (item.hasOwnProperty("fillColor"))   describe(item.fillColor,   "  Fill:   "); } catch (e1) {}
            try { if (item.hasOwnProperty("strokeColor")) describe(item.strokeColor, "  Stroke: "); } catch (e2) {}
            lines.push("");
        }
    } else {
        // Current default fill/stroke = what's loaded in the Color panel,
        // e.g. a color sampled with the Eyedropper while nothing was selected
        lines.push("CURRENT DEFAULT FILL / STROKE (Color panel)");
        try { describe(doc.pageItemDefaults.fillColor,   "  Fill:   "); } catch (d1) {}
        try { describe(doc.pageItemDefaults.strokeColor, "  Stroke: "); } catch (d2) {}
        lines.push("");
        lines.push("ALL NAMED COLORS IN: " + doc.name);
        lines.push("");
        var cols = doc.colors;
        for (var j = 0; j < cols.length; j++) {
            var col = cols[j];
            if (!col.name) continue; // skip unnamed colors
            describe(col, "");
        }
        lines.push("");
    }

    lines.push("----------------------------------------");
    lines.push(checked + " color(s) checked, " + fracCount + " with fractional values.");

    // Results window (text is selectable / copyable)
    var w = new Window("dialog", "Exact Color Values");
    w.orientation = "column";
    w.alignChildren = ["fill", "fill"];
    var et = w.add("edittext", undefined, lines.join("\r"), {
        multiline: true, readonly: true, scrolling: true
    });
    et.preferredSize = [640, 420];
    var btns = w.add("group");
    btns.alignment = "right";
    btns.add("button", undefined, "Close", { name: "ok" });
    w.show();
})();
