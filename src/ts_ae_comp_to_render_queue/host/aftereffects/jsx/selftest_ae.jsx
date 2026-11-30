/* Self-test for ts_ae_comp_to_render_queue: checks the After Effects behaviour the render queue
 * library and the in-memory host assume (see host/memory.py), on a temporary comp of its own.
 *
 * Request ($.global.TS_JSX_ARGS.request): {"outputFolder": folder for a test output path,
 * "presetPath": optional preset .aep to test importing}. Everything it adds is removed again, and
 * it runs in one undo group. Nothing is rendered, and other render queue items aren't touched.
 *
 * Answer: {"checks": [{"name", "expected", "actual", "ok"}]}. Strict ES3, like the library.
 */
(function () {
    var ARGS = ($.global.TS_JSX_ARGS || {}).request || {};
    var checks = [];

    function quote(text) {
        var out = '"';
        var s = String(text);
        for (var i = 0; i < s.length; i++) {
            var c = s.charAt(i);
            var code = s.charCodeAt(i);
            if (c === '"') { out += '\\"'; }
            else if (c === "\\") { out += "\\\\"; }
            else if (code < 32 || code > 126) {
                var hex = code.toString(16);
                while (hex.length < 4) { hex = "0" + hex; }
                out += "\\u" + hex;
            } else { out += c; }
        }
        return out + '"';
    }

    function value(v) {
        if (v === null || v === undefined) { return "null"; }
        if (typeof v === "number") { return isFinite(v) ? String(Math.round(v * 10000) / 10000) : "null"; }
        if (typeof v === "boolean") { return v ? "true" : "false"; }
        return quote(v);
    }

    function check(name, expected, read) {
        var actual;
        try { actual = read(); } catch (e) { actual = "error: " + e.toString(); }
        var ok = (typeof expected === "number" && typeof actual === "number")
            ? Math.abs(expected - actual) < 0.0005 : expected === actual;
        checks.push("{" + quote("name") + ":" + quote(name) + "," + quote("expected") + ":" + value(expected) +
                    "," + quote("actual") + ":" + value(actual) + "," + quote("ok") + ":" + (ok ? "true" : "false") + "}");
    }

    function statusName(status) {
        var names = ["QUEUED", "UNQUEUED", "NEEDS_OUTPUT", "RENDERING", "DONE",
                     "USER_STOPPED", "ERR_STOPPED", "WILL_CONTINUE"];
        for (var i = 0; i < names.length; i++) { if (status == RQItemStatus[names[i]]) { return names[i]; } }
        return "UNKNOWN";
    }

    var rq = app.project.renderQueue;
    var queueBefore = rq.numItems;
    var comp = null;
    var added = [];
    app.beginUndoGroup("Render Queue self-test");
    app.beginSuppressDialogs();
    try {
        comp = app.project.items.addComp("TS_RQ_SELFTEST", 64, 64, 1, 4, 25);
        comp.workAreaStart = 1;
        comp.workAreaDuration = 2;

        var item = rq.items.add(comp);
        added.push(item);
        check("added item status", "NEEDS_OUTPUT", function () { return statusName(item.status); });
        check("added item output modules", 1, function () { return item.numOutputModules; });

        item.setSetting("Time Span", 0);
        check("Time Span 0 start", 0, function () { return item.timeSpanStart; });
        check("Time Span 0 duration (comp)", 4, function () { return item.timeSpanDuration; });
        item.setSetting("Time Span", 1);
        check("Time Span 1 start (work area)", 1, function () { return item.timeSpanStart; });
        check("Time Span 1 duration (work area)", 2, function () { return item.timeSpanDuration; });
        item.timeSpanStart = 0.4;
        item.timeSpanDuration = 1.2;
        check("custom time span makes Time Span 2", 2, function () { return item.getSetting("Time Span"); });
        check("custom start", 0.4, function () { return item.timeSpanStart; });

        if (ARGS.outputFolder) {
            var target = ARGS.outputFolder.replace(/\\/g, "/") + "/ts_rq_selftest.[####].png";
            item.outputModule(1).file = new File(target);
            check("status after setting an output", "QUEUED", function () { return statusName(item.status); });
            item.render = false;
            check("render = false", "UNQUEUED", function () { return statusName(item.status); });
            item.render = true;
            check("render = true", "QUEUED", function () { return statusName(item.status); });
            var copy = item.duplicate();
            added.push(copy);
            check("duplicate goes to the end of the queue", queueBefore + 2, function () { return rq.numItems; });
            check("duplicate of a queued item", "QUEUED", function () { return statusName(copy.status); });
        }

        check("project file displayName is decoded", true, function () {
            var f = app.project.file;
            return f ? !/%20/.test(f.displayName) : true;
        });

        if (ARGS.presetPath) {
            var countBefore = rq.numItems;
            var folder = app.project.importFile(new ImportOptions(new File(ARGS.presetPath)));
            var preset = null;
            for (var i = countBefore + 1; i <= rq.numItems; i++) {
                if (rq.item(i).comp.name == "PRESET") { preset = rq.item(i); }
            }
            check("preset import adds a PRESET queue item", true, function () { return preset !== null; });
            folder.remove();
            check("removing the preset folder removes its queue item", countBefore, function () { return rq.numItems; });
        }
    } catch (e) {
        check("self-test ran to the end", "yes", function () { return e.toString(); });
    } finally {
        for (var a = added.length - 1; a >= 0; a--) {
            try { added[a].remove(); } catch (ignore) { }
        }
        if (comp) { try { comp.remove(); } catch (ignore2) { } }
        app.endSuppressDialogs(false);
        app.endUndoGroup();
    }
    check("render queue left as it was", queueBefore, function () { return rq.numItems; });

    $.global.TS_JSX_RESULT = '{"checks":[' + checks.join(",") + "]}";
})();
