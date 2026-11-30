/* Render queue library for ts_ae_comp_to_render_queue.
 *
 * Run through afterfx.build_bootstrap: the request is $.global.TS_JSX_ARGS = {op, request}, and
 * the answer is stored as JSON text in $.global.TS_JSX_RESULT. See host/base.py for the formats.
 *
 * Strict ES3, and no JSON object: AfterFX.com -ro runs in the legacy ExtendScript engine, which
 * has no JSON, no Array.prototype.indexOf / forEach and no Object.keys. tests/test_jsx.py checks.
 */
(function () {
    var ARGS = $.global.TS_JSX_ARGS || {};

    /* ------------------------------------------------------------------ JSON out */

    function quote(text) {
        var out = '"';
        var s = String(text);
        for (var i = 0; i < s.length; i++) {
            var c = s.charAt(i);
            var code = s.charCodeAt(i);
            if (c === '"') { out += '\\"'; }
            else if (c === "\\") { out += "\\\\"; }
            else if (c === "\n") { out += "\\n"; }
            else if (c === "\r") { out += "\\r"; }
            else if (c === "\t") { out += "\\t"; }
            else if (code < 32 || code > 126) {
                var hex = code.toString(16);
                while (hex.length < 4) { hex = "0" + hex; }
                out += "\\u" + hex;
            } else { out += c; }
        }
        return out + '"';
    }

    function toJSON(value) {
        if (value === null || value === undefined) { return "null"; }
        var kind = typeof value;
        if (kind === "boolean") { return value ? "true" : "false"; }
        if (kind === "number") { return isFinite(value) ? String(value) : "null"; }
        if (kind === "string") { return quote(value); }
        var parts = [];
        if (value instanceof Array) {
            for (var i = 0; i < value.length; i++) { parts.push(toJSON(value[i])); }
            return "[" + parts.join(",") + "]";
        }
        for (var key in value) {
            if (value.hasOwnProperty(key)) { parts.push(quote(key) + ":" + toJSON(value[key])); }
        }
        return "{" + parts.join(",") + "}";
    }

    /* ------------------------------------------------------------------ reading */

    var STATUS_NAMES = ["QUEUED", "UNQUEUED", "NEEDS_OUTPUT", "RENDERING", "DONE",
                        "USER_STOPPED", "ERR_STOPPED", "WILL_CONTINUE"];

    function statusName(status) {
        for (var i = 0; i < STATUS_NAMES.length; i++) {
            if (status == RQItemStatus[STATUS_NAMES[i]]) { return STATUS_NAMES[i]; }
        }
        return "UNKNOWN";
    }

    function safe(read, fallback) {
        try { return read(); } catch (e) { return fallback; }
    }

    function queue() { return app.project.renderQueue; }

    function compData(comp) {
        var frameDuration = comp.frameDuration;
        var displayStartFrame = safe(function () { return comp.displayStartFrame; }, undefined);
        if (displayStartFrame === undefined || displayStartFrame === null) {
            // Before After Effects 17.1: work it out from the project start frame
            displayStartFrame = app.project.displayStartFrame + Math.round(comp.displayStartTime / frameDuration);
        }
        return {
            id: comp.id, name: comp.name, frameRate: comp.frameRate, frameDuration: frameDuration,
            duration: comp.duration, displayStartFrame: displayStartFrame,
            displayStartTime: comp.displayStartTime, workAreaStart: comp.workAreaStart,
            workAreaDuration: comp.workAreaDuration, width: comp.width, height: comp.height
        };
    }

    function moduleData(item) {
        var modules = [];
        for (var j = 1; j <= item.numOutputModules; j++) {
            var module = item.outputModule(j);
            var file = safe(function () { return module.file; }, null);
            modules.push({ index: j, name: module.name, path: file ? file.fsName : null });
        }
        return modules;
    }

    function itemData(item, index) {
        return {
            index: index,
            compId: item.comp.id,
            status: statusName(item.status),
            render: safe(function () { return item.render; }, null),
            comment: safe(function () { return item.comment; }, ""),
            timeSpanSetting: safe(function () { return item.getSetting("Time Span"); }, null),
            timeSpanStart: item.timeSpanStart,
            timeSpanDuration: item.timeSpanDuration,
            outputModules: moduleData(item),
            comp: compData(item.comp)
        };
    }

    function selectedCompIds() {
        var ids = [];
        for (var i = 1; i <= app.project.numItems; i++) {
            var item = app.project.item(i);
            if (item instanceof CompItem && item.selected) { ids.push(item.id); }
        }
        return ids;
    }

    function snapshot() {
        var project = app.project;
        var file = project.file;
        var rq = queue();
        var items = [];
        for (var i = 1; i <= rq.numItems; i++) { items.push(itemData(rq.item(i), i)); }
        var templates = [];
        if (rq.numItems > 0) {
            var names = safe(function () { return rq.item(1).outputModule(1).templates; }, []);
            for (var t = 0; t < names.length; t++) { templates.push(names[t]); }
        }
        return {
            project: {
                name: file ? file.displayName : null,
                path: file ? file.fsName : null,
                displayStartFrame: project.displayStartFrame,
                hostVersion: app.version
            },
            rendering: !!rq.rendering,
            selectedCompIds: selectedCompIds(),
            templates: templates,
            items: items
        };
    }

    function renderStatus() {
        var rq = queue();
        var items = [];
        for (var i = 1; i <= rq.numItems; i++) {
            var item = rq.item(i);
            items.push({ index: i, compId: item.comp.id, status: statusName(item.status) });
        }
        return { rendering: !!rq.rendering, items: items };
    }

    /* ------------------------------------------------------------------ locating */

    function resolve(locator) {
        if (!locator) { throw new Error("No render queue item given"); }
        var rq = queue();
        var index = locator.index;
        if (index >= 1 && index <= rq.numItems && rq.item(index).comp.id == locator.compId) {
            return { item: rq.item(index), index: index };
        }
        var found = null;
        var count = 0;
        for (var i = 1; i <= rq.numItems; i++) {
            if (rq.item(i).comp.id == locator.compId) { found = i; count++; }
        }
        if (count === 1) { return { item: rq.item(found), index: found }; }
        if (count === 0) { throw new Error("The render queue item is gone (comp id " + locator.compId + ")"); }
        throw new Error("The comp is in the render queue " + count + " times and item " + index +
                        " has moved (ambiguous)");
    }

    function compById(id) {
        var comp = app.project.itemByID(id);
        if (!comp || !(comp instanceof CompItem)) { throw new Error("No comp with id " + id); }
        return comp;
    }

    function hasName(names, name) {
        for (var i = 0; i < names.length; i++) { if (names[i] == name) { return true; } }
        return false;
    }

    function baseName(path) {
        var parts = String(path).replace(/\\/g, "/").split("/");
        return parts[parts.length - 1];
    }

    /* ------------------------------------------------------------------ operations */

    function ensureTemplate(request, cache) {
        var name = request.templateName;
        if (cache[name]) { return { created: false }; }
        var rq = queue();
        if (rq.numItems < 1) { throw new Error("The render queue is empty, so templates can't be read"); }
        if (hasName(rq.item(1).outputModule(1).templates, name)) { cache[name] = true; return { created: false }; }

        // Import the preset project (or reuse an earlier import) and save its output module
        var folderName = baseName(request.presetPath);
        var folder = null;
        for (var i = 1; i <= app.project.numItems; i++) {
            var projectItem = app.project.item(i);
            if (projectItem instanceof FolderItem && projectItem.name == folderName) { folder = projectItem; break; }
        }
        if (!folder) {
            var presetFile = new File(request.presetPath);
            if (!presetFile.exists) { throw new Error("Preset file not found: " + request.presetPath); }
            folder = app.project.importFile(new ImportOptions(presetFile));
        }
        var preset = null;
        for (var j = 1; j <= rq.numItems; j++) {
            if (rq.item(j).comp.name == "PRESET") { preset = rq.item(j); break; }
        }
        if (!preset) {
            folder.remove();
            throw new Error("The preset project has no render queue item for a comp named PRESET");
        }
        preset.outputModule(1).saveAsTemplate(name);
        folder.remove();
        cache[name] = true;
        return { created: true };
    }

    function setTimeSpan(item, request) {
        if (request.mode == "comp") {
            item.setSetting("Time Span", 0);
        } else if (request.mode == "work_area") {
            item.setSetting("Time Span", 1);
        } else if (request.mode == "custom") {
            item.timeSpanStart = request.start;
            item.timeSpanDuration = request.duration;
        } else {
            throw new Error("Unknown time span mode: " + request.mode);
        }
    }

    function outputModule(item, which) {
        var index = (which === "last" || which === undefined || which === null) ? item.numOutputModules : which;
        if (index < 1 || index > item.numOutputModules) { throw new Error("No output module " + which); }
        return item.outputModule(index);
    }

    function runOp(request, cache) {
        var kind = request.op;
        var target;
        if (kind == "add_comp") {
            queue().items.add(compById(request.compId));
            return { index: queue().numItems };
        }
        if (kind == "ensure_template") { return ensureTemplate(request, cache); }
        target = resolve(request.item);
        var item = target.item;
        if (kind == "set_render") { item.render = !!request.render; return null; }
        if (kind == "apply_template") {
            var module = outputModule(item, request.module || 1);
            if (!hasName(module.templates, request.templateName)) {
                throw new Error("Output module template not found: " + request.templateName);
            }
            module.applyTemplate(request.templateName);
            return null;
        }
        if (kind == "set_time_span") { setTimeSpan(item, request); return null; }
        if (kind == "set_output") {
            var out = outputModule(item, request.module);
            // Set twice, as the Toolkit version did: the first assignment can be adjusted by After
            // Effects (e.g. when the template changed the format a moment ago).
            out.file = new File(request.path);
            out.file = new File(request.path);
            return { path: out.file.fsName };
        }
        if (kind == "set_comment") { item.comment = String(request.comment || ""); return null; }
        if (kind == "duplicate") {
            var copy = item.duplicate();
            if (request.queue && copy.status == RQItemStatus.UNQUEUED) { copy.render = true; }
            return { index: queue().numItems };
        }
        if (kind == "remove") { item.remove(); return null; }
        throw new Error("Unknown operation: " + kind);
    }

    function execute(request) {
        var ops = request.ops || [];
        var results = [];
        var cache = {};
        app.beginUndoGroup(request.label || "Render Queue");
        app.beginSuppressDialogs();
        try {
            for (var i = 0; i < ops.length; i++) {
                var result = { id: ops[i].id, status: "ok", message: "", value: null };
                try {
                    result.value = runOp(ops[i], cache);
                } catch (e) {
                    result.status = "failed";
                    result.message = e.toString();
                }
                results.push(result);
            }
        } finally {
            app.endSuppressDialogs(false);
            app.endUndoGroup();
        }
        return { results: results };
    }

    function save() {
        if (!app.project.file) { throw new Error("The project has never been saved"); }
        app.project.save();
        return { path: app.project.file.fsName };
    }

    function startRender(request) {
        var rq = queue();
        if (rq.rendering) { throw new Error("After Effects is already rendering"); }
        if (request.showWindow) { rq.showWindow(true); }
        rq.renderAsync();
        return null;
    }

    function openComp(request) {
        compById(request.compId).openInViewer();
        return null;
    }

    var HANDLERS = {
        ping: function () { return { hostVersion: app.version }; },
        snapshot: snapshot,
        render_status: renderStatus,
        execute: execute,
        save: save,
        start_render: startRender,
        open_comp: openComp
    };

    var handler = HANDLERS[ARGS.op];
    if (!handler) { throw new Error("Unknown request: " + ARGS.op); }
    $.global.TS_JSX_RESULT = toJSON(handler(ARGS.request || {}));
})();
