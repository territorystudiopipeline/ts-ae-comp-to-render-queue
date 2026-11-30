/* Stand-in After Effects object model for running render_queue_ae.jsx under Duktape (dukpy).
 *
 * The state is the in-memory host's format (host/memory.py), passed in as dukpy.state and
 * returned by the epilogue, so the same demo projects drive both hosts. The rules modelled are
 * the same as the in-memory host's; tests/test_host_contract.py runs both through one set of tests.
 * ES5 (Duktape). The library itself must stay ES3; this file doesn't.
 */
var S = dukpy.state;
var __FILES = {};
var __SOURCES = dukpy.sources || {};
S.log = S.log || [];

var RQItemStatus = { QUEUED: 2801, UNQUEUED: 2802, NEEDS_OUTPUT: 2803, RENDERING: 2804,
                     DONE: 2805, USER_STOPPED: 2806, ERR_STOPPED: 2807, WILL_CONTINUE: 2808 };
var STATUS_BY_NAME = RQItemStatus;
var RENDERED = { DONE: 1, USER_STOPPED: 1, ERR_STOPPED: 1, WILL_CONTINUE: 1 };

function __getter(proto, name, get, set) {
    Object.defineProperty(proto, name, { get: get, set: set, configurable: true });
}
function __basename(path) { var p = String(path).replace(/\\/g, "/").split("/"); return p[p.length - 1]; }

/* ---------- $ and files ---------- */
var $ = {
    global: {},
    evalFile: function (file) {
        var source = __SOURCES[file.path];
        if (source === undefined) { throw new Error("evalFile: no such file " + file.path); }
        return (0, eval)(source);
    }
};

function File(path) { this.path = String(path); this.encoding = ""; }
__getter(File.prototype, "fsName", function () { return this.path; });
__getter(File.prototype, "displayName", function () { return __basename(this.path); });
__getter(File.prototype, "exists", function () {
    return !!(S.presets && S.presets[this.path]) || __SOURCES[this.path] !== undefined;
});
File.prototype.open = function () { __FILES[this.path] = ""; return true; };
File.prototype.write = function (t) { __FILES[this.path] += t; };
File.prototype.close = function () { };

function ImportOptions(file) { this.file = file; }

/* ---------- project items ---------- */
function __item(id) {
    for (var i = 0; i < S.items.length; i++) { if (S.items[i].id === id) { return S.items[i]; } }
    return null;
}
function __wrap(store) { return store.type === "comp" ? new CompItem(store) : new FolderItem(store); }

function CompItem(store) { this._s = store; }
__getter(CompItem.prototype, "id", function () { return this._s.id; });
__getter(CompItem.prototype, "name", function () { return this._s.name; });
__getter(CompItem.prototype, "selected", function () { return !!this._s.selected; });
__getter(CompItem.prototype, "frameRate", function () { return this._s.frameRate; });
__getter(CompItem.prototype, "frameDuration", function () { return 1 / this._s.frameRate; });
__getter(CompItem.prototype, "duration", function () { return this._s.duration; });
__getter(CompItem.prototype, "displayStartTime", function () { return this._s.displayStartTime || 0; });
__getter(CompItem.prototype, "displayStartFrame", function () {
    return (S.displayStartFrame || 0) + Math.round((this._s.displayStartTime || 0) * this._s.frameRate);
});
__getter(CompItem.prototype, "workAreaStart", function () { return this._s.workAreaStart; },
         function (v) { this._s.workAreaStart = v; });
__getter(CompItem.prototype, "workAreaDuration", function () { return this._s.workAreaDuration; },
         function (v) { this._s.workAreaDuration = v; });
CompItem.prototype.remove = function () {
    var id = this._s.id;
    var kept = [];
    for (var i = 0; i < S.items.length; i++) { if (S.items[i].id !== id) { kept.push(S.items[i]); } }
    S.items = kept;
    var queue = [];
    for (var q = 0; q < S.queue.length; q++) { if (S.queue[q].compId !== id) { queue.push(S.queue[q]); } }
    S.queue = queue;
};
__getter(CompItem.prototype, "width", function () { return this._s.width || 1920; });
__getter(CompItem.prototype, "height", function () { return this._s.height || 1080; });
CompItem.prototype.openInViewer = function () { S.log.push(["viewer", this._s.id]); };

function FolderItem(store) { this._s = store; }
__getter(FolderItem.prototype, "id", function () { return this._s.id; });
__getter(FolderItem.prototype, "name", function () { return this._s.name; });
FolderItem.prototype.remove = function () {
    var id = this._s.id;
    var children = {};
    var kept = [];
    for (var i = 0; i < S.items.length; i++) {
        if (S.items[i].parentId === id) { children[S.items[i].id] = true; }
        if (S.items[i].id !== id && S.items[i].parentId !== id) { kept.push(S.items[i]); }
    }
    S.items = kept;
    var queue = [];
    for (var q = 0; q < S.queue.length; q++) { if (!children[S.queue[q].compId]) { queue.push(S.queue[q]); } }
    S.queue = queue;
};

/* ---------- render queue ---------- */
function OutputModule(entry, index) { this._e = entry; this._i = index; }
__getter(OutputModule.prototype, "name", function () { return this._e.outputModules[this._i - 1].name; });
__getter(OutputModule.prototype, "templates", function () { return S.templates.slice(0); });
__getter(OutputModule.prototype, "file", function () {
    var path = this._e.outputModules[this._i - 1].path;
    return path ? new File(path) : null;
}, function (file) {
    this._e.outputModules[this._i - 1].path = file.fsName;
    if (this._e.status === "NEEDS_OUTPUT") { this._e.status = "QUEUED"; }
});
OutputModule.prototype.applyTemplate = function (name) {
    if (S.templates.indexOf(name) < 0) { throw new Error("Template not found: " + name); }
    this._e.outputModules[this._i - 1].name = name;
};
OutputModule.prototype.saveAsTemplate = function (name) {
    if (S.templates.indexOf(name) < 0) { S.templates.push(name); }
};

function RenderQueueItem(entry) { this._e = entry; }
__getter(RenderQueueItem.prototype, "comp", function () { return new CompItem(__item(this._e.compId)); });
__getter(RenderQueueItem.prototype, "status", function () { return STATUS_BY_NAME[this._e.status]; });
__getter(RenderQueueItem.prototype, "render", function () {
    return this._e.status === "QUEUED" || this._e.status === "RENDERING";
}, function (value) {
    var status = this._e.status;
    if (RENDERED[status] || status === "RENDERING") { throw new Error("The item has already been rendered"); }
    if (value) {
        if (status === "NEEDS_OUTPUT") { throw new Error("The item needs an output before it can be queued"); }
        this._e.status = "QUEUED";
    } else if (status === "QUEUED") {
        this._e.status = "UNQUEUED";
    }
});
__getter(RenderQueueItem.prototype, "comment", function () { return this._e.comment || ""; },
         function (value) { this._e.comment = String(value); });
__getter(RenderQueueItem.prototype, "numOutputModules", function () { return this._e.outputModules.length; });
RenderQueueItem.prototype.outputModule = function (i) {
    if (i < 1 || i > this._e.outputModules.length) { throw new Error("Output module index out of range"); }
    return new OutputModule(this._e, i);
};
RenderQueueItem.prototype.getSetting = function (key) {
    if (key !== "Time Span") { throw new Error("Unknown setting " + key); }
    return this._e.timeSpanSetting === undefined ? 0 : this._e.timeSpanSetting;
};
RenderQueueItem.prototype.setSetting = function (key, value) {
    if (key !== "Time Span") { throw new Error("Unknown setting " + key); }
    this._e.timeSpanSetting = value;
};
__getter(RenderQueueItem.prototype, "timeSpanStart", function () {
    var comp = __item(this._e.compId);
    if (this._e.timeSpanSetting === 1) { return comp.workAreaStart; }
    if (this._e.timeSpanSetting === 2) { return this._e.customStart; }
    return 0;
}, function (value) {
    if (this._e.timeSpanSetting !== 2) { this._e.customDuration = this.timeSpanDuration; }
    this._e.timeSpanSetting = 2;
    this._e.customStart = value;
});
__getter(RenderQueueItem.prototype, "timeSpanDuration", function () {
    var comp = __item(this._e.compId);
    if (this._e.timeSpanSetting === 1) { return comp.workAreaDuration; }
    if (this._e.timeSpanSetting === 2) { return this._e.customDuration; }
    return comp.duration;
}, function (value) {
    if (this._e.timeSpanSetting !== 2) { this._e.customStart = this.timeSpanStart; }
    this._e.timeSpanSetting = 2;
    this._e.customDuration = value;
});
RenderQueueItem.prototype.duplicate = function () {
    var copy = JSON.parse(JSON.stringify(this._e));
    if (RENDERED[copy.status]) { copy.status = "QUEUED"; }
    S.queue.push(copy);
    return new RenderQueueItem(copy);
};
RenderQueueItem.prototype.remove = function () {
    var index = S.queue.indexOf(this._e);
    if (index < 0) { throw new Error("Object is invalid"); }
    S.queue.splice(index, 1);
};

var __renderQueue = {
    item: function (i) {
        if (i < 1 || i > S.queue.length) { throw new Error("Render queue index out of range"); }
        return new RenderQueueItem(S.queue[i - 1]);
    },
    items: {
        add: function (comp) {
            var entry = { compId: comp.id, status: "NEEDS_OUTPUT", comment: "", timeSpanSetting: 0,
                          outputModules: [{ name: S.templates[0], path: null }] };
            S.queue.push(entry);
            return new RenderQueueItem(entry);
        }
    },
    showWindow: function (show) { S.log.push(["showWindow", !!show]); },
    renderAsync: function () { S.log.push(["render", true]); S.rendering = true; }
};
__getter(__renderQueue, "numItems", function () { return S.queue.length; });
__getter(__renderQueue, "rendering", function () { return !!S.rendering; });

/* ---------- project and app ---------- */
var __project = {
    renderQueue: __renderQueue,
    items: {
        addComp: function (name, width, height, pixelAspect, duration, frameRate) {
            S.nextId = (S.nextId || 1000) + 1;
            var store = { id: S.nextId, type: "comp", name: name, parentId: null, selected: false,
                          frameRate: frameRate, duration: duration, displayStartTime: 0,
                          workAreaStart: 0, workAreaDuration: duration, width: width, height: height };
            S.items.push(store);
            return new CompItem(store);
        }
    },
    item: function (i) { return __wrap(S.items[i - 1]); },
    itemByID: function (id) { var store = __item(id); return store ? __wrap(store) : null; },
    importFile: function (options) {
        var path = options.file.fsName;
        var preset = S.presets && S.presets[path];
        if (!preset) { throw new Error("File not found: " + path); }
        S.nextId = (S.nextId || 1000) + 1;
        var folder = { id: S.nextId, type: "folder", name: __basename(path), parentId: null };
        S.nextId += 1;
        var comp = { id: S.nextId, type: "comp", name: "PRESET", parentId: folder.id, frameRate: 25,
                     duration: 1, displayStartTime: 0, workAreaStart: 0, workAreaDuration: 1 };
        S.items.push(folder, comp);
        S.queue.push({ compId: comp.id, status: "QUEUED", comment: "", timeSpanSetting: 0,
                       outputModules: [{ name: preset.moduleName, path: "/tmp/preset" }] });
        return new FolderItem(folder);
    },
    save: function () { S.log.push(["save", S.file]); }
};
__getter(__project, "numItems", function () { return S.items.length; });
__getter(__project, "displayStartFrame", function () { return S.displayStartFrame || 0; });
__getter(__project, "file", function () { return S.file ? new File(S.file) : null; });

var app = {
    project: __project,
    version: S.version,
    beginUndoGroup: function (name) { S.log.push(["undo", name]); },
    endUndoGroup: function () { },
    beginSuppressDialogs: function () { },
    endSuppressDialogs: function () { }
};
/* ---------------- the bootstrap follows ---------------- */
