# Plan: render queue tool as a rez package, published through AYON

> **Changed (2026-12-23): publishing now uses headless CookBook, not AYON's Publisher.** Each item
> ticked to publish gets a publish file next to its render scene and a `cookbook-publish` Deadline
> job (see the README, "Publishing with headless CookBook", and decision 0001 in the studio
> knowledge, `knowledge/after-effects/`). So the tool's AYON creator, the `ayon_plugins/` folder,
> `TS_AYON_CREATE_PATHS`, the fork's `enabled` switch for AYON's render creator, D4, D5 and risks
> S4 and R4 no longer apply. Output paths no longer carry the work file version, and files are
> always named after the comp (the Use Comp Name option is gone). Sections 5 and 6.3 below
> describe the earlier design and are kept for the record.

Status: **agreed; phases 1 (rez package), 2 (After Effects host) and 3 (services and window) done** on the `AyonConversion` branch. Pieces
marked *(exists)* are built; everything else is still to do.

## 1. Goals

1. **Core code and versioning live in one rez package.** Switching to another version of the tool
   (a new release, a rollback, a developer build) means asking rez for a different version. It
   doesn't mean rebuilding AYON addons.
2. **The AYON entry point is thin and rarely changes.** It only adds a button and turns off AYON's
   own creator. The rez environment comes from the studio's `ayon-launch-environment` addon.
3. **The tool replaces AYON's After Effects `render` creator.** It sets up render queue items
   (presets, output paths, frame ranges) and creates the instances the AYON Publisher publishes.
4. **Renders stay in the work file's context; each one publishes to its own context.** An artist
   working at sequence level renders into the sequence's work area as today. Each render is
   published to the shot (folder and task) its naming points to.
5. **Keep what artists have today.** That includes local renders with live progress, our own
   Deadline submission and job monitoring, work-area frame ranges, and the studio output templates.
6. **AYON only.** v2 has no Toolkit launcher. Toolkit projects keep using `v1.4.x`, which
   ts-config-default2 pins by git tag.

## 2. The template: how scene_fx_manager is built

| scene_fx_manager | What we take from it |
|---|---|
| `package.py`: `requires = ["QtPy", "~ts_logger", "~ts_qt_utils"]`; `commands()` adds `{root}/src` to `PYTHONPATH` and sets `SCENE_FX_MANAGER_ROOT` | the same shape, plus the AYON variables in section 3.4 |
| `CMakeLists.txt` with `RezBuild`: `rez_install_python` for `src/*.py`, `rez_install_files` for `*.jsx/*.qss/*.json` and `bin/` | the same, plus `presets/*.aep` and `ayon_plugins/` |
| `version = '<version>'`, filled in by the release tool; `__version__` in the package | the same |
| layers: `ui → services → engine → host`; `tests/test_architecture.py` checks the UI never touches the host and the core never imports Qt or sgtk | the same rules, plus "only `integrations/ayon` imports `ayon_*`" |
| `host/base.py` contract, `host/memory.py` for tests and demos, `host/aftereffects/` with **one ES3 JSX library** run by `jsx_runner.py` (`AfterFX.com -ro`, result returned as a JSON file) | the same, with a second transport through AYON's stub (section 3.3) |
| `tests/ae_mock/` (a mock After Effects object model) and `test_aftereffects_jsx.py`, which runs the real JSX under Duktape | reuse it for the render queue JSX |
| `ui/qtbinding.ensure_binding()`: QtPy uses the Qt binding already loaded in the process | required: inside AYON the window runs in AYON's Python, which already has its own Qt binding |
| `toolkit_app.py` plus a thin Toolkit wrapper repo | **not carried over** (AYON only); `integrations/ayon/` takes its place |

## 3. Repo 1: the rez package (this repo, restructured)

### 3.1 Name and versioning

- **Rez package and Python package: `ts_ae_comp_to_render_queue`** (D1). This is the current name
  with underscores: rez package names can't contain hyphens, because a hyphen separates the name from
  the version in a request (`name-1.2`). The repo keeps its name.
- Version tags `v2.0.0` and up. `v1.4.x` stays the Toolkit app.
- `ts_ae_comp_to_render_queue.__version__` is shown in the window title and logged at launch, so
  support can see which version an artist ran.

### 3.2 Layout

```
package.py
CMakeLists.txt
README.md
docs/            ARCHITECTURE.md, AYON.md (setup, settings), SETTINGS.md, this plan
config/          ts_ae_comp_to_render_queue.example.json
presets/         *.aep output module presets           (from hooks/render_presets/)
ayon_plugins/
  create/create_ts_render_queue.py     one line: from ts_ae_comp_to_render_queue.integrations.ayon.creator import RenderQueueCreator
  publish/collect_render_queue_frame_range.py  (exists; moves here)
  publish/collect_publish_context.py   (new, section 6.3)
  publish/validate_publish_context.py  (new, section 6.3)
src/ts_ae_comp_to_render_queue/
  __init__.py      __version__
  model.py         RenderItem, OutputModule, FrameRange, PublishContext: plain data
  settings.py      + settings_defaults.json            (exists)
  output_paths.py                                      (exists)
  naming.py        publish context from comp / file naming (section 6.1)
  host/
    base.py        contract: snapshot(), apply(batch), render_local(), render_status(), save(), copy_project()
    memory.py      in-memory render queue for tests and the demo
    aftereffects/
      host.py
      transports.py   AyonStubTransport (stub.run_jsx_file) and AfterFXComTransport (AfterFX.com -ro)
      jsx/render_queue_ae.jsx   ES3: queue snapshot, apply batch, render, manifests
  services/
    session.py     the only object the UI holds
    planner.py     rows + settings -> a batch of host ops + output paths (preview before apply)
    render_follower.py, frames.py   (from render_monitor.py; the Qt part is ui/render_monitor.py)
    deadline/      submit.py, monitor.py (from dialog.py and deadline_monitor.py)
    publish.py     instance plan (from ayon_publish.py, exists)
  integrations/
    ayon/          the only code that imports ayon_core / ayon_api / ayon_aftereffects
      launch.py    show(): called by the panel button
      creator.py   RenderQueueCreator (section 5)
      context.py   work file context, template data, folder and task lookups, project attributes
      picker.py    context picker widget, built on ayon_core.tools.utils folder and task widgets
  ui/              dialog, widgets, theme, qtbinding (from python/app/ui and dialog.py)
tests/             pytest: settings, paths, naming, planner, JSX against the mock, architecture rules
```

These are removed: `app.py`, `info.yml`, the SGTK `hooks/` folder (the presets move to
`presets/`), and `azure-pipelines.yml` (Shotgun's CI template).

`dialog.py` (about 4,000 lines) is split up along the way. After Effects calls and Deadline calls
move into `host/` and `services/`, and the window keeps only widgets and their signal wiring.
`test_architecture.py` stops them creeping back in.

### 3.3 Talking to After Effects

There's one JSX library and one request/response format, with two ways of running it:

| Transport | How it runs | Used where |
|---|---|---|
| `AyonStubTransport` | `get_stub().run_jsx_file(script)` over AYON's websocket; no process start-up | inside AYON (default) |
| `AfterFXComTransport` | `AfterFX.com -ro script` on a worker thread (scene_fx_manager / camxchange runner) | tests against a real AE, the command line, and when the AYON panel isn't connected |

Both run the same generated script: the library, plus one call with the request embedded as JSON.
The script writes its result to a JSON file. Calls are coarse:

- one call to read the whole queue;
- one to apply a batch, as one undo group;
- one per poll while rendering.

`engine.adobe` and its object proxy go away.

### 3.4 `package.py`

```python
name = "ts_ae_comp_to_render_queue"
version = "<version>"
requires = ["~QtPy", "~ts_logger", "~ts_qt_utils"]      # weak: see risk R3
private_build_requires = ["python-3.9+"]

def commands():
    env.PYTHONPATH.append("{root}/src")
    env.TS_AE_COMP_TO_RENDER_QUEUE_ROOT = "{root}"
    env.PYBLISHPLUGINPATH.append("{root}/ayon_plugins/publish")
    env.TS_AYON_CREATE_PATHS.append("{root}/ayon_plugins/create")
    env.TS_AYON_AE_TOOLS.append("Render Queue...=ts_ae_comp_to_render_queue.integrations.ayon.launch.show")
```

The last two variables are the whole contract with the AYON side (section 4). Another studio tool,
such as scene_fx_manager, adds itself to the panel the same way, with one line in its own
`package.py`.

## 4. The AYON side

### 4.1 What has to happen inside AYON

1. **The rez environment in the After Effects launch.** This is **handled by
   `ayon-launch-environment`** (D3), the studio addon that starts After Effects inside a rez
   resolve. Our package only has to be in its After Effects request. That addon is owned and changed
   separately; this project makes no changes to it.
2. **Register our creator.** AYON registers creator paths at host install, from the host addon and
   from any addon that implements `IPluginPaths.get_create_plugin_paths(host_name)`.
   `PYBLISHPLUGINPATH` covers publish plug-ins but not creators.
3. **Add a button to the After Effects panel.** The panel is fixed HTML inside a signed `.zxp` that
   ships in `ayon-aftereffects`. Changing it means rebuilding and re-signing the `.zxp` and bumping
   `ExtensionBundleVersion`; the launch hook reinstalls it when that version changes.
4. **Turn off AYON's own `render` creator.** Its settings have no `enabled` switch today.

### 4.2 The `ayon-aftereffects` fork

`territorystudiopipeline/ayon-aftereffects`, tracking ynput, with one small generic patch:

- **Panel:** a "Studio tools" section built at panel load from a new route, `get_studio_tools`. It
  lists the `TS_AYON_AE_TOOLS` entries (`Label=package.module.function`; no `:`, the Linux/macOS path separator). A second route,
  `studio_tool_route(id)`, imports the module and calls the function on the main thread. The `.zxp`
  is rebuilt once, and adding later tools needs no panel change.
- **Creator settings:** `enabled` added to `CreateRenderPlugin`.
- **Creator paths, if `ayon-launch-environment` doesn't register them:** `install()` registers paths
  from `TS_AYON_CREATE_PATHS` (about five lines).
- **Versioning:** the addon version is upstream's version plus a studio suffix. Rebasing on each
  ynput release is the cost; keeping the patch generic keeps that small, and it can be offered upstream.

### 4.3 Suggestions for `ayon-launch-environment` (not changed by this project)

These are optional and generic. Everything in this plan also works without them, using the
fallbacks shown.

| Suggestion | Fallback without it |
|---|---|
| `IPluginPaths` returning create (and load) paths for a host from `TS_AYON_CREATE_PATHS` (and `TS_AYON_LOAD_PATHS`) in the launch environment | the fork registers them (4.2) |
| per-project tool settings overrides, written to a JSON file at launch, e.g. `TS_COMP_TO_RQ_SETTINGS` | rez package defaults, plus an optional project JSON file named by `TS_COMP_TO_RQ_SETTINGS` |
| a developer override for the rez request | whatever developer workflow the addon already has |

### 4.4 Switching versions

| Who | How |
|---|---|
| Release | `rez release` v2.1.0, then change the After Effects request in `ayon-launch-environment`. It applies at the next After Effects launch. |
| One project | project override of that request (pin, or try a release candidate), if the addon supports overrides |
| Rollback | set the request back; the previous package is still installed |
| Developer | a local `rez build --install` path in the resolve |

An AYON bundle change is only needed when the fork changes, which should be rare.

## 5. The creator that replaces AYON's

`RenderQueueCreator` lives in `integrations/ayon/creator.py`; the plug-in file in
`ayon_plugins/create/` only imports it. (AYON discovers any creator class a plug-in file imports.)

**Identity**

- `identifier = "ts_render_queue"`, label "Render (Render Queue tool)".
- `product_base_type = product_type = "render"`, so AYON's After Effects publish chain still applies:
  - `CollectAERender`, `ValidateRenderQueue` and `CollectExistingFrames`;
  - `ValidateRenderedFiles`, review and integration.

  They select by product type, not by creator.
- `create_allow_context_change = True`.

**Instance data** (imprinted into the project with `stub.imprint`, as AYON's creator does)

```
members            [comp_id]
folderPath, task   the publish context (section 6)
creator_attributes render_target = "frames", mark_for_review
ts_render_queue    {preset, frame_mode, use_comp_name, output_paths, context_source, settings_version}
publish_attributes ValidateInstanceInContext: active = False   (section 6.3)
```

`context_source` is `naming`, `picked` or `workfile`, so the Publisher plug-ins know whether an
artist chose the context on purpose.

**Product names** always include the comp (`{composition}`), as AYON's creator does for
several comps. Two comps publishing to the same shot then never produce the same product.

**One instance per item (D4).** Every render queue item the tool manages has an instance, and the
"Publish with AYON" tick is the instance's `active` flag. The instance is the record of the item's
settings and publish context, whether or not it's published.

**Methods**

- `create()` (Publisher > Create, for the selected comps): adds and configures render queue items
  with the defaults or the pre-create values (preset, frame mode), resolves the publish context from
  naming, then imprints. It calls the same `services` code the window uses.
- `collect_instances()`: our identifier only.
- `update_instances()`: re-imprints. If the preset or frame mode changed in the Publisher, it
  reapplies the render queue item through `services`.
- `remove_instances()`: removes the metadata, and optionally the render queue item.
- `get_dynamic_data()`: `{composition}` in product names.

**Through the window.** The window doesn't imprint itself. It goes through a `CreateContext` and this
creator (`ctx.create` for new items, attribute changes plus `ctx.save_changes()` for existing ones).
That way the window and the Publisher run the same code.

**Retiring AYON's creator.** Set `enabled: false` (the fork setting) in the After Effects settings
of projects that use the tool. Existing instances made by AYON's creator are **not converted** (D5).
Once AYON's creator is off, nothing loads those instances, so the Publisher reports them until
they're removed. That only matters for work files that already used AYON's render creator. If a
pilot project turns some up, the Publisher's remove action is enough, or a convertor can be added then.

## 6. Publish context (sequence-level work, shot-level publishes)

**Renders stay in the work file's context (D6).** Output paths are built from the work file's
template data, exactly as today, so a sequence work file renders into the sequence's
`_work/aftereffects/renders/...`. Only the **publish** context changes per item.

### 6.1 Resolving the context from naming

`naming.py` holds settings-driven rules that turn a comp name into a folder (and optionally a task):

```json
"publish_context": {
    "rules": [
        {"pattern": "^(?P<folder>sh\\d{3,4})(?:_|$)", "scope": "children"},
        {"pattern": "^(?P<folder>sq\\d{3})_(?P<shot>sh\\d{3,4})", "scope": "project"}
    ],
    "default_task": "{workfile_task}",
    "fallback": "workfile"
}
```

- The comp name is what the output file is named after (`{ae_comp_name}_v###`), so "the file
  naming" and "the comp naming" are the same rule. Using the comp name means the context is known
  before anything is rendered.
- `scope: children` looks for the folder under the work file's folder (a sequence's shots). Other
  scopes are `siblings` and `project`.
- The task is the work file's task name on the target folder. If that task doesn't exist there, the
  item is flagged; nothing guesses.
- No match means the work file's context (`fallback`), shown with a warning tag.

### 6.2 Where the context is resolved: in the tool, checked in the collector

The context could be resolved only by a publish collector at publish time. **Resolving it in the
tool when the instance is made, and checking it again at publish, works better:**

| | Only in the collector | **In the tool, checked in the collector** |
|---|---|---|
| Publisher shows the right shot before publishing | no: it shows the work file's context until collection | yes |
| artist can correct a wrong match | no | yes (the window's context picker, or the Publisher's context field) |
| comps with no shot in the name | silently publish to the work file's context | flagged when the instance is made |
| a comp renamed after the instance was made | picked up | flagged by the validator (section 6.3) |

The picker in the window (a dialog built on `ayon_core.tools.utils` folder and task widgets) is for
corrections and for comps whose names don't follow the rules. **Match contexts** reapplies the
naming rules to the selected rows.

### 6.3 Publishing

AYON's collectors already read `folderPath` and `task` per instance, so each render integrates into
its shot's product. Our plug-ins:

1. **`CollectPublishContext`** (before AYON's render collector) re-runs the naming rules on the comp
   name. For instances whose `context_source` is `naming`, it updates the context if the comp was
   renamed. It also refreshes `folderEntity` and `taskEntity` on the instance.
2. **`ValidatePublishContext`** fails clearly if the folder or task doesn't exist, or if a `picked`
   context disagrees with the naming (the artist confirms or re-picks). It replaces After Effects'
   **Validate Instance In Context**, which fails any instance outside the work file's context; our
   creator sets that one inactive per instance.
3. **Frame range:** `ValidateSceneSettings` compares with the instance's folder attributes, but its
   timeline check is skipped by default (`skip_timelines_check = [".*"]` in the server defaults).
   Our frame-range collector (exists) publishes the rendered range.
4. **Product version:** the work file version is used for the product version. A shot product that
   already has v012 from another work file would clash (**risk R5**). This needs testing against the
   studio's "follow workfile version" setting before go-live.

### 6.4 Paths stay unique

Several shots' renders now share the sequence's render area. The planner refuses to apply when two
items would write to the same output path (the same comp-less file name, for example). When an item's
publish context isn't the work file's, it turns on "use comp name" for that item.

### 6.5 Deadline

Job name and comment include the publish context (e.g. `sq010/sh010 - comp_main_v012`). Pool, group
and the other defaults stay per project. Output paths are unchanged, so nothing else changes.

## 7. Settings

| What | Where | Why |
|---|---|---|
| Defaults (presets, movie formats, templates, Deadline defaults, naming rules) | `settings_defaults.json` in the rez package (exists) | versioned with the code that reads them |
| Studio and project overrides | a JSON file named by `TS_COMP_TO_RQ_SETTINGS` (exists), from `ayon-launch-environment` if it takes up the suggestion, or a project file | per-project overrides without code changes |
| **Render pool per project** (was ShotGrid `sg_ae_render_pool`) | **AYON project attribute** (D7), proposed name `aeRenderPool` (scope: project, type: string). An AYON admin creates it in the server's attribute settings. | read with `ayon_api.get_project(name)["attrib"]`; when it isn't set, the settings default is used |
| Per-user UI state (column widths, last Deadline choices) | QSettings, as now | unchanged |

## 7a. What the studio `core` settings tell us

From the studio's `core` settings (shared in the session):

**Versioning.** `CollectAnatomyInstanceData.follow_workfile_version` is **off**, so each product
gets its own next version, not the work file's. Risk R5 (two work files publishing the same
version to one shot) doesn't apply. `CollectSceneVersion` includes `aftereffects`, so work file
names must still carry a version (AYON's render collector refuses otherwise), and `ValidateVersion`
is on for After Effects.

**Render product types.** All are base type `render`, except one:

| Product type | Product name template | Task types | Notes |
|---|---|---|---|
| `render` (default) | `{product[type]}{Task[name]}{Variant}<_{Aov}>` | any | Art tasks in After Effects: `{product[type]}{Task[name]}{Composition}{Variant}` |
| `comp` | `O_{folder[name]}_comp` | Comp | no variant or comp name: one per folder |
| `precomp` | `PRC_{folder[name]}_{variant}` | Comp, OnSetGraphics, ScreenGraphics | |
| `retime` | `IR_{folder[name]}_{variant}` | Comp | |
| `slapcomp` | `SLAP_{folder[name]}_slap` | Comp, OnSetGraphics, ScreenGraphics | one per folder |
| `graphics` | `GFX_{Composition}_` | any | |
| `element` | `E_{folder[name]}_{variant}` | Comp | base type **`prerender`** |

Consequences for the creator:

- Each item needs a **product type** (and a variant), so the window gets a product type column.
  `{folder[name]}` is the instance's folder, so these names follow the publish context (section 6):
  a shot comp rendered from a sequence work file publishes as `O_sh010_comp` on the shot.
- `comp` and `slapcomp` names have no variant or comp name, so two items with the same type and
  folder would publish the same product. A validator (and the window) must refuse that.
- AYON's After Effects render collector only collects base type `render`. `element` (`prerender`)
  isn't handled by the After Effects publish plug-ins at all, so it's out of scope unless we add a
  collector for it (decision D9).
- Product names come from AYON (`Creator.get_product_name` with these profiles), never built by
  the tool, so changing the templates in AYON settings is enough.
- `product_types_smart_select` maps the task name `comp_wip` to `comp`: the window's default
  product type can follow the same table.

**Publishing.** Render, review and prerender products use the publish template named `render`
(`template_name_profiles`). `ExtractReview` makes a PNG (single frame) and an H.264 MP4 for the
`render` family, so items marked for review get reviewables with no extra settings.

**Disk layout.** The project folder structure has `shots/`, `assets/{characters,locations}`,
`editorial/`, `resources/` and `prod/` at the project root, not Toolkit's `sequences/`. So the
render paths almost certainly need new templates (risk R6): they depend on the anatomy templates
and folder paths, which aren't in `core` (still needed).

## 7b. What the project anatomy tells us

- **Root:** one root, `work` (`X:` / `/mnt/share/projects` / `/Volumes/projects-a`), as the default
  templates assumed.
- **Work files:** `{root[work]}/{project[name]}/{hierarchy}/{folder[name]}/_work/{app}`, named
  `{folder[name]}_{task[name]}_v###<_{comment}>.{ext}`. The tool now takes `{name}` from the task
  (plus the comment) and only reads the version and comment from the file name, so task names with
  an underscore (`comp_wip`) and commented work files work.
- **Render location (D11, answered):** renders go into the AYON work directory,
  `.../{folder}/_work/aftereffects/renders/<task[_comment]>/v###/...`, the same shape as the Toolkit
  layout but under the new folder structure (`shots/...`, `assets/...`). The folder path is the
  disk path, so risk R6 is resolved.
- **Publishing:** the `render` publish template is
  `.../{folder}/_publishes/{product[type]}/{product[name]}/v###/{representation}/{product[name]}_v###.####.ext`.
  Integration copies the renders there; nothing in the tool depends on it.
- **Task types:** the product name profiles target `Comp`, `Art`, `OnSetGraphics` and
  `ScreenGraphics`. The project also has a separate `Compositing` task type, which the `comp`,
  `precomp`, `retime` and `slapcomp` profiles don't cover.
- **Render pool:** the project attributes have no render pool yet; an AYON admin needs to add
  `aeRenderPool` (D7) before the Deadline pool can come from AYON.
- **Frame defaults:** `frameStart` 1001, 25 fps, 1920x1080.

## 8. Testing

- **Unit tests (pytest, no After Effects):**
  - settings, output paths and planner (including the unique-path check);
  - naming rules, scopes and fallback;
  - instance plan;
  - frame-range collector *(some exist)*.
- **JSX tests:** extend scene_fx_manager's `ae_mock` with the render queue (items, output modules,
  time span, status, `renderAsync`). Run the real `render_queue_ae.jsx` under Duktape. Check it stays
  ES3.
- **AYON tests (no After Effects):** a fake stub, fake folder and task lookups, and a fake
  `CreateContext` for the creator and the context plug-ins; real pyblish discovery of the plug-ins
  (as already checked for the frame-range collector).
- **Architecture tests:**
  - the UI doesn't touch the host;
  - no `ayon_*` imports outside `integrations/ayon`;
  - no `sgtk` or Qt imports in the core.
- **Manual checklist in After Effects with AYON:**
  - launch from AYON, and confirm the panel button opens the tool;
  - apply and render locally (work area);
  - submit to Deadline;
  - from a sequence work file, render comps named for two shots plus one with no shot in its name;
  - publish existing frames, and check the products land on the right shots;
  - check versions and paths in AYON;
  - roll back to the previous package version and repeat a render.

## 9. Phases

| Phase | Deliverable | Done when |
|---|---|---|
| 0. Spikes | S1, S3, S4 (section 10); D4 | results recorded here |
| 1. Rez package skeleton | layout, `package.py`, CMake, existing modules moved, SGTK files removed, tests run | `rez build` works and the tests pass in a rez environment |
| 2. After Effects host *(done, except the check in a real After Effects)* | JSX library, both transports, mock tests, local render monitor on the new host | queue snapshot, apply and render work in After Effects through `AfterFX.com` |
| 3. Services and UI port *(done, except the check in a real After Effects)* | session, planner, Deadline services; window on qtpy with no `sgtk` or `engine.adobe` | the tool works end to end against After Effects outside AYON |
| 4. AYON integration *(done, except the check in AYON)* | creator, naming rules, context picker, publish plug-ins, render pool attribute, `launch.show()` | the creator works from the Publisher with the Script Editor as the launcher |
| 5. Entry point | fork (panel, `enabled`, creator paths if needed); package added to the After Effects request in `ayon-launch-environment` (by its owners) | button opens the tool in a test bundle; version switching works |
| 6. Pilot | one project, AYON's render creator off, checklist run by an artist | sign-off |
| 7. Roll-out | docs, `main` updated, v2.0.0 released | |

Phases 1–3 don't depend on AYON, so they can start now.

## 10. Risks and spikes

| | Risk | Spike / mitigation |
|---|---|---|
| S1 | `stub.run_jsx_file` from the Qt main thread: does it block the window during long batches, and can `renderAsync` with polling work through it? The Toolkit bridge measured ~4 ms per status query during a render (also through the CEP panel). Also check whether `AfterFX.com -ro` scripts run at all while After Effects renders. | Measure with a 50-item apply and a local render. If it blocks, run the call on a worker thread with the same local event loop the AfterFX.com runner uses. |
| S3 | Does a `.zxp` signed by the studio install and load on locked-down machines? | Build and sign once, install through the existing hook on a test machine. |
| S4 | `CreateContext` created from the window while the Publisher is open: stale instances? | The window refreshes its own context before each change; the Publisher needs Refresh. Document it, or emit an event the Publisher listens to. |
| R3 | `QtPy` from rez shadowing AYON's `qtpy` (rez paths come first on `PYTHONPATH`) | Weak requirement (`~QtPy`) not requested in the After Effects resolve; `ensure_binding()` at launch. Worth checking with `ayon-launch-environment`'s owners. |
| R4 | AYON After Effects collection re-queues Done items (`getRenderInfo`) | Read the time span before (exists); the window treats re-queued copies as the same item (match by comp and output path). |
| R5 | Product version clashes when several work files publish to one shot | **Resolved:** `follow_workfile_version` is off in the studio settings, so each product takes its own next version. |
| R6 | AYON folder paths don't mirror the disk layout the templates assume | **Resolved:** the anatomy builds paths from the folder path (`{hierarchy}/{folder[name]}`), and the defaults now follow the anatomy work directory. |
| R7 | Comp naming isn't consistent enough for the rules | The rules are settings; unmatched comps are flagged, not guessed; the picker covers the rest. |

## 11. Decisions

| | Decision | Answer |
|---|---|---|
| D1 | rez package name | `ts_ae_comp_to_render_queue` (the current name; rez doesn't allow hyphens) |
| D2 | studio addon | `ayon-launch-environment` (owned separately; suggestions only) |
| D3 | rez environment for After Effects | `ayon-launch-environment` starts After Effects inside a rez resolve |
| D4 | one instance per managed item (tick = active), or only for ticked items | one per item |
| D5 | convert existing AYON `render` instances | no (section 5) |
| D6 | where renders go | the work file's context; the publish context comes from naming (section 6) |
| D7 | render pool per project | AYON project attribute, proposed `aeRenderPool` |
| D8 | Toolkit launcher in v2 | removed; Toolkit projects stay on `v1.4.x` |
| D9 | support `element` (base type `prerender`) from this tool | not now: the tool offers `product_type_items` only (Graphics, Slap Comp, PreComp); `element` would need a collector for `prerender` |
| D10 | two items publishing the same product (e.g. two Slap Comps on one shot) | refused: the instance is left inactive when synced, and `ValidateUniqueProducts` fails the publish |
| D11 | render output layout under AYON | the anatomy work directory: `.../_work/aftereffects/renders/<task[_comment]>/v###/` (section 7b) |
