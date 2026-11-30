# Plan: render queue tool as a rez package, published through AYON

Status: **proposal, for review**. Nothing here is built yet except the pieces marked *(exists)*,
which are on the `AyonConversion` branch and will move into the new layout.

## 1. Goals

1. **Core code and versioning live in one rez package.** Switching to another version of the tool
   (a new release, a rollback, a developer build) means asking rez for a different version. It
   doesn't mean rebuilding AYON addons.
2. **The AYON entry point is thin and rarely changes.** It only finds the rez package, registers its
   plug-ins and adds a button. New tool versions don't touch it.
3. **The tool replaces AYON's After Effects `render` creator.** It sets up render queue items
   (presets, output paths, frame ranges) and creates the instances the AYON Publisher publishes.
4. **Every render has its own context.** An artist working at sequence level can render comps for
   individual shots, and each render publishes to its shot (folder and task) correctly.
5. **Keep what artists have today.** That includes local renders with live progress, our own
   Deadline submission and job monitoring, work-area frame ranges, and the studio output templates.

## 2. The template: how scene_fx_manager is built

| scene_fx_manager | What we take from it |
|---|---|
| `package.py`: `requires = ["QtPy", "~ts_logger", "~ts_qt_utils"]`; `commands()` adds `{root}/src` to `PYTHONPATH` and sets `SCENE_FX_MANAGER_ROOT` | the same shape, plus the AYON variables in section 4 |
| `CMakeLists.txt` with `RezBuild`: `rez_install_python` for `src/*.py`, `rez_install_files` for `*.jsx/*.qss/*.json` and `bin/` | the same, plus `presets/*.aep` and `ayon_plugins/` |
| `version = '<version>'`, filled in by the release tool; `__version__` in the package | the same |
| layers: `ui → services → engine → host`; `tests/test_architecture.py` checks the UI never touches the host and the core never imports Qt or sgtk | the same rules, plus "only `integrations/ayon` imports `ayon_*`" |
| `host/base.py` contract, `host/memory.py` for tests and demos, `host/aftereffects/` with **one ES3 JSX library** run by `jsx_runner.py` (`AfterFX.com -ro`, result returned as a JSON file) | the same, with a second transport through AYON's stub (section 3.3) |
| `tests/ae_mock/` (a mock After Effects object model) and `test_aftereffects_jsx.py`, which runs the real JSX under Duktape | reuse it for the render queue JSX |
| `ui/qtbinding.ensure_binding()`: QtPy uses the Qt binding already loaded in the process | required: inside AYON the window runs in AYON's Python, which already has its own Qt binding |
| `toolkit_app.py` plus a separate thin Toolkit wrapper repo (`ts-scene-fx-manager`) | becomes `integrations/ayon/` plus a separate thin AYON entry point (section 4) |

## 3. Repo 1: the rez package (this repo, restructured)

### 3.1 Name and versioning

- Rez package `ae_render_queue` (**decision D1**: the name). The repo can keep its name.
- Version tags `v2.0.0` and up. `v1.4.x` stays the Toolkit app: ts-config-default2 pins
  `v1.4.0` from git, so restructuring `AyonConversion` doesn't affect it.
- `ae_render_queue.__version__` is shown in the window title and logged at launch, so support can
  see which version an artist ran.

### 3.2 Layout

```
package.py
CMakeLists.txt
README.md
docs/            ARCHITECTURE.md, AYON.md (setup, settings), SETTINGS.md, this plan
config/          ae_render_queue.example.json
presets/         *.aep output module presets           (from hooks/render_presets/)
ayon_plugins/
  create/create_ae_render_queue.py     one line: from ae_render_queue.integrations.ayon.creator import RenderQueueCreator
  publish/collect_render_queue_frame_range.py  (exists; moves here)
  publish/validate_render_context.py   (new, section 6.4)
src/ae_render_queue/
  __init__.py      __version__
  model.py         RenderItem, OutputModule, FrameRange, ItemContext: plain data
  settings.py      + settings_defaults.json            (exists)
  output_paths.py                                      (exists; takes per-item template data)
  host/
    base.py        contract: snapshot(), apply(batch), render_local(), render_status(), save(), copy_project()
    memory.py      in-memory render queue for tests and the demo
    aftereffects/
      host.py
      transports.py   AfterFXComTransport (AfterFX.com -ro) and AyonStubTransport (stub.run_jsx_file)
      jsx/render_queue_ae.jsx   ES3: queue snapshot, apply batch, render, manifests
  services/
    session.py     the only object the UI holds
    planner.py     rows + settings -> a batch of host ops + output paths (preview before apply)
    context.py     item contexts: defaults, auto-match by comp name, scope rules (section 6)
    local_render.py   (from render_monitor.py)
    deadline/      submit.py, monitor.py (from dialog.py and deadline_monitor.py)
    publish.py     instance plan (from ayon_publish.py, exists)
  integrations/
    ayon/          the only code that imports ayon_core / ayon_api / ayon_aftereffects
      launch.py    show(): called by the panel button
      creator.py   RenderQueueCreator (section 5)
      context.py   folders, tasks, template data, project attributes (render pool) from AYON
      picker.py    context picker widget, built on ayon_core.tools.utils folder and task widgets
  ui/              dialog, widgets, theme, qtbinding (from python/app/ui and dialog.py)
tests/             pytest: settings, paths, planner, context, JSX against the mock, architecture rules
```

`dialog.py` (about 4,000 lines) is split up along the way. After Effects calls and Deadline calls
move into `host/` and `services/`, and the window keeps only widgets and their signal wiring.
`test_architecture.py` stops them creeping back in.

### 3.3 Talking to After Effects

There's one JSX library and one request/response format, with two ways of running it:

| Transport | How it runs | Used where |
|---|---|---|
| `AyonStubTransport` | `get_stub().run_jsx_file(script)` over AYON's websocket; no process start-up | inside AYON (default) |
| `AfterFXComTransport` | `AfterFX.com -ro script` on a worker thread (scene_fx_manager / camxchange runner) | CLI, tests, the Toolkit fallback, and when the AYON panel isn't connected |

Both run the same generated script: the library, plus one call with the request embedded as JSON.
The script writes its result to a JSON file. Calls are coarse:

- one call to read the whole queue;
- one to apply a batch, as one undo group;
- one per poll while rendering.

`engine.adobe` and its object proxy go away.

### 3.4 `package.py`

```python
name = "ae_render_queue"
version = "<version>"
requires = ["~QtPy", "~ts_logger", "~ts_qt_utils"]      # weak: see risk R3
private_build_requires = ["python-3.9+"]

def commands():
    env.PYTHONPATH.append("{root}/src")
    env.AE_RENDER_QUEUE_ROOT = "{root}"
    env.PYBLISHPLUGINPATH.append("{root}/ayon_plugins/publish")
    env.TS_AYON_CREATE_PATHS.append("{root}/ayon_plugins/create")     # read by the studio addon
    env.TS_AYON_AE_TOOLS.append("Render Queue...=ae_render_queue.integrations.ayon.launch:show")
```

The last two variables are the entire contract with the AYON side (section 4). Another studio tool,
such as scene_fx_manager, adds itself to the panel the same way, with one line in its own `package.py`.

## 4. Repo 2: the AYON entry point

### 4.1 What has to happen inside AYON

1. **Get the rez environment into the After Effects launch.** AYON starts After Effects and its own
   Python host process. That process imports our code, so `PYTHONPATH` and the variables above must
   be in the launch environment.
2. **Register our creator.** AYON registers creator paths at host install, from the host addon and
   from any addon that implements `IPluginPaths.get_create_plugin_paths(host_name)`.
   `PYBLISHPLUGINPATH` covers publish plug-ins but not creators.
3. **Add a button to the After Effects panel.** The panel is fixed HTML inside a signed `.zxp` that
   ships in `ayon-aftereffects`. Changing it means rebuilding and re-signing the `.zxp` and bumping
   `ExtensionBundleVersion`; the launch hook reinstalls it when that version changes.
4. **Turn off AYON's own `render` creator.** Its settings have no `enabled` switch today.

### 4.2 Options

| | A. Fork ayon-aftereffects only | B. Studio addon only | **C. Small fork + studio addon** |
|---|---|---|---|
| rez into the launch | in the fork's launch hook | studio addon prelaunch hook | studio addon prelaunch hook |
| creator path | fork reads `TS_AYON_CREATE_PATHS` | `IPluginPaths` | `IPluginPaths` |
| panel button | yes | **no** (Publisher > Create only) | yes |
| disable AYON's render creator | yes | no | yes (fork) |
| per-project tool versions in AYON settings | awkward | yes | yes |
| upstream updates | every studio change must be merged again | none | small, generic patch; can be offered upstream |

**Recommendation: C.** It gives two thin repos, and neither of them holds tool code.

**`ayon-aftereffects` fork** (`territorystudiopipeline/ayon-aftereffects`, tracking ynput):

- **Panel:** a "Studio tools" section built at panel load from a new route, `get_studio_tools`. It
  lists the `TS_AYON_AE_TOOLS` entries (`label=module:function`). A second route,
  `studio_tool_route(id)`, imports the module and calls the function on the main thread. The `.zxp`
  is rebuilt once, and adding later tools needs no panel change.
- **Creator settings:** `enabled` added to `CreateRenderPlugin`.
- **Versioning:** the addon version is upstream's version plus a studio suffix. Rebasing on each
  ynput release is the cost; keeping the patch generic keeps that small, and it can be offered upstream.

**Studio addon: `territorystudiopipeline/ayon-launch-environment`** (decision D2, answered). It's
the studio's AYON addon for launch environments, and it's owned and changed separately from this
project. **This project makes no changes to it.** The items below are *suggested additions* for its
owners. They're kept generic (nothing render-queue-specific), so any rez-packaged tool can use them
the same way.

- **Suggested: rez environment in the launch.** A prelaunch hook that resolves the rez requests set
  for the app being launched and merges that environment into the launch environment. It may already
  do this, or plan to; see D3.
- **Suggested: plug-in paths from the environment.** `IPluginPaths` returning create (and load)
  paths for a host from `TS_AYON_CREATE_PATHS` (and `TS_AYON_LOAD_PATHS`) in the launch environment.
  Publish paths already work through `PYBLISHPLUGINPATH` with no addon change.
- **Suggested: settings, with studio and project overrides.**
  - the rez requests per app, e.g. `["ae_render_queue-2.1", "ts_qt_utils"]`;
  - optional per-package settings overrides: a mapping of environment variable to JSON written
    to a file at launch, e.g. `TS_COMP_TO_RQ_SETTINGS`;
  - a developer override: an extra rez packages path, or `TS_REZ_REQUEST_OVERRIDE` in the
    environment.

**If those suggestions aren't taken up:**

| Need | Fallback |
|---|---|
| rez environment in the launch | whatever mechanism already puts the AE rez resolve into AYON launches (D3); otherwise this blocks the AYON route |
| creator path registration | the ayon-aftereffects fork's `install()` registers paths from `TS_AYON_CREATE_PATHS` (about five more lines in the fork) |
| per-project tool settings | the rez package defaults, plus an optional project JSON file on disk named by `TS_COMP_TO_RQ_SETTINGS` (the same mechanism, set by hand) |
| render pool per project | an AYON project attribute (D7) |

### 4.3 Switching versions

| Who | How |
|---|---|
| Release | `rez release` v2.1.0, then change the request wherever the After Effects rez request is set (ayon-launch-environment settings, if the suggestion is taken up). It applies at the next After Effects launch. |
| One project | project override of the request (pin, or try a release candidate) |
| Rollback | set the request back; the previous package is still installed |
| Developer | point the override at a local `rez build --install` path |

An AYON bundle change is only needed when one of the two entry-point repos changes, which should
be rare.

**Decision D3:** does After Effects already start inside a rez resolve at the studio (for example
`ts_aftereffects`)? If it does, the prelaunch hook only adds our package to that request rather
than building the environment itself.

## 5. The creator that replaces AYON's

`RenderQueueCreator` lives in `integrations/ayon/creator.py`; the plug-in file in
`ayon_plugins/create/` only imports it.

**Identity**

- `identifier = "ae_render_queue"`, label "Render (Render Queue tool)".
- `product_base_type = product_type = "render"`, so AYON's After Effects publish chain still applies:
  - `CollectAERender`, `ValidateRenderQueue` and `CollectExistingFrames`;
  - `ValidateRenderedFiles`, review and integration.

  They select by product type, not by creator.
- `create_allow_context_change = True`.

**Instance data** (imprinted into the project with `stub.imprint`, as AYON's creator does)

```
members            [comp_id]
folderPath, task   the item's own context (section 6)
creator_attributes render_target = "frames", mark_for_review
ae_render_queue    {preset, frame_mode, use_comp_name, output_paths, settings_version}
publish_attributes ValidateInstanceInContext: active = False   (section 6.4)
```

**One instance per managed render queue item.** The instance is the record of that item's context
and settings, and it exists whether or not the item will be published.

- **The "Publish with AYON" tick in the tool is the instance's `active` flag.** Artists see the same
  tick in the Publisher.
- Nothing else needs to store per-item context; the render queue comment stays reserved for the
  Deadline job tag.
- **Decision D4:** keep this, or create instances only for ticked items and store the context
  elsewhere. That would mean fewer Publisher rows, at the cost of a second store.

**Methods**

- `create()` (Publisher > Create, for the selected comps): adds and configures render queue items
  with the defaults or the pre-create values (preset, frame mode, context), then imprints. It calls
  the same `services` code the window uses.
- `collect_instances()`: our identifier only.
- `update_instances()`: re-imprints. If the context or preset changed in the Publisher, it recomputes
  the output path through `services`.
- `remove_instances()`: removes the metadata, and optionally the render queue item.
- `get_dynamic_data()`: `{composition}` in product names, as AYON's creator does.

**Through the window.** The window doesn't imprint itself. It goes through a `CreateContext` and this
creator (`ctx.create` for new items, attribute changes plus `ctx.save_changes()` for existing ones).
That way the window and the Publisher run the same code.

**Retiring AYON's creator.** Set `enabled: false` (the fork setting) in the After Effects settings
of projects that use the tool. Existing `render` instances made by AYON's creator get a
`ProductConvertorPlugin` that offers to convert them (**decision D5**: needed? only if projects
already published with AYON's creator).

## 6. Context picker (sequence-level work, shot-level publishes)

### 6.1 In the window

- Each row gets **Context**: folder plus task, defaulting to the work file's context.
- **Picker:** a dialog built on `ayon_core.tools.utils` folder and task widgets, so it looks and
  filters like AYON's.
- **Scope:** by default the picker shows the work file's folder and the folders under it (a sequence
  and its shots). A setting allows any folder.
- **Bulk set:** setting the context on several selected rows works like the other columns.
- **Auto-match by comp name:** a settings list of regular expressions, for example
  `^(?P<folder>sh\d{3,4})` matches `sh010_comp_main` to the shot `sh010` under the current sequence.
  A **Match contexts** button applies it to the selected rows. An unmatched row keeps its context and
  shows a warning tag.
- **Task:** by default the task with the work file's task name on the target folder. If that task is
  missing, the row asks for one; it never guesses.

### 6.2 Output paths per item

`output_paths.build_output_path` (exists) already takes template data. Each row's template data
comes from its own context: `get_template_data_with_names(project, folder_path, task, "aftereffects")`
plus the Anatomy roots, cached per context.

With the default templates, a shot render from a sequence work file lands in **the shot's**
`_work/aftereffects/renders/<name>/v###/...`, as if it had been made in the shot. `{name}` and
`{version}` still come from the work file. Render scene copies follow the same rule.

**Decision D6:** render into the shot's work area (as above), or keep everything under the
sequence's work area and only publish to the shot.

### 6.3 Deadline

Job name and batch include the item's folder (e.g. `sq010/sh010 - comp_main_v012`). Pool, group and
the other defaults stay per project. The output directory is the item's own path, so nothing else
changes.

### 6.4 Publishing

AYON's collectors already read `folderPath` and `task` per instance, so each render integrates into
its shot's product. Three things need care:

1. **Validate Instance In Context** (After Effects, optional) fails any instance whose context isn't
   the work file's. Our creator sets it inactive on each instance, and **`ValidateRenderContext`**
   (ours) checks the rule we actually want:
   - the folder exists;
   - the task exists on it;
   - the folder is within the allowed scope.
2. **Frame range:** `ValidateSceneSettings` compares with the instance's folder attributes, but its
   timeline check is skipped by default (`skip_timelines_check = [".*"]`). Keep that skipped, or add
   a per-shot check later. Our frame-range collector (exists) publishes the rendered range.
3. **Product version:** the work file version is used for the product version. A shot product that
   already has v012 from another work file would clash (**risk R5**). This needs testing against the
   studio's "follow workfile version" setting before go-live.

## 7. Settings

| What | Where | Why |
|---|---|---|
| Defaults (presets, movie formats, templates, Deadline defaults, context rules) | `settings_defaults.json` in the rez package (exists) | versioned with the code that reads them |
| Studio and project overrides | studio addon settings, written to a JSON file at launch (`TS_COMP_TO_RQ_SETTINGS`, exists) | per-project overrides with history in AYON; no files to edit on disk |
| Render pool per project (was `sg_ae_render_pool`) | project attribute or a studio addon project setting (**decision D7**) | artists don't edit it |
| Per-user UI state (column widths, last Deadline choices) | QSettings, as now | unchanged |

## 8. Testing

- **Unit tests (pytest, no After Effects):**
  - settings, output paths and planner;
  - context auto-match and scope;
  - instance plan;
  - frame-range collector *(some exist)*.
- **JSX tests:** extend scene_fx_manager's `ae_mock` with the render queue (items, output modules,
  time span, status, `renderAsync`). Run the real `render_queue_ae.jsx` under Duktape. Check it stays
  ES3.
- **AYON tests (no After Effects):** a fake stub and a fake `CreateContext` for the creator; real
  pyblish discovery of the plug-ins (as already checked for the frame-range collector).
- **Architecture tests:**
  - the UI doesn't touch the host;
  - no `ayon_*` imports outside `integrations/ayon`;
  - no Qt imports in the core.
- **Manual checklist in After Effects with AYON:**
  - launch from AYON, and confirm the panel button opens the tool;
  - apply and render locally (work area);
  - submit to Deadline;
  - shot contexts from a sequence work file;
  - publish existing frames for two shots;
  - check versions and paths in AYON;
  - roll back to the previous package version and repeat a render.

## 9. Phases

| Phase | Deliverable | Done when |
|---|---|---|
| 0. Decisions and spikes | answers to D1–D7; spikes S1–S4 (section 10) | spike results recorded here |
| 1. Rez package skeleton | layout, `package.py`, CMake, move the existing modules, tests run, `rez build` works | `rez env ae_render_queue -- python -m pytest` passes |
| 2. After Effects host | JSX library, both transports, mock tests, local render monitor on the new host | queue snapshot, apply and render work in After Effects through `AfterFX.com` |
| 3. Services and UI port | session, planner, Deadline services; window on qtpy with no `sgtk` or `engine.adobe` | the tool works end to end outside AYON (`python -m ae_render_queue`) |
| 4. AYON integration | creator, context picker, per-item paths, publish plug-ins, `launch.show()` | the creator works from the Publisher with the Script Editor as the launcher |
| 5. Entry points | fork (panel and `enabled`); ayon-launch-environment changes as agreed with its owners (or the fallbacks in 4.2) | button opens the tool in a test bundle; version switching works |
| 6. Pilot | one project, AYON's render creator off, checklist run by an artist | sign-off |
| 7. Roll-out and clean-up | docs, convertor if needed, Toolkit-era code removed from `main` | |

Phases 2 and 3 don't depend on AYON, so they can run while the AYON-side decisions are made.

## 10. Risks and spikes

| | Risk | Spike / mitigation |
|---|---|---|
| S1 | `stub.run_jsx_file` from the Qt main thread: does it block the window during long batches, and can `renderAsync` with polling work through it? | Measure with a 50-item apply and a local render. If it blocks, run the call on a worker thread with the same local event loop the AfterFX.com runner uses. |
| S2 | Rez resolve from the AYON launcher's Python: is the rez API or the `rez` command available on artist machines? | Prototype the prelaunch hook; fall back to `rez env ... -- python -c "dump env"`. |
| S3 | Does a `.zxp` signed by the studio install and load on locked-down machines? | Build and sign once, install through the existing hook on a test machine. |
| S4 | `CreateContext` created from the window while the Publisher is open: stale instances? | The window refreshes its own context before each change; the Publisher needs Refresh. Document it, or emit an event the Publisher listens to. |
| R3 | `QtPy` from rez shadowing AYON's `qtpy` (rez paths come first on `PYTHONPATH`) | Weak requirement (`~QtPy`) not requested in the AYON resolve; `ensure_binding()` at launch. |
| R4 | AYON After Effects collection re-queues Done items (`getRenderInfo`) | Read the time span before (exists); the window treats re-queued copies as the same item (match by comp and output path). |
| R5 | Product version clashes when several work files publish to one shot | Test with the studio's versioning settings in phase 4; if needed, publish the next version instead of the work file version for shot contexts. |
| R6 | AYON folder paths don't mirror the disk layout the templates assume | Confirm before phase 4 (see the README's mapping assumptions). |

## 11. Decisions needed

| | Decision | Proposal |
|---|---|---|
| D1 | rez package name | `ae_render_queue` |
| D2 | studio addon: new repo or an existing one | **answered:** `ayon-launch-environment` (owned separately; suggestions only, section 4.2) |
| D3 | does After Effects already launch inside a rez resolve? | if yes, extend that request; if no, the studio addon builds it |
| D4 | one instance per managed item (tick = active), or only for ticked items | one per item |
| D5 | convert existing AYON `render` instances | only if projects already used AYON's creator |
| D6 | shot renders in the shot's work area, or the sequence's | the shot's (matches Toolkit-era paths) |
| D7 | where the render pool is set per project | studio addon project setting |
| D8 | keep a Toolkit launcher in v2 | no: v1.4.x stays on its tag for Toolkit projects |
