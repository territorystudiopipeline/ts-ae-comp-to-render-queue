# ts-ae-comp-to-render-queue

Adds After Effects comps to the render queue, applies the studio output templates, renders
locally or submits to Deadline 10 (through DeadlineConnect), and publishes the results with
headless CookBook (`cookbook-publish`) on the farm.

**Status: v2 in progress (AYON).** This branch is a rez package for AYON. The window runs on
QtPy and the session, with no Toolkit code left. It hasn't been run in a real After Effects yet.
Publishing moved from AYON's Publisher to headless CookBook (decision 0001 in the studio
knowledge, `knowledge/after-effects/`); the panel button (phase 5) is next. See
[the plan](docs/AYON_REZ_PLAN.md). Toolkit projects keep using `v1.4.x`, which
ts-config-default2 pins by git tag.

```bash
python -m ts_ae_comp_to_render_queue demo
```

runs the window on a demo project in memory, without After Effects (needs QtPy and a Qt binding).

![The window on the demo project](docs/images/demo_window.png)

*The demo project, with a dark stand-in style (ts_qt_utils not installed).*
Inside AYON, the panel button calls `ts_ae_comp_to_render_queue.integrations.ayon.launch.show()`.

## Rez package

The rez package is `ts_ae_comp_to_render_queue`; rez package names can't contain hyphens. Its
`commands()`:

- adds `{root}/src` to `PYTHONPATH`;
- sets `TS_AE_COMP_TO_RENDER_QUEUE_ROOT`;
- adds the panel button to `TS_AYON_AE_TOOLS`.

It weakly requires `cookbook`: the publish job runs `cookbook-publish` with this session's
environment, so CookBook must be in the After Effects resolve for publishing to work.

After Effects starts inside a rez resolve from the studio's `ayon-launch-environment` addon, so a
version is picked by changing that addon's After Effects request.

`QtPy` and `ts_qt_utils` are weak requirements: they're used when the resolve has them. Inside AYON,
`qtpy` comes from AYON's own Python.

```
package.py, CMakeLists.txt     rez package and RezBuild install
src/ts_ae_comp_to_render_queue/
  settings.py                  settings (+ settings_defaults.json)
  output_paths.py              render output paths from templates
  host/base.py                 the host contract: snapshot, render status, batches of operations
  host/memory.py               in-memory host (tests, demo, UI work without After Effects)
  host/aftereffects/           the After Effects host, its JSX library and the transports
  services/                    the session (all the window's actions), frame ranges, the apply planner,
                               render follower, frame counting, Deadline jobs and submission
  testing/demo_project.py      a demo project (sequence work file with shot comps)
  integrations/ayon/           the only code that imports AYON (launch, context, publish settings)
  ui/                          the window (main_window.py, layout.py, theme, icons), render and
                               Deadline monitors (Qt timers and threads), window.py (open/raise)
  cli.py                       ping / snapshot / selftest / demo
presets/                       output module presets (.aep)
resources/                     Qt Designer source for the window (not installed)
docs/AYON_REZ_PLAN.md          the plan for v2
tests/                         pytest; ae_mock/ is a mock After Effects for the JSX
```

Run the tests with `python -m pytest`. `tests/test_architecture.py` checks the layering:

- only `integrations/ayon` imports AYON;
- the core never imports Qt or Toolkit;
- `CMakeLists.txt` and `package.py` cover the layout.

The modules that still use Toolkit are listed in `LEGACY_TOOLKIT` in that file. The list can only
shrink.

## After Effects host

Everything that touches After Effects goes through a host (`host/base.py`). Services and the
window only exchange plain data with it:

- `snapshot()` returns the project and the render queue;
- `render_status()` is a cheap poll while rendering;
- `execute(ops)` runs a batch of operations as one undo group, with dialogs suppressed.

Render queue items are addressed by **locator** (`{"index", "compId"}`), never by live After
Effects objects. A locator still finds its item after others were removed, as long as the comp is
in the queue once.

`host/aftereffects/` runs one ES3 library, `jsx/render_queue_ae.jsx`, through a bootstrap that
passes the request in and the JSON answer out (`afterfx.py`). There are two transports:

| Transport | How | Used |
|---|---|---|
| `AyonStubTransport` | AYON's After Effects panel (`stub.run_jsx_file`) | inside AYON |
| `AfterFXComTransport` | `AfterFX.com -ro` | without the AYON panel; the manifest scripts |

Tests run the real bootstrap and library under Duktape against `tests/ae_mock`, a mock After
Effects. Its state is the in-memory host's format, and `tests/test_host_contract.py` runs the same
tests on both hosts. `tests/test_jsx.py` also checks the library stays ES3 (fully with `esprima`
installed) and runs `AfterFX.com` end to end with a fake executable. The JSX tests need `dukpy`.

### Checking a real After Effects

On a Windows machine with After Effects open (the package's `src` on `PYTHONPATH`, or in a rez
environment):

```bash
python -m ts_ae_comp_to_render_queue snapshot --ae-version 26.0
```

```bash
python -m ts_ae_comp_to_render_queue selftest --ae-version 26.0
```

- `ping` and `snapshot` only read.
- `selftest` checks the After Effects behaviour the package relies on (render queue status rules,
  the Time Span setting, duplicates, preset import). It works on a temporary comp that it removes
  again, and it runs in one undo group. Run it in an empty project to be safe.
- Use `--afterfx` to give the `AfterFX.com` path instead of `--ae-version`.
- `selftest` exits with 1 if any check fails; send the output along.

## Settings

`settings_defaults.json` holds the values from `ts-ae-comp-to-render-queue.yml` in ts-config-default2.
`settings.py` loads it and merges any JSON files listed in `TS_COMP_TO_RQ_SETTINGS`:

- the list is separated like `PATH`, and later files win;
- dictionaries merge, lists are replaced;
- a missing or broken override file raises an error instead of silently using the defaults.

`{package_root}` in a path replaces Toolkit's `{self}`.

| Setting | Default | Purpose |
|---|---|---|
| `afterfx_path` | empty | `AfterFX.com` used to run the manifest scripts. Empty finds it from the running After Effects version. |
| `afterfx_timeout` | 0 | Seconds to wait for each After Effects script run (0 means the default, 300). |

## Output paths

`output_paths.py` builds the render paths: three templates (movies, image sequences, the render
scene) that use `{render_root}`, plus a render root picked by AYON folder type. Renders always go to
the work file's context, next to the AYON work files:

| | Setting (`output_templates`) | Default |
|---|---|---|
| Render root | `render_root_profiles` | `{root[work]}/{project[name]}{folder[path]}/_work/{app}/renders`, i.e. the anatomy work directory plus `renders` |
| Render root without a folder | `project_render_root` | `{root[work]}/{project[name]}/artists/{user[name]}/aftereffects/renders` |
| `{name}` | | the task name, plus the work file's comment when it has one: `comp`, `comp_cleanup` |
| `{ae_comp_name}` | | the comp name: output files are always named after the comp |
| `{frame}` | `sequence_frame_token` | `[####]` (After Effects' sequence token) |

Output paths carry **no version**. The version is added when CookBook publishes: each product
takes the next AYON version (`follow_workfile_version` is off in the studio settings). The publish
file gives CookBook the comp name, with everything else its recipe and templates need. The work file name must still have a version
(`workfile_regex`), and its comment keeps renders of different work files apart.

For a shot comp `MainComp` in `/shots/sq010/sh010`, work file `sh010_comp_v007.aep` and the EXR
preset: `X:/<project>/shots/sq010/sh010/_work/aftereffects/renders/comp/MainComp/exr/MainComp.[####].exr`,
with the render scene at `.../comp/MainComp/exr/aep/MainComp.aep`.

Because there's no version, a new render of a comp writes over the last one. Submitting or
rendering is refused while a Deadline job of the same files is still queued or rendering (its last
known state, from the item's comment).

## Publishing with headless CookBook (in progress)

Publishing is always done on the farm. For each item ticked **Publish**:

1. When it's submitted (or rendered locally), a **publish file** is written next to its render
   scene: `.../aep/<comp>.publish.json`. It holds the project, folder path, task, product type,
   variant, review, output paths, frame range, the render scene (published with the render as the
   work file that made it), the artist's work file and their AYON user name.
2. A **`cookbook-publish` job** is submitted to Deadline: `cookbook-publish --project <project>
   --recipe graphics --collect <publish file> --strict --author <AYON user>`. After a farm render it
   waits for the render job (same Deadline batch); after a local render it's sent when the render
   ends. The job and recipe come from the `publish.cookbook` setting, the same job the Nuke Render
   Submitter sends.
3. On the Worker, CookBook's SceneAnalyzer reads the publish file and publishes the renders and the
   render scene with the `graphics` recipe.

The job gets this session's environment without AYON's own variables and folders (the Workers have
their own AYON login), and Deadline's Python API folders go in `TS_DEADLINE_API_PATH`.

- **Publish settings** are kept in the After Effects project, one metadata record per comp
  (`id` `ts_render_queue.publish`). AYON's After Effects host ignores them: they aren't AYON
  instances, and AYON's Publisher doesn't see them.
- **Product types** come from the project's `aftereffects/create/RenderCreator` settings
  (`product_type_items`: Graphics, Slap Comp, PreComp; the first is the default), as AYON's own
  creator offers them, plus `mark_for_review`.
- **Product names** in the window come from CookBook's `cookbook.product_name` with the host name
  `aftereffects`, so they match what the farm publish makes (`GFX_{Composition}_`,
  `SLAP_{folder[name]}_slap`, `PRC_{folder[name]}_{variant}`). Without CookBook in the resolve they
  aren't shown.
- **Publish context:** renders stay in the work file's context; each item publishes to the folder
  its comp name starts with (`publish.naming` setting). The default rule takes the longest leading
  part of the comp name, split at `_`, that names a Shot, Sequence, Asset or MasterAsset folder
  anywhere in the project: `sq010_sh010_comp` → `sq010_sh010`, `heroA_turntable` → `heroA`,
  `sq010_titles` → `sq010`. A name used by several folders is flagged, never guessed; no match keeps
  the work file's context. The task is the work file's task when the folder has it. Regex rules
  (`"match": "regex"`, a `folder` group) are available for other naming.
- **In the window** (shown only inside AYON): **Publish** (off by default, `publish.default_active`),
  **Product Type**, **Variant**, **Publish To** (click to pick any folder: shots, sequences, assets,
  master assets) and **Task** (the target folder's tasks). Picking a folder or task applies to all
  selected rows. **Apply** stores the settings and shows each row's product name; a problem (missing
  folder, same product twice) shows as a warning on the row. A row that publishes needs a folder and
  a task before it can be rendered.
- **Two items, one product** (e.g. two Slap Comps on one shot): refused; the item is left unticked.
- A publish job that fails to submit doesn't undo the render: the row says so, and the render can
  be published by hand with CookBook.

## Look (ts_qt_utils)

The window uses the studio `ts_qt_utils` package: `StyleLoader` (dark theme) plus
`ui/app_overrides.qss`, and `InfoTag` for the per-row status and the header summary. If
`ts_qt_utils` is missing, or QtPy resolves to a different Qt binding than the one already loaded
(mixing bindings crashes Qt), the window logs a warning and falls back to plain status labels.

## Log panel (ts_logger)

The **Log** panel under the Deadline settings shows the tool's messages (INFO and above) with
`ts_qt_utils`' `LoggerWidget`, and opens by itself on a warning or error. Right-click it to copy
the messages; double-click one for its details (tracebacks).

There's no log file by default. Set `log_to_file` to `true` (in `TS_COMP_TO_RQ_SETTINGS`) to also
write one under `X:/__pipeline/logging/<user>/ts_ae_comp_to_render_queue/`, named in the panel's
first line. If that folder can't be written, there's no file and the panel still works.

`logs.py` sets up `ts_logger` once per process. Without `ts_logger` or `ts_qt_utils` there's no
panel, and the tool logs through the host's handlers as before. `ts_logger` sets the root logger
to DEBUG; `logs.py` puts the host's level back.

## Table and local renders

- The table lists every render queue item, in queue order. Queued, needs-output and unqueued
  items are editable (Include mirrors the item's render flag). Done, stopped and failed items are
  read-only rows showing their output path, hidden unless **Show finished** is ticked.
  Rows that finish while the window is open stay visible.
- Right-click a finished row to **Re-queue** it (After Effects duplicates it as a queued copy)
  or **Open Output Folder**.
- **Render Locally** follows the render live (`ui/render_monitor.py` around `services/render_follower.py`): Waiting, then
  Rendering with frame progress for image sequences, then Done / Failed / Stopped with the time
  taken. The window is locked until the render ends; closing it just stops following (After
  Effects keeps rendering). Opening or refreshing the window during a render follows it too.
- Frame progress counts frames written since the render started (new files, or files whose
  modification time changed), listed on a worker thread. Movies show Rendering, then Done.

## Deadline jobs

Submissions and the job monitor both reach the Deadline Web Service through
`services/deadline/connection.py`, configured by these settings:

| Setting | Default | Meaning |
|---|---|---|
| `deadline_host` / `deadline_port` | `territory.render.sparkcloud.studio` / `4434` | Web Service address |
| `deadline_use_tls` | `true` | HTTPS (needs DeadlineConnect from Deadline 10.1+) |
| `deadline_ca_cert` | the studio's Web Service CA on the project share | CA certificate (.crt/.pem/.ca) for the Web Service; empty uses the system's trusted CAs. May use `{package_root}`, `$VAR` / `%VAR%` |
| `deadline_verify_tls` | `true` | Check the server certificate; switch off only to diagnose |
| `log_to_file` | `false` | Also write the Log panel's messages to a file under the studio logging folder |

The Web Service also needs a login. The tool uses CookBook's (`cookbook.deadline_credentials`): the
`deadline-webservice` credential in Windows Credential Manager, else the studio's shared credentials
file. CookBook must be in the After Effects rez resolve.

Set the CA path for a site in an override file listed in `TS_COMP_TO_RQ_SETTINGS`. A submission
error names the server it tried (`https://host:port`) next to Deadline's reply.

- After a successful submission each item is unqueued in the render queue (so Render Locally or
  Submit don't send it again) and its **Comment** gets `[Deadline <job id> <state>]`; any other
  comment text is kept. There's no extra save: the tag is stored at the next normal save (After
  Effects asks before closing a modified project).
- Tagged items are read-only farm rows. While the window is open, `ui/deadline_monitor.py`
  asks the Deadline Web Service about all unfinished jobs in one request every 20s, on a worker
  thread: Queued, On farm (tasks done / total, spinner), Suspended, Failed, Done, or Not found
  (job deleted). The tag's state is updated when it changes.
- Reopening the window rebuilds the farm rows from the comments (last known state straight away)
  and catches up in one request. Completed jobs are finished rows, hidden unless Show finished is
  ticked; **Clear Finished** removes them from the render queue too (failed ones stay).
- Right-click a farm row: **Re-queue** clears the tag and queues the item again; **Copy Deadline
  Job ID**. Ticking an item again by hand in After Effects makes it a normal editable row.

## Notes for developers

- The window never holds After Effects objects. Rows keep a row key; `AppDialog.row_item(row)` is
  the item's latest snapshot and `row_locator(row)` its locator. Every action goes through the
  session (`services/session.py`), which refreshes the snapshot afterwards.
- Widgets and the host are only used on the GUI thread. Worker threads run the session's `run_*`
  methods (render scene copies, manifests through `AfterFX.com`, Deadline), and log through
  `GuiThreadLogRelay`.
- Opening the window adds the comps selected in the Project panel. Comps that already have an item
  that can still be changed are skipped (one item per comp); a comp submitted to Deadline can be
  added again.
- Every dialog is parented to the window (`AppDialog.dialog_parent()`), never to `None`.
- Row status goes through `AppDialog.set_row_status(row, status, message, tooltip)`; the header
  summary and empty state update from it.
- `tests/test_window.py` drives the window headless (Qt offscreen) on the in-memory demo project.
