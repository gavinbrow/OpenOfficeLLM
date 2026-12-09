# Plan — update-pipeline fixes, full bug sweep, and PowerPoint support

Status: APPROVED AS PLAN — implementation not started (plan-only deliverable)
Date: 2026-12-08
Target release: **0.2.0** — one combined release (fixes + PowerPoint)

Decisions recorded 2026-12-08:

- No immediate `launchctl kickstart` remediation — wait for the code fix.
- Fix **all 31 findings**, including implementing the snapshot/Revert-run safety net (B10).
- Ship everything as **one combined 0.2.0 release** (no intermediate 0.1.6).

Every finding below was verified against the actual code (and, for the update
bug, against the live install on this Mac).

---

## Part A — The persistent "update available" bug (root-caused)

### What is actually happening on this machine

| Fact                                      | Evidence                                                                                                       |
| ----------------------------------------- | -------------------------------------------------------------------------------------------------------------- |
| Running host process reports **0.1.3**    | `GET https://127.0.0.1:7320/api/health` → `{"version":"0.1.3","updateAvailable":true,"latestVersion":"0.1.4"}` |
| App bundle on disk is **0.1.4**           | `/Applications/OpenOfficeLLM.app/Contents/MacOS/version.txt` = `0.1.4`                                         |
| Old process respawned **before** the swap | process start `23:25:18`, new binary mtime `23:25:25`                                                          |
| Latest _published_ release is **0.1.4**   | `releases/latest` API; v0.1.5 workflow succeeded but created a **draft**, invisible to the feed                |

### A1. macOS: launchd `KeepAlive` race (the badge that never leaves)

`host/src/update.ts` (`MACOS_HELPER`) + `host/src/autostart.ts`:

1. `/api/update/apply` spawns the helper, SIGTERMs the host 1 s later.
2. LaunchAgent `KeepAlive=true` → **launchd instantly respawns the OLD binary** (helper is still in its 3 s sleep).
3. Helper wakes, `rsync`s 0.1.4 over the old bundle, re-signs, runs `open "$APP_DIR"`.
4. `open` sees the app "already running" (respawned 0.1.3) and just activates it. **The new binary never executes.**
5. 0.1.3 keeps reporting `updateAvailable: true` forever; re-clicking repeats the race.

Side effect: the stale process serves the _new_ web bundle from disk — mixed 0.1.3 API / 0.1.4 UI.

**Fix — rewrite `MACOS_HELPER`:**

```sh
launchctl bootout "gui/$(id -u)/com.openofficellm.host" 2>/dev/null || true   # before swap
# … unzip (ditto -x -k, see A6), rsync, codesign, xattr …
# verify version.txt actually changed; log failures to update-error.log
if [ -f "$HOME/Library/LaunchAgents/com.openofficellm.host.plist" ]; then
  launchctl bootstrap "gui/$(id -u)" "$HOME/Library/LaunchAgents/com.openofficellm.host.plist"
else
  open "$APP_DIR"
fi
# clean up staging dir (today ~140 MB is stranded per attempt)
```

Hardening: derive `APP_DIR` from the running bundle instead of hardcoding
`/Applications`; refuse `applyUpdate()` with a clear message when the host runs
from source (`node …/index.cjs`) — swapping /Applications cannot update a dev host.

**Immediate remediation — DEFERRED by decision (2026-12-08):**
`launchctl kickstart -k gui/$(id -u)/com.openofficellm.host` would run the 0.1.4
already on disk and clear the badge today, but the user chose to wait for the
code fix. The badge will persist until 0.2.0 is installed.

**How the broken install reaches 0.2.0:** the installed 0.1.3/0.1.4 updater
cannot be trusted to deliver it (that is the bug being fixed), so the first
hop must be the install script (`scripts/install-macos.sh`, which tears down
the LaunchAgent before replacing the app) or a manual DMG reinstall. Once
0.2.0 is running, subsequent in-app updates work. Release notes must say this.

### A2. Windows: the helper's 3-second wait never happens

`update.ts` `WINDOWS_HELPER`: `timeout /t 3 /nobreak` **refuses redirected
stdin** ("Input redirection is not supported") — the helper is spawned with
`stdio:'ignore'`, so the wait is ~0 s while the host SIGTERMs itself only after
1 s and shutdown can take longer (SSE close + MCP SIGKILL grace). `move /y`
then fails on the locked `host.exe` → "Failed to swap host.exe" → same
never-goes-away badge on Windows.

**Fix:** redirect-safe delay (`ping -n 4 127.0.0.1 >nul`) **plus a retry loop
that waits for the old binary to become unlockable** (or polls the host lock
file) before swapping; delete leftover `host.exe.old` after success.

### A3. Releases are never published

`release.yml` uses `draft: true`; nothing flips it. `releases/latest` (used by
both the updater and `install-macos.sh`) ignores drafts → v0.1.5 has never
shipped, and `main` is 4 commits past it (update-helper survival, Z.ai import,
Windows autostart, secrets cache fixes — none ever released).

**Fix:** `draft: false` (CI gate already runs before publish). Retire the
never-published 0.1.5 draft; everything ships in the combined **0.2.0**
release. Existing installs reach it via the install script / installer (their
in-app updater is the broken one being fixed — see A1).

### A4. Update UX is silent and inescapable

- `uiStore.tickUpdateCountdown`: `void applyUpdate().catch(() => {})` — discards
  `{ok:false,message}` and swallows errors. Banner vanishes, badge returns, no explanation.
- No skip/dismiss UI: `skipUpdate()` (client) and `/api/update/skip` (host) exist but are never called.
- After `{ok:true}` the host dies and the token rotates; the pane never polls
  health or reloads — left dead until manually reopened.
- Health is fetched **once** at App mount; nothing periodic re-checks it.

**Fix:** toast failures; add "Skip this version" + release-notes display;
after apply show a "restarting…" state, poll `/api/health` until the new
version answers, then reload the pane (fresh token).

### A5. Update-check logic bugs

- Fresh check ignores `skippedVersion` (cached path honors it) — `update.ts` ~L168.
- `compareVersions`: `Number(n)||0` mangles prereleases (`0.2.0-beta.2` compares _greater_ than `0.2.0`).
- `matchAsset`: `/win/i` matches "darwin" — substring-loose; match the exact artifact suffixes.

### A6. Packaging consistency

macOS helper uses `unzip` on a `ditto --sequesterRsrc` archive — the project's
own `install-macos.sh` documents that this drops resource forks and corrupts
signatures (the ad-hoc re-sign masks it). Use `ditto -x -k`.

---

## Part B — Bug sweep (28 verified findings, grouped by fix batch)

### Batch 1 — Data integrity & security (high)

| #   | Bug                                                                                                                                                                                                                                             | Location                                            | Fix                                                                                                                                                                                          |
| --- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| B1  | **Attachment download returns the whole 8 KB Buffer pool** for files <4 KB — corrupt downloads + adjacent-memory disclosure (can include fragments of other files read recently, e.g. secrets.dat)                                              | `server.ts` L936 `new Response(bytes.buffer)`       | Pass the Buffer view (`new Response(bytes.buffer)` → `new Response(new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength))` or the Buffer itself, as `static.ts` already does correctly) |
| B2  | **One bad numeric field wipes the entire live config** — `agenticStepCap: 0` (or any out-of-range value) fails zod → defaults used → imported providers, MCP servers+consent, agents, paired extensions all vanish until the file is hand-fixed | `config.ts` normalizeSettings + schema              | Clamp `contextTrimWarningTokens`/`agenticStepCap` in `normalizeSettings` like every other field                                                                                              |
| B3  | **Deleted API keys resurrect on every host start** — `syncKeysFromOpencode()` restores any key missing from the store; `deleteSecret` leaves no tombstone                                                                                       | `server.ts` L259, `opencode-import.ts`              | Tombstone deleted ids; sync skips them                                                                                                                                                       |
| B4  | **macOS fallback encryption key derived from hostname** — DHCP/Bonjour rename (`Name` → `Name-2`) makes every stored key undecryptable; all providers silently show "no key"                                                                    | `secrets.ts` L80–90                                 | Generate a random fallback key once, persist 0600 next to the store; migrate existing blobs when possible                                                                                    |
| B5  | **TLS leaf renewal writes the private key world-readable** (no mode/chmod, unlike `writeMaterial`)                                                                                                                                              | `tls.ts` L236–237                                   | 0600 + explicit chmod on renewal writes                                                                                                                                                      |
| B6  | **Google/Gemini tool results keyed by random call id, not function name** — Gemini correlates by name; agentic loops break on round 2                                                                                                           | `google.ts` L262                                    | `name: m.toolName ?? m.toolCallId`                                                                                                                                                           |
| B7  | **Discovery silently replaces the user-configured Ollama adapter every 60 s** with a default-URL instance when local Ollama answers                                                                                                             | `discovery.ts` probes + `registry.ts` replace-by-id | Don't re-register an existing id (or build the probe with the configured base URL)                                                                                                           |
| B8  | **opencode provider: event stream opened after the prompt** (leading events lost, possible hang) + session filter lets foreign `sessionId`-only events through                                                                                  | `opencode.ts` L127–182, 233                         | Open stream first; exact session match on either field                                                                                                                                       |

### Batch 2 — Edit safety (high)

| #   | Bug                                                                                                                                                                                                                                                                                             | Location                                      | Fix                                                                                                                             |
| --- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------- |
| B9  | **Rejected edit batch still commits earlier edits** — `Word.run`/`Excel.run` flush queued commands when the callback resolves, so early `return {ok:false}` doesn't roll back; Excel's mid-batch `sync()` (formula clobber check) commits prior edits explicitly. Retry then doubles insertions | `word.ts` applyEdits, `excel.ts` L227         | Two-pass validate-then-apply (resolve all targets before queuing mutations); PowerPoint adapter gets this right from day one    |
| B10 | **"Snapshot before run / Revert run" is advertised but doesn't exist** — ModeToggle hint + confirm dialog + system prompt promise it; `snapshot()/restore()` have zero production callers; agentic edits are separate undo records, so even Ctrl+Z can't revert a run in one step               | `ModeToggle.tsx`, `prompt.ts`, `chatStore.ts` | Implement snapshot-before-run + "Revert run" wired to `adapter.restore()` (decision: implement vs. reword — see Open questions) |
| B11 | **Excel sampling duplicates rows** (head is 61 rows; head/tail overlap on wide sheets), sentinel row fed to schema, formula addresses range-relative instead of sheet-relative                                                                                                                  | `excel.ts` L129–172                           | Clamp head, drop sentinel from schema, offset addresses by range origin                                                         |
| B12 | **Unbounded paragraph-range allocation** — hallucinated `to: 100000000` freezes the pane                                                                                                                                                                                                        | `tools.ts` L544–556                           | Bound the range before allocating                                                                                               |

### Batch 3 — Chat-loop robustness (medium)

| #   | Bug                                                                                                                                                | Location                                            | Fix                                                                                    |
| --- | -------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------- | -------------------------------------------------------------------------------------- |
| B13 | Switching/deleting chats mid-stream leaves the agent loop **executing tools against the live document with no transcript**; `streaming` stuck true | `chatStore.ts` selectChat/deleteChat                | Abort the stream + bump generation on switch/delete (or block while streaming)         |
| B14 | Double-send race: `streaming` guard checked before `await gatherContext()`, set after                                                              | `chatStore.ts` send                                 | Set `streaming:true` synchronously before first await                                  |
| B15 | **Full history re-serialized to localStorage on every streamed token**; unbounded growth; quota failure silently drops persistence                 | `chatStore.ts` persist path, `persist.ts`           | Debounce persistence (round end + idle), prune old conversations, toast quota failures |
| B16 | **Service-down recovery never reloads models/settings/update state** — pane shows "No models found" after the host returns                         | `App.tsx` bootstrap effect, `ServiceDownScreen.tsx` | Re-run bootstrap loads when serviceDown flips false                                    |
| B17 | SettingsPanel snapshots settings once at mount; Save can overwrite fresh host settings with a stale draft                                          | `SettingsPanel.tsx` L60                             | Re-sync draft when settings load / panel opens                                         |
| B18 | MCP sync race: stopping a `starting` server still lets the in-flight start assign the client → orphaned child process                              | `mcp/registry.ts`                                   | Generation token / cancel flag checked before assignment                               |

### Batch 4 — Minor (low, quick fixes)

- B19: ChatPanel/Composer drop uploads run concurrently despite "sequential" comment — serialize.
- B20: ChatPanel scroll listener cleanup never runs on unmount — fix ref-callback cleanup.
- B21: Extension color-scheme listener leak (StrictMode doubles it) — return cleanup.
- B22: "Drop context" orphans host attachments; `adoptDocument` keeps previous tab's proposals — call deleteAttachment/discardAll.
- B23: `getMeta(meta.id)!` non-null assertion can crash a request mid-upload — guard.
- B24: Countdown pill and toasts overlap (both `fixed bottom-3 right-3 z-50`) — offset one.
- B25: `skills/loader.ts` `VALID_SCOPES` omits `'page'` — browser skills with that scope silently rejected.
- B26: `ContextChips.tsx` L81 binary ternary writes scope changes into Word's slot for any non-Excel host — key by actual host (becomes a real data bug with PowerPoint).
- B27: "outside Word or Excel" copy in chatStore — generalize.
- B28: `ensureConversation` mutates zustand state outside `set` — route through set.

### Batch 5 — Test suite & CI (red today: 37 failures)

- B29: **Node's experimental `localStorage` getter shadows jsdom's** (36 UI test failures; Node ≥22 current/26; verified: descriptor is a configurable getter, warning "…--localstorage-file was not provided"). Fix: bind `globalThis.localStorage/sessionStorage` from `window` in `packages/ui/src/test/setup.ts`.
- B30: `autostart-command.test.ts` platform-dependent (`path.basename`/`resolve` don't recognize `C:\…` on macOS). Fix: `autostartCommand()` is a Windows command builder — use `path.win32` explicitly; align test.
- B31: CI hardening (TODO P7.31): add `format:check` + build step to `ci.yml`.

---

## Part C — Full PowerPoint support

### Architecture fit

The repo was designed for this: `packages/ui` is host-agnostic; each shell
supplies a `Shell` + `HostAdapter`. PowerPoint becomes the fourth `HostKind`
and third Office surface — one new adapter, one new tool pack, and a set of
exhaustive maps that must grow. The .pptx **attachment** extractor already
exists, so attached decks keep working. PowerPoint is installed on this Mac
(`com.microsoft.Powerpoint` container present) → live smoke test is feasible.

### Capability matrix (API reality check, Microsoft Learn, Dec 2026)

Mac support: PowerPointApi 1.4 → Office 16.62+, 1.6 → 16.90+, 1.8 → 16.96+,
1.10 → 16.105+ (current Mac Office qualifies).

**Will implement:**

- **Read:** selected text / selected slides / current slide / whole deck (all shape text incl. tables), deck outline (slide titles), free-text search.
- **Write:** replace selection; set shape text; add slides (layout choice); delete slides; **duplicate slide** (1.10 export + 1.2 insert); text boxes, geometric shapes, lines, pictures (base64), tables (1.8/1.9); font + paragraph formatting (bold/italic/underline/strike/super/sub/caps/color/size/font, alignment, bullets, indent, spacing); hyperlinks on text/shapes; slide background (solid/gradient/pattern/picture, 1.10); alt text (1.10); shape move/resize/rotate/visibility; slide size.
- **Modes:** Propose / Direct / Agentic work unchanged (proposals stage the same `Edit` objects).
- **Gating:** runtime `isSetSupported('PowerPointApi', …)` decides which tools are advertised (same pattern as Word's guards). Older Office gets a reduced but working pane.
- **Stretch:** slide/shape renders (`getImageAsBase64`) as vision context.

**Not exposed by Office.js — documented limitations, not faked:**

- Speaker notes (open request office-js#3269) — no API.
- Slide reordering — no move API (export/delete/reinsert is destructive; excluded).
- Animations, transitions, master/layout editing, comments.
- No OOXML access → snapshot/restore is text+geometry level, best-effort (ADR).

### C1. Protocol — `packages/shared`

- `HostKind` += `'powerpoint'`; `ContextScope` += `'slide' | 'presentation'`.
- New `Edit` kinds: `setShapeText`, `addSlide`, `deleteSlides`, `duplicateSlide`, `addTextBox`, `addShape`, `addImage`, `addTable`, `formatSlideText`, `deleteShape`, `setSlideBackground`, `setAltText`, `addSlideHyperlink`; reuse `replaceAll` (deck-wide, adapter-implemented).
- `SlideTextTarget` (selection/slide/shape/search) + `SlideTextFormatting` (the subset PowerPoint supports — no Word styles/highlight).
- Settings records grow `powerpoint` (default mode `propose`, context `slide`).

### C2. Host — `packages/host`

- `manifest.ts`: `<Host Name="Presentation"/>` + `hostBlock('Presentation')` ribbon (TabHome; shared ids). No top-level Requirements (existing rationale).
- `register.ts`: `DARWIN_OFFICE_APPS` += `'com.microsoft.Powerpoint'` → third wef folder; error/install copy updated. Windows WEF already host-agnostic.
- `config.ts`: zod per-host objects + scope enum; **v4 migration** fills new keys.
- `prompt.ts`: appName map, `POWERPOINT_EDITING_NOTES` (addressing vocabulary + honest limits), `describeScope` slide/presentation, "Presentation structure" outline.
- `server.ts`: `isHostKind`, skill schema enum + `.max(4)`, scope enum.
- `skills/loader.ts`: HOST_KINDS + VALID_SCOPES (fixes B25).
- `skills/builtin.ts`: PowerPoint pack — `outline-deck`, `rewrite-slide`, `tighten-bullets`, `summarize-deck`, `proofread-deck`.

### C3. Office shell — `packages/addin`

- `bootstrap.ts`: detect powerpoint/presentation; `factory.ts`: three-way dispatch.
- **`powerpoint.ts` (new)** — `PowerPointAdapter implements HostAdapter`:
  - `getContext`: one `PowerPoint.run` per read; selection via 1.6 APIs w/ Common-API fallback; slide = all shape text incl. tables; deck = numbered slides with Word-style char limit + truncation note; outline = titles.
  - `applyEdits`: single batch = one Ctrl+Z; **validate-then-apply** (B9 lesson).
  - `snapshot/restore`: per-slide text + geometry/format capture, best-effort restore.
  - `search`: locations like `slide 3, shape 2`; `readFormatting`: font/paragraph report.
  - Table shapes via `shape.table` (textFrame on tables throws — office-js#6906); requirement guards per op.
- `tools.ts`: read pack (`read_selection`, `read_slide`, `read_presentation`, `search_document`) + ~13 write tools; catalog/dispatch/isWriteTool extended; `stageOrApply` unchanged.
- `powerpointFormat.ts` (new): pure vocabulary module mirroring `wordFormat.ts`.

### C4. UI — `packages/ui`

- `SCOPES_FOR_HOST.powerpoint = ['none','selection','slide','presentation']`; scope labels "Current slide"/"Whole deck".
- EmptyState suggestions + tagline; SettingsPanel PowerPoint rows + skill-form checkbox; "Follow Office" theme copy.
- B26/B27 fixes land here.

### C5. Tests

- `installPowerPointMock` in mockOffice.ts; `powerpoint.test.ts` mirroring word/excel (reads, batch, refusal, snapshot, search, gating).
- tools catalog tests; host prompt/config-migration/register-darwin/manifest tests; UI settings-totality + chips tests.

### C6. Docs

- README (three hosts, install steps, limitations), PLAN.md §8 + TODO.md (PowerPoint out of "deferred"), DECISIONS.md new ADR (snapshot strategy, gating, limits).

---

## Part D — Execution order (single combined 0.2.0 release)

1. **Phase 1 — update pipeline** (A1–A6) + **test/CI fixes** (B29–B31). Unblocks CI; makes updates work on both platforms.
2. **Phase 2 — integrity/security + edit-safety batches** (B1–B12, including the snapshot/Revert-run implementation for B10) and robustness/minor batches (B13–B28). Each with a regression test where testable.
3. **Phase 3 — PowerPoint** (C1–C6), dependency order shared → host → addin → ui → tests → docs. Gate: `typecheck && lint && test && build:all`, then live smoke in PowerPoint on this Mac (sideload, read deck, propose, agentic run, Ctrl+Z, Revert run).
4. **Phase 4 — release 0.2.0**: version bump (drift-guard keeps HOST_VERSION in sync), `draft:false` workflow fix, tag, publish. Release notes must tell existing users to reinstall via `install-macos.sh` / the installer for this one hop (their installed updater is the broken one). Verify the update feed end-to-end afterwards.

Windows-only paths (installer, Windows helper) get code review + unit tests
here; flag for a Windows smoke pass — they cannot be executed on this Mac.

## Decisions (resolved 2026-12-08)

1. **B10 (snapshot/revert):** implement the safety net — snapshot before each agentic/direct run, "Revert run" wired to `adapter.restore()`, for Word, Excel, and PowerPoint.
2. **Release strategy:** one combined **0.2.0** release; no intermediate fix release.
3. **Scope:** all 31 findings get fixed.
4. **Immediate remediation:** declined — no `launchctl kickstart`; the badge stays until 0.2.0 is installed.
5. **PowerPoint limitations** (no speaker notes / reorder / animations — API-imposed): documented as limitations in README + ADR.

---

## Implementation status

_Last updated 2026-12-09._

- **Wave 1 — complete.** All Part A update-pipeline items (A1–A6) and the
  Part B test/CI fixes landed, plus the update-pipeline regression tests.
- **Wave 2 — complete.** All Part B integrity/security and edit-safety items
  (B1–B12, including the shared protocol and host layer for PowerPoint) and the
  robustness/minor batches (B13–B28). The snapshot/Revert-run safety net is
  live for Word, Excel and PowerPoint.
- **Wave 3 — in progress.** C3–C6: the Office shell/`PowerPointAdapter` and
  tool pack (C3), the UI layer (C4), tests (C5) and docs (C6). C1 and C2 —
  `packages/shared` protocol and `packages/host` — are done and committed.
- **Release.** 0.2.0 ships with `draft:false`. Because the currently installed
  updater is the broken one, the first hop for existing installs must go
  through `scripts/install-macos.sh` (macOS) or the Windows installer; the
  release notes say so explicitly. See Part D, Phase 4.
- **Follow-up — capability corrections (2026-12-09).** Verified against
  `@types/office-js` that the plan's "no reorder API" assumption was wrong:
  `Slide.moveTo` exists at PowerPointApi 1.8 and `PageSetup.slideWidth` /
  `slideHeight` at 1.10. Added `moveSlide`, `setSlideSize` and
  `setTableCellText` (protocol, adapter, tools, previews, snapshot-order
  restore, tests) and the `move_slide`, `set_slide_size`, `set_table_cell_text`
  tools. Also trimmed the six genuinely unsettable `SlideTextFormatting` fields
  (bullet character, line spacing, space before/after, left/right indent) and
  the gradient stops/angle from the protocol, since `ParagraphFormat` exposes
  only alignment and indent level and `setGradientFill` only chooses a type.
  The plan's Part C capability matrix is superseded on those points.
