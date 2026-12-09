# Architecture Decision Records

A lightweight log of the decisions that shape OpenOfficeLLM and the rationale
behind them. Numbered ADRs; one section per decision. Append-only — supersede
don't delete.

---

## ADR-001 — Loopback origin as the add-in host (the LNA escape hatch)

**Date:** 2026-08-16
**Status:** Accepted. Verified by the Phase 0 spike — GATE 0 passed for Word
**and** Excel on Office WebView2 151 (2026-08-17); see
[`SPIKE-LNA.md`](SPIKE-LNA.md). The architecture stands on the
loopback→loopback exemption; if it ever fails inside a future WebView2, the
project pivots to a cloud-only add-in.

**Context.** Chromium 142+ enforces Local Network Access (LNA): an HTTPS page
served from a public origin cannot call `http://127.0.0.1`. Office embeds
add-ins in iframes without the `local-network-access` permissions policy, so
Chrome cannot even prompt — the request just fails. There is no consumer-
viable opt-out (the enterprise
`LocalNetworkAccessRestrictionsTemporaryOptOut` policy is unacceptable for a
consumer install). Microsoft has it in backlog with no timeline
([#6281](https://github.com/OfficeDev/office-js/issues/6281),
[#6366](https://github.com/OfficeDev/office-js/issues/6366)).

**Decision.** Serve the task pane HTML from `https://127.0.0.1:7317` via a
local host service. Loopback→loopback requests are exempt from LNA, so the
pane's calls to Ollama/LM Studio/llama.cpp succeed without any opt-out. As a
side effect, the host service becomes the natural broker for every model
call — solving CORS, mixed content, and API-key storage. Keys live in
Windows DPAPI and never enter the webview.

**Consequences.**

- A local service must be running for the add-in to work at all → autostart at
  logon, plus a recovery screen in the pane (`ServiceDownScreen`).
- The manifest's `<SourceLocation>` is hardcoded to a loopback origin;
  port conflicts handled by templating the port at install time.
- A self-signed CA must be trusted in `Cert:\CurrentUser\Root` — no admin
  required, but Windows always shows an unavoidable Security Warning dialog.
- Distribution is **not** AppSource — it's an open-source installer.

---

## ADR-002 — XML manifest, not unified JSON manifest

**Date:** 2026-08-16
**Status:** Accepted.

**Context.** The unified (JSON) manifest format reached GA for Word/Excel in
July 2026, but the unified format is **not supported for local / shared-folder
deployment** — the exact distribution path for a sideloaded, locally-hosted
add-in. The XML format is supported for both AppSource and sideloading.

**Decision.** Ship an XML manifest, **generated at runtime** by
`packages/host/src/manifest.ts` and written to
`%APPDATA%\OpenOfficeLLM\manifest\openofficellm.xml`. One manifest
covers both Word (`<Host Name="Document"/>`) and Excel
(`<Host Name="Workbook"/>`).

**Consequences.**

- Verbose XML to maintain, but tooling (`office-addin-manifest validate`) is
  mature.
- Validator errors must be treated as load-blocking — the Phase 0 spike
  found that a `<Version>` below `1.0.0.0` is silently discarded by Office
  with no diagnostic anywhere; only the validator catches it.

---

## ADR-003 — Trusted catalog as the primary registration path

**Date:** 2026-08-16
**Status:** **Superseded by ADR-004** (2026-08-17). The trusted-catalog path
was ruled out on Office 16.0.20228.20190 — see
[`SPIKE-LNA.md`](SPIKE-LNA.md), Result 4. This ADR is
retained for provenance.

**Context.** The original plan called for `HKCU\...\WEF\Developer\<path>`
registration as primary, with the trusted-catalog approach as a fallback. The
spike showed `WEF\Developer` registration is **not durable across Word
restarts**: Office reads the manifest once (when the registry value or
manifest mtime changes), caches it, but never generates a `Wef\AppCommands`
entry, so the ribbon button disappears on the next launch.

**Decision (original).** Make the trusted catalog the primary registration:
`HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{GUID}` with
`Id`, `Url`, `Flags=dword:00000001`. Demote `WEF\Developer` to a
developer-convenience fallback.

**Why it was superseded.** A correctly registered catalog against a working
`\\localhost\C$` UNC (no `New-SmbShare`, no elevation) produced no "Shared
Folder" tab: Office 16.0.20228.20190 replaced the classic add-ins dialog with
the new **Apps** store UI, which does not surface trusted catalogs at all.
The admin/share question that was blocking this path is moot — the whole path
is. ADR-004 records what ships instead.

---

## ADR-004 — `WEF\Developer` registration, one click per session

**Date:** 2026-08-17
**Status:** Accepted. This is what ships today, by elimination rather than
preference.

**Context.** ADR-003's trusted-catalog path is gone on the current Office
build (see SPIKE-LNA Result 4). The remaining options for a non-admin
individual user are `WEF\Developer` sideloading or an AppSource submission.

**Decision.** Ship `WEF\Developer` registration
(`HKCU\Software\Microsoft\Office\16.0\WEF\Developer\<manifestPath>`,
implemented in [`packages/host/src/register.ts`](../packages/host/src/register.ts)).
It is session-scoped by design: Office records the developer path with
`Providers\<hash>\UniqueId = developer` and never writes the `AppStates`
subkey that store-installed add-ins get, so the add-in must be opened from
**Add-ins → Developer Add-ins** once per Word/Excel/PowerPoint session.

**Consequences.**

- One click per session from Home → Add-ins → OpenOfficeLLM. Zero install
  cost, ships today, but is not the "seamless" bar the project originally set.
- `--install` is idempotent and doubles as `--repair`.
- The durable-install product decision is **resolved: accept one click per
  session.** AppSource is incompatible with the loopback-origin architecture
  (see the deferred-to-v2+ table in [TODO.md](TODO.md)); the installer wraps
  `WEF\Developer` sideloading and re-provisions on every upgrade via the
  idempotent `--install` command. P0.19 is closed.

---

## ADR-005 — PowerPoint support strategy

**Date:** 2026-12-09
**Status:** Accepted. Ships in 0.2.0 as the third Office host.

**Context.** PowerPoint was deferred from v1 because it is the weakest of the
three Office.js surfaces: a shallower object model than Word's, no OOXML access,
and several features people expect from a "deck assistant" simply absent from
the API. The alternative was to skip it, or to fake the missing pieces with
destructive workarounds (delete-and-reinsert for reordering, screenshots
presented as snapshots). Deferring was a scope decision, not a judgement that
the host could not be done well within its real limits.

**Decision.** PowerPoint becomes a first-class host on the same architecture as
Word and Excel — one `HostAdapter`, one tool pack, one `HostKind` — with the
following rules:

1. **Capability gating, not version checks.** The adapter calls
   `isSetSupported('PowerPointApi', '<version>')` at runtime to decide which
   tools it advertises, matching the guards Word already uses. A user on an
   older Microsoft 365 build gets a reduced but working pane; nothing that
   requires 1.10 (background fills, alt text, slide export) is offered as a
   button that will throw. The host prompt describes only what the current
   build supports.
2. **Zero-based addressing.** Slide and shape indices are zero-based
   everywhere — protocol, read tools and write tools — the same convention as
   Word paragraph indices. The model reads the numbers it will write back.
   Shape indices are z-order positions, not names, because shape names are
   neither stable nor unique. The UI's proposal previews translate to the
   one-based numbers a person sees in PowerPoint's slide pane; the protocol
   does not.
3. **Validate, then apply, in one batch.** Every batch resolves all targets
   (slide exists, shape exists and has a text frame, table shapes use
   `shape.table`) before queueing any mutation, then applies in a single
   `PowerPoint.run` so one Ctrl+Z reverts the whole change. This is the same
   lesson as the Word/Excel bug where an early `return { ok: false }` still
   flushed mutations queued before the rejection.
4. **Snapshot/restore fidelity is per host and stated honestly.** Word captures
   the document body as OOXML; Excel captures the values and formulas of the
   touched sheets; PowerPoint captures per-slide text plus shape geometry and
   formatting and the deck's slide order (restored with `Slide.moveTo`), because
   there is no OOXML access. PowerPoint's "Revert run" is
   a best-effort safety net, not a document-level undo. The README and the
   host prompt say so, and PowerPoint's own undo remains the authority for the
   last change.
5. **API-imposed limitations are documented, never faked.** Office.js exposes
   no speaker notes (office-js#3269), no animations or
   transitions, no master/layout editing, and no PowerPoint comments. The
   assistant tells the user it cannot do these; nothing is faked.
6. **`duplicateSlide` is an export plus insert.** The only non-destructive way
   to copy a slide with the current API is to export it (PowerPointApi 1.10)
   and insert the result (1.2). The inserted copy is a real, editable slide;
   fidelity is whatever the export preserves, and the tool description says
   so.

**Consequences.**

- PowerPoint joins the same settings records (`defaultMode`, `defaultContext`),
  the same proposal/revert machinery and the same skill host filter. New hosts
  now cost one adapter and one tool pack, not a UI fork.
- Older Office builds degrade gracefully but not identically; support answers
  must name the PowerPointApi requirement when a tool is missing.
- Revert fidelity is genuinely lower on this host, and that is a permanent
  property of Office.js rather than a bug to schedule.
- The XML manifest declares a third host (`<Host Name="Presentation"/>`) and
  macOS provisioning copies it to a third `wef` folder; Windows registration
  was already host-agnostic.

**Correction (2026-12-09, after the plan was written).** The plan's capability
matrix assumed there was no slide-move API and did not model slide size, so an
earlier draft of this ADR listed reordering as impossible. Verified against the
TypeScript declarations in `@types/office-js`: `PowerPoint.Slide.moveTo(index)`
exists at **PowerPointApi 1.8** (zero-based final position) and
`PowerPoint.PageSetup.slideWidth` / `slideHeight` (points) exist at **1.10**.
Both are now implemented as `moveSlide` and `setSlideSize`. The remaining
no-API list above is what actually has no API.
