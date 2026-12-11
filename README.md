# Zero-PII Serverless Document Ingestion & Archival Pipeline

**Status: V4.4 Production Validated — Serverless ETL, Reactive Sheet State Machine, & Resumable Archive Crawler (Google Apps Script V8)**  
**Author:** Nandha Balaa Selvakumar

A domain-agnostic, zero-PII document crowdsourcing, sanitization, deduplication, and archival engine running entirely on serverless Google Workspace infrastructure (Apps Script V8 + Drive API v3). Built to ingest untrusted web snapshots (`.mhtml`) and `.pdf` uploads, strip personal identifiers and user annotations, render diagram-heavy documents reliably under strict serverless memory/timeout limits, manage approvals through a reactive spreadsheet state machine, and audit multi-megabyte legacy archives into `.xlsx` coverage workbooks.

---

## System Architecture

```mermaid
flowchart TD
    subgraph S1["1. Role-Separated Control Plane & Sources"]
        direction LR
        F1["Public Intake Form<br/>Anonymous .mhtml / .pdf"]
        F3["Legacy Backfill Form<br/>Maintainer Uploads"]
        F2["Cycle Rollover Form<br/>Maintainer Allowlist"]
        CRAWL["Legacy Archive Crawler<br/>6–20+ MB Multi-Section PDFs"]
    end

    subgraph S2["2. Zero-PII Sanitization & 3-Engine Rendering"]
        B["Ledger Scrubber<br/>Wipes Form Links & Raw Files"]
        C{"Format Router"}
        D["Hard Privacy Safety Lock<br/>Blocks Embedded PII / Marks"]
        E["MIME Parser & DOM Scrubber<br/>Parallel Signed-Asset Recovery"]
        F["Post-Scrub Safety Lock<br/>Fail-Safe Verification"]
        G["3-Engine Eager PDF Renderer<br/>HTML to PDF · Drive Doc · Native Blob"]

        B --> C
        C -->|".pdf"| D
        C -->|".mhtml"| E
        E --> F --> G
    end

    CHUNK["In-Memory pdf-lib Chunker<br/>~1.3 MB OCR Slices · 4-Min Auto-Resume"]

    subgraph S3["3. Deduplication & Reactive State Machine"]
        H["3-Tier Content Fingerprinter<br/>Block ID · Inline Item ID · SHA-256"]
        DB[("Master Sheet State Machine<br/>Reactive onEdit Approval Engine")]
        H --> DB
    end

    subgraph S4["4. Storage, Audits & Automation Outputs"]
        direction LR
        ARCH[("Deduplicated Drive Archive<br/>Standardized Anonymous PDFs")]
        XLSX["Gap Audit Exporter<br/>2-Tab .xlsx Coverage Matrix"]
        MAIL["Event-Driven Alert Engine<br/>HTML Moderation & Milestone Digests"]
        SYNC["Public Intake Auto-Sync<br/>Hides Done Slots & Live Diagnostics"]

        ARCH --> XLSX
    end

    F1 --> B
    F3 --> B
    CRAWL --> CHUNK
    D --> H
    G --> H
    CHUNK --> H
    F2 --> DB
    DB --> ARCH
    DB --> MAIL
    DB -.-> SYNC
```

- **Config-Driven Pipeline Core (`src/Code.gs`, `src/Config.example.gs`)**: Decouples all domain-specific schemas—DOM scrub selectors, PII regex rules, category catalogs, folder hierarchies, and header aliases—into an external `CONFIG` module kept outside version control, allowing rapid adaptation to upstream DOM or schema revisions without modifying engine code.
- **Zero-PII Ingestion & Sanitization (`loadAndPrepareUploadedFile`, `parseAndSanitizeMhtml`, `detectPiiOrPersonalData`)**: Accepts only single-file web snapshots (`.mhtml`/`.mht`) and native `.pdf` files while immediately rejecting bare `.html` saves and unsupported MIME types. Overwrites response-sheet URLs with `[Anonymized]`, strips configured identity nodes and user-marked columns from `.mhtml` DOM trees, recovers lazy-loaded signed image URLs concurrently (`UrlFetchApp.fetchAll`, `15` URLs/chunk), clones verified `.pdf` bytes under service-account ownership, and trashes all raw uploads.
- **3-Engine Eager PDF Renderer (`renderHtmlToPdfBlob`, `buildPdfViaDocumentAppFallback_`)**: Forces immediate byte materialization (`.getBytes()`) across three fallback stages—built-in HTML-to-PDF (`< 1.8 MB` threshold), Drive API v3 HTML-to-Doc conversion, and a native `DocumentApp` builder inserting decoded binary image blobs directly (`460 px` max width scaling)—eliminating silent conversion failures on diagram-dense files (`12–50+` embedded images).
- **Reactive Master Sheet State Machine (`Master` tab, `handleSheetEdit`, `syncIntakeFormWithSheet`)**: Uses Google Sheets as a live operational database backed by an `onEdit` trigger. Changing a single moderation cell (`Approved` / `Rejected`) automatically moves staged PDFs into standardized production folders, enforces clean naming, locks fingerprints in `All-Time History`, permanently trashes rejected staging files, and dynamically strips completed slots from the live intake form dropdown.
- **Event-Driven HTML Alert Engine (`sendPipelineNotification`)**: Dispatches structured HTML operational digests to authorized maintainers on cycle launches, unlisted/flagged uploads (with direct staging preview links), 100% cycle completion (triggering automatic intake lock), critical runtime errors, and bulk audit completions.
- **Resumable Legacy Crawler & `.xlsx` Gap Exporter (`runBulkArchiveCrawler_`, `extractFullPdfTextSmart_`, `generateGapAuditExcelReport`)**: Recursively scans multi-level legacy folders, dynamically loads `pdf-lib` (`v1.17.1`) in V8 to slice oversized PDFs (`> 1.8 MB`, validated up to `9+ MB`) into `~1.3 MB` OCR chunks with recursive half-chunk retry, auto-classifies and renames files, pauses cleanly at `4 min` with a self-deleting `60 s` continuation trigger, and exports a 2-tab `.xlsx` (`Missing Items` + `Coverage Matrix`) audit workbook.

---

## Engineering Catch Log (Production Bottlenecks & Privacy Hardening)

1. **Lazy PDF Blob Evaluation Bypassing Fallbacks & Corrupting Tracker State**
   - *Catch*: `Blob.getAs(MimeType.PDF)` in Apps Script evaluates lazily during `DriveApp.createFile()`. When a `12`-diagram `.mhtml` inflated Base64-inlined HTML past the `~1.8 MB` HTML-to-PDF ceiling, conversion threw *after* the `try/catch` fallback returned—leaving raw uploads unconverted while falsely flipping `Master` rows to `Verified` and locking their fingerprints.
   - *Fix*: Forced eager `.getBytes()` materialization inside a 3-Engine renderer (routing `> 1.8 MB` or failed payloads to a native `DocumentApp` binary `Blob` builder), stripped `loading="lazy"` attributes, normalized image MIME headers (`image/jpg` → `image/jpeg`), and enforced an explicit `{ ok: boolean }` Failed-Save Guard so unsuccessful writes never commit state or lock IDs.
2. **Unredacted Browser Print-to-PDF Privacy Leak (Two-Layer Safety Lock)**
   - *Catch*: Serverless Apps Script lacks stream-level PDF text redaction, and routing PDFs through Docs conversion corrupts equations, tables, and vector diagrams—meaning raw browser-printed `.pdf` files could pass structural checks while retaining embedded personal identifiers and user-marked response columns.
   - *Fix*: Deployed `detectPiiOrPersonalData()` as a hard pre-ingestion gate on native `.pdf` uploads (instantly rejecting and trashing files matching configured ID tokens, email patterns, participant headers, or marked-response markers) and as a post-scrub fail-safe on `.mhtml` outputs after DOM sanitization.
3. **Line-Anchored Regexes Dropping Table-Merged & ID-Free Documents**
   - *Catch*: Newline-only numeric regexes missed valid `12–15`-digit item IDs whenever Drive OCR merged table columns onto a single line, while clean ID-stripped PDF exports failed authenticity checks with blank fingerprints.
   - *Fix*: Replaced single-pattern extraction with a 3-tier fingerprinter (`Block ID` → inline `12–15`-digit ID with negative lookahead `(?![ \t]*:)` excluding option labels → deterministic 12-hex `SHA-256` body hash), paired with structural token validation and granular sub-reason rejection logging synced back to the intake UI.
4. **Expiring Signed Asset URLs, OCR Truncation on `6–9+ MB` PDFs, & 6-Min Serverless Timeout**
   - *Catch*: Un-scrolled `.mhtml` snapshots referenced lazy-loaded diagrams behind short-lived (`1 hr`) signed URLs; separately, Drive's PDF-to-Doc OCR silently truncated `6–9 MB` multi-section legacy booklets past `~2 MB` while full-archive indexing hit Apps Script's hard `6 min` execution cap.
   - *Fix*: Added chunked `UrlFetchApp.fetchAll()` parallel recovery (`15` concurrent fetches) prior to token expiry, integrated pure-JS `pdf-lib` (`v1.17.1`) with V8 shims to split PDFs into `~1.3 MB` in-memory page chunks (`4–20` pages/chunk, recursive half-chunk retry on dense pages), and built a log-backed resumable queue pausing safely at `4 min` via a self-deleting `60 s` trigger.
5. **Tightly Coupled Schema Rules Creating Fragility Under Upstream UI Drift**
   - *Catch*: Hardcoding DOM selectors, PII regex patterns, and category lists directly in pipeline logic forced code edits and re-audits whenever upstream document layouts changed, and prevented open-sourcing the engine cleanly.
   - *Fix*: Abstracted all selectors, regex guards, folder templates, and category mappings into a declarative `CONFIG` contract (`src/Config.example.gs`), isolating domain rules from ETL mechanics so upstream layout revisions require only a config update.

---

## Control Plane & Event-Driven Automation

| Subsystem | Access Model | Trigger / Mechanism | Operational Responsibility |
|---|---|---|---|
| **Public Intake Form** | Anonymous (email collection off) | `onFormSubmit` | Ingests `.mhtml`/`.pdf`, dynamically hides completed categories, displays live collection counter and auto-reject diagnostics |
| **Cycle Rollover Form** | Maintainer allowlist | `onFormSubmit` | Archives prior cycle state, initializes new collection slots in `Master`, re-opens intake form, dispatches launch alert |
| **Legacy Backfill Form** | Maintainer allowlist | `onFormSubmit` | Routes historical batch uploads through the same privacy lock and 3-tier deduplication pipeline |
| **Master Sheet State Machine** | Service account + maintainers | `onEdit` | One-click moderation (`Approved` / `Rejected`) moves staged PDFs, renames files, locks hashes, trashes rejects, re-syncs form |
| **HTML Email Alert Engine** | Maintainer distribution list | Event hooks | Sends actionable HTML alerts for flagged/unlisted items (with preview links), 100% cycle auto-close, errors, and `.xlsx` reports |

---

## Zero-PII Privacy Architecture

| Data Surface | Pipeline Behavior | Persisted State |
|---|---|---|
| **Intake Form Metadata** | Email collection disabled (`setCollectEmail(false)`); zero identity fields | No user identity collected |
| **Raw Upload Artifacts** | Converted to clean PDF (`.mhtml`) or byte-cloned (`.pdf`) under service account | Original uploader-owned file trashed immediately |
| **Form Response Ledger** | `scrubFormResponseRow()` overwrites Drive URLs and sensitive cells on submit | Replaced verbatim with `[Anonymized]` |
| **Embedded Document PII** | Config-driven DOM/CSS stripping (`.mhtml`); hard regex safety gate (`.pdf`) | Post-scrub fail-safe blocks any residual leak |
| **Published Archive Output** | Standardized naming (`<Category> - <Cycle> - <Batch>.pdf`) in structured Drive tree | Clean, deduplicated, anonymous PDFs only |

---

## Repository Structure

```text
.
├── src/
│   ├── Code.gs               # Core serverless ETL, privacy lock, 3-engine renderer, state machine, & crawler
│   └── Config.example.gs     # Domain-agnostic schema template (selectors, PII regexes, categories, alerts)
├── .gitignore                # Excludes private src/Config.gs and local clasp credentials
├── README.md
└── LICENSE
```

---

## Configuration & Quick-Start

### Prerequisites

- Google Workspace / Apps Script V8 project bound to a Google Sheet
- **Advanced Service Enabled**: `Drive API (v3)` (**Apps Script Editor → Services `+` → Drive API**)

### Deployment

```javascript
// src/Config.example.gs — copy to private src/Config.gs in Apps Script (never commit live config)
const PIPELINE_CONFIG = {
  alertEmail:            'maintainer@example.com',
  authorizedMaintainers: ['maintainer@example.com'],
  existingRootFolderId:  '', // Leave blank to auto-provision Archive + Staging + Audit folders
  pdfRenderer: {
    htmlByteLimit:       1.8 * 1024 * 1024,
    maxImageWidthPx:     460,
    fetchChunkSize:      15
  },
  crawler: {
    ocrChunkThreshold:   1.8 * 1024 * 1024,
    targetChunkBytes:    1.3 * 1024 * 1024,
    maxRuntimeMs:        4 * 60 * 1000,
    resumeDelayMs:       60 * 1000
  },
  privacyRules: {
    domStripSelectors:   ['.user-banner', '.private-metadata', '.user-selection-col'],
    piiRegexPatterns:    ['USER-\\d{6,10}', '[a-z0-9._%+-]+@[a-z0-9.-]+\\.[a-z]{2,}']
  },
  categories: [
    { group: 'Tier-1', code: 'CAT101', name: 'Category Alpha', aliases: ['Alpha', 'CAT-101'] }
  ]
};
```

1. **Bootstrap the workbook, 3-form control plane, and triggers (run once):**
   - Create a blank Google Sheet, open **Extensions → Apps Script**, add `src/Code.gs` and your private `src/Config.gs`, enable **Drive API (v3)**, and run `setupArchiveSystem()`.
   - Open the **Public Intake Form Editor** link from the generated `Form Links` tab once to attach a File Upload field on Page 3 (keep specific file-type restrictions **OFF** so both `.mhtml` and `.pdf` uploads pass through).
   - Run `authorizePermissions()` once to approve `UrlFetchApp`, `MailApp`, and `Drive` scopes.
2. **Operate live collection cycles:**
   - Launch new cycles via the **Cycle Rollover Form** and review flagged or unlisted uploads directly from the `Master` tab dropdown (with preview links sent via the HTML alert engine).
3. **Bulk-index & audit legacy archives (optional):**
   - Place legacy PDFs under `Archive / <Batch> / <Cycle>`.
   - Run **Archive Manager → 1. Preview Bulk Archive Index (Dry Run)** and inspect proposed moves, clean filenames, and chunk metrics in `Bulk Index Log`.
   - Run **Archive Manager → 2. Run Bulk Archive Index, Rearrange & Rename** (auto-resumes until complete and saves the 2-tab `.xlsx` Coverage Matrix & Gap Audit to `Archive_Audit_Reports`).

---

Serverless ETL & Zero-PII Document Archival Engine — Apache-2.0 — Nandha Balaa Selvakumar