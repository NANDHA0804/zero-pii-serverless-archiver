/**
 * Pipeline Configuration Template (src/Config.example.gs)
 *
 * Copy this file to a private `src/Config.gs` in your Google Apps Script project
 * and customize all selectors, regex guards, and categories for your domain.
 * Never commit your private `src/Config.gs` to version control.
 */
const PIPELINE_CONFIG = {
  // Deployment & Access Control
  alertEmail: 'maintainer@example.com',
  authorizedMaintainers: ['maintainer@example.com'],
  existingRootFolderId: '', // Leave blank to auto-provision Archive + Staging + Audit folders

  // Branding & Folder Hierarchy
  appTitle: 'Zero-PII Document Archive',
  rootFolderName: 'Archive',
  stagingFolderName: 'Archive_Review_Staging',
  auditReportsFolderName: 'Archive_Audit_Reports',
  defaultBatch: '2026-Q1',
  defaultCycle: 'Cycle 1',
  cycles: ['Cycle 1', 'Cycle 2', 'Final Cycle'],
  multiVariantCycleKeyword: 'final',
  groups: ['Tier-1', 'Tier-2', 'Tier-3'],
  defaultUnlistedGroup: 'Tier-3',
  skipActiveCycleOnBulkScan: true,

  // 3-Engine PDF Renderer & Parallel Asset Recovery
  pdfRenderer: {
    htmlByteLimit: 1.8 * 1024 * 1024,
    maxImageWidthPx: 460,
    fetchChunkSize: 15
  },

  // Bulk Legacy Crawler & pdf-lib Auto-Chunker
  crawler: {
    ocrChunkThresholdBytes: 1.8 * 1024 * 1024,
    targetChunkSizeMb: 1.3,
    minPagesPerChunk: 4,
    maxPagesPerChunk: 20,
    maxRuntimeMs: 4 * 60 * 1000,
    resumeDelayMs: 60 * 1000,
    pdfLibCdnUrl: 'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js'
  },

  // Declarative Privacy Safety Lock & DOM Sanitization Rules
  privacyRules: {
    // Container bounds for extracting primary document markup from .mhtml snapshots
    mainRegionStartPattern: '<div[^>]*id=["\']records-root["\'][^>]*>',
    mainRegionEndPattern: '<div[^>]*id=["\']legacy-view["\']|<\\/main>',

    // HTML blocks stripped completely prior to PDF rendering
    domStripBlockPatterns: [
      '<div[^>]*class=["\'][^"\']*user-summary-banner[^"\']*["\'][^>]*>[\\s\\S]*?<\\/div>',
      '<th[^>]*class=["\'][^"\']*private-col[^"\']*["\'][^>]*>[\\s\\S]*?<\\/th>',
      '<td[^>]*class=["\'][^"\']*private-col[^"\']*["\'][^>]*>[\\s\\S]*?<\\/td>',
      '<th[^>]*>\\s*Internal\\s+Remarks\\s*<\\/th>',
      '<td[^>]*class=["\'][^"\']*remarks-col[^"\']*["\'][^>]*>[\\s\\S]*?<\\/td>',
      '<span[^>]*class=["\'][^"\']*user-selection-badge[^"\']*["\'][^>]*>[\\s\\S]*?<\\/span>'
    ],

    // CSS classes stripped to remove user-specific selection highlighting
    stripCssClasses: ['option-user-selected', 'option-user-wrong', 'state-personal-mark'],

    // Image URLs ignored during inline recovery (site chrome, logos, favicons)
    ignoreImageUrlPattern: 'site[_-]?logo|favicon',

    // Text redaction rules applied to sanitized MHTML markup
    textRedactions: [
      { pattern: '\\bUSER-\\d{6,10}\\b', replacement: '[ANONYMOUS]' },
      { pattern: '[a-z0-9._%+-]+@[a-z0-9.-]+\\.[a-z]{2,}', replacement: '[ANONYMOUS]' },
      { pattern: 'Personal\\s+Response\\s+View', replacement: 'Archived Document' }
    ],

    // Two-Layer Privacy Lock detectors (blocks native PDFs & verifies post-scrub MHTML)
    piiDetectors: [
      { label: 'Account ID', pattern: '\\bUSER-\\d{6,10}\\b', pdfOnly: false },
      { label: 'Email Address', pattern: '[a-z0-9._%+-]+@[a-z0-9.-]+\\.[a-z]{2,}', pdfOnly: false },
      { label: 'Profile Header', pattern: 'participant\\s*(?:id|name)\\s*:', pdfOnly: false },
      { label: 'Personal Selection Marker', pattern: '(?:selected|chosen)\\s*option\\s*:', pdfOnly: false },
      { label: 'Personal Score Summary', pattern: '\\bmatched\\s*:\\s*\\d+[\\s\\S]{0,40}\\bmissed\\s*:\\s*\\d+', pdfOnly: false },
      { label: 'User Answer Column', pattern: 'mark\\s*\\/\\s*type[\\s\\S]{0,80}\\bresponse\\b[\\s\\S]{0,80}\\b(?:score|result|remarks)\\b', pdfOnly: false },
      { label: 'Private Snapshot Header', pattern: 'personal\\s+response\\s+sheet', pdfOnly: true }
    ]
  },

  // Document Authenticity, Fingerprinting & Variant Detection Rules
  documentRules: {
    emptySnapshotPattern: 'no\\s+records\\s+available',
    blockIdPattern: 'Block\\s*Id\\s*:\\s*(\\d+)',
    explicitItemIdPattern: 'Item\\s*Id\\s*:\\s*(\\d{8,})',
    declaredItemCountPattern: 'Number\\s*of\\s*Items\\s*:\\s*(\\d+)',
    categoryBannerPattern: 'DOCUMENT\\s+RECORD\\s+FOR\\s+CATEGORY\\s+"?(?:TIER-[123])\\s*:\\s*([^"(\\n\\r]+)',
    codeSlugPattern: '\\b(CAT\\d{3,4})\\b',
    variantPatterns: {
      variantA: '\\bvariant\\s*a\\b|\\bset\\s*a\\b',
      variantB: '\\bvariant\\s*b\\b|\\bset\\s*b\\b'
    },
    authenticMarkers: ['document record for category', 'archived document', 'reference guide', 'item summary'],
    structuralTokens: ['item', 'section', 'weight', 'options', 'option', 'reference', 'summary', 'guidelines', 'key']
  },

  // Domain Category Catalog (approved unlisted categories auto-append to Master)
  categories: [
    { group: 'Tier-1', code: 'CAT101', name: 'Category Alpha',   aliases: ['alpha', 'cat-101'] },
    { group: 'Tier-1', code: 'CAT102', name: 'Category Beta',    aliases: ['beta', 'cat-102'] },
    { group: 'Tier-2', code: 'CAT201', name: 'Category Gamma',   aliases: ['gamma', 'cat-201'] },
    { group: 'Tier-2', code: 'CAT202', name: 'Category Delta',   aliases: ['delta', 'cat-202'] },
    { group: 'Tier-3', code: 'CAT301', name: 'Category Epsilon', aliases: ['epsilon', 'cat-301'] },
    { group: 'Tier-3', code: 'CAT302', name: 'Category Zeta',    aliases: ['zeta', 'cat-302'] }
  ]
};