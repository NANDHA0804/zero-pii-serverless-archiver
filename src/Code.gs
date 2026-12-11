/**
 * Zero-PII Serverless Document Ingestion & Archival Pipeline (V4.4)
 * Author: Nandha Balaa Selvakumar | License: Apache-2.0
 *
 * Core Engine (src/Code.gs) — Requires a private `src/Config.gs` defining `PIPELINE_CONFIG`.
 * - Two-Layer Privacy Safety Lock (native PDF hard block + MHTML post-scrub fail-safe)
 * - 3-Engine Eager PDF Renderer (Built-in HTML->PDF -> Drive HTML->Doc -> Native DocumentApp Blob Builder)
 * - 3-Tier Content Fingerprinting (Block ID -> Inline 12-15 Digit Item ID -> SHA-256 Body Hash)
 * - Parallel Signed-Asset Recovery for un-scrolled .mhtml snapshots + Live Intake Diagnostics
 * - Failed-Save Guard: never commits Verified state or locks IDs when Drive writes fail
 * - Reactive Master Sheet onEdit State Machine + Event-Driven HTML Notification Engine
 * - Resumable Bulk Legacy Crawler: in-memory pdf-lib chunker (6-20+ MB PDFs) + 2-Tab .xlsx Gap Audit
 */

// ===================== SHEET & FORM CONSTANTS =====================
const CONFIG_SHEET_NAME        = 'Config';
const MASTER_SHEET_NAME        = 'Master';
const HISTORY_SHEET_NAME       = 'All-Time History';
const BLOCKED_IDS_SHEET_NAME   = 'Blocked IDs';
const REJECTED_SHEET_NAME      = 'Rejected Uploads';
const LINKS_SHEET_NAME         = 'Form Links';
const ARCHIVE_LOG_SHEET_NAME   = 'Archive Log';
const BULK_LOG_SHEET_NAME      = 'Bulk Index Log';
const MISSING_AUDIT_SHEET_NAME = 'Missing Items Audit';

const OTHER_CATEGORY_OPT       = 'OTHER - Unlisted Category';
const UNLISTED_Q_TITLE         = 'If OTHER / Unlisted — Enter Exact Category Name (as printed on document)';
const MULTI_VARIANT_SUFFIX     = ' (1 variant collected — upload only if different variant)';
const AUTO_DETECT_OPTION       = 'AUTO-DETECT from PDF / MHTML (Recommended for bulk upload)';

const BACKFILL_Q_BATCH         = 'Archive Batch Code (e.g., 2025-Q1, 2025-Q2)';
const BACKFILL_Q_CYCLE         = 'Archive Cycle';
const BACKFILL_Q_VARIANT       = 'Archive Variant';
const BACKFILL_Q_CATEGORY      = 'Archive Category';
const BACKFILL_Q_CUSTOM        = 'Custom Category Name (Optional — only if not in dropdown)';

let CACHED_PDFLIB_             = null;

// ===================== CUSTOM SHEET MENU =====================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Archive Manager')
    .addItem('Sync Public Intake Form Now', 'syncIntakeFormWithSheet')
    .addItem('Convert Any Stuck MHTML in Master', 'convertStuckMhtmlInMaster')
    .addSeparator()
    .addItem('1. Preview Bulk Archive Index (Dry Run)', 'previewBulkIndexDrive')
    .addItem('2. Run Bulk Archive Index, Rearrange & Rename', 'runBulkIndexDrive')
    .addItem('3. Generate Gap Audit Excel (.xlsx)', 'generateGapAuditExcelReport')
    .addItem('Stop Bulk Auto-Resume Trigger', 'stopBulkAutoResume')
    .addSeparator()
    .addItem('Authorize Permissions & Sync', 'authorizePermissions')
    .addItem('Setup Legacy Backfill Form (Run Once)', 'setupLegacyBackfillForm')
    .addItem('Send Test Alert Email', 'testEmailAlert')
    .addToUi();
}

function authorizePermissions() {
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  syncIntakeFormWithSheet();
  Logger.log('Permissions authorized and Public Intake Form synced.');
}

// ===================== CONVERT ANY STUCK .MHTML IN MASTER =====================
function convertStuckMhtmlInMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet || masterSheet.getLastRow() < 2) return;

  const data = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 11).getValues();
  let convertedCount = 0;

  for (let i = 0; i < data.length; i++) {
    const rowNum = i + 2;
    const [group, code, name, statusRaw, fileLinkRaw] = data[i].map(x => String(x || '').trim());
    const status = statusRaw.toLowerCase();
    if (!fileLinkRaw || !fileLinkRaw.includes('drive.google.com')) continue;

    const idMatch = fileLinkRaw.match(/[-\w]{25,}/);
    if (!idMatch) continue;

    try {
      const file = DriveApp.getFileById(idMatch[0]);
      if (file.isTrashed() || file.getName().toLowerCase().endsWith('.pdf')) continue;

      const loaded = loadAndPrepareUploadedFile(idMatch[0], name, cfg);
      if (!loaded.ok || !loaded.convertedPdfBlob) {
        Logger.log(`Row ${rowNum} (${code}) could not convert: ${loaded.error}`);
        continue;
      }

      const fp = extractDocumentFingerprint(loaded.text);
      const isVerified = status === 'verified' || status === '1 collected';
      const variantTag = cfg.variantMode === 'Multi' ? loaded.detectedVariant : '';
      const res = saveCleanPdfToDrive(idMatch[0], group, name, cfg, loaded.convertedPdfBlob, !isVerified, variantTag);
      if (!res.ok) {
        Logger.log(`Row ${rowNum} (${code}) save failed: ${res.status}`);
        continue;
      }

      if (isVerified && fp.id) lockVerifiedFingerprint(ss, fp.id, cfg.batch, cfg.cycle, code, name);

      masterSheet.getRange(rowNum, 5, 1, 2).setValues([[res.url, fp.id || 'Not found']]);
      masterSheet.getRange(rowNum, 11).setValue(res.status);
      convertedCount++;
      Logger.log(`Converted row ${rowNum} (${code}) -> ${res.status}`);
    } catch (err) {
      Logger.log(`Row ${rowNum} (${code}) skipped: ${err.message}`);
    }
  }

  syncIntakeFormWithSheet();
  Logger.log(`Finished converting ${convertedCount} stuck file(s) to clean PDF.`);
}

// ===================== TWO-LAYER PRIVACY SAFETY LOCK & LOADER =====================
function detectPiiOrPersonalData(text, mode) {
  const raw = String(text || '');
  const leaks = [];
  const detectors = (PIPELINE_CONFIG.privacyRules && PIPELINE_CONFIG.privacyRules.piiDetectors) || [];

  detectors.forEach(rule => {
    if (rule.pdfOnly && mode !== 'PDF') return;
    try {
      if (new RegExp(rule.pattern, 'i').test(raw)) leaks.push(rule.label);
    } catch (e) {}
  });

  return [...new Set(leaks)];
}

function loadAndPrepareUploadedFile(fileId, bannerCategoryFallback, cfg) {
  const file = DriveApp.getFileById(fileId);
  const fileName = file.getName();
  const mimeType = String(file.getMimeType() || '').toLowerCase();
  const lowerName = fileName.toLowerCase();

  const isPdf = mimeType === 'application/pdf' || lowerName.endsWith('.pdf');
  const isMhtml =
    lowerName.endsWith('.mhtml') ||
    lowerName.endsWith('.mht') ||
    mimeType.includes('rfc822') ||
    mimeType.includes('mimearchive') ||
    mimeType.includes('multipart');

  if (lowerName.endsWith('.html') || lowerName.endsWith('.htm')) {
    return { ok: false, unsupported: true, autoReject: true, error: 'Bare .html save is unsupported — upload a single-file .mhtml snapshot or clean .pdf', file: file };
  }
  if (!isPdf && !isMhtml) {
    return { ok: false, unsupported: true, autoReject: true, error: 'Unsupported file type — upload ONLY .mhtml (Webpage Single File) or .pdf', file: file };
  }

  // Path 1: Native PDF upload -> Hard Privacy Lock
  if (isPdf) {
    const text = extractTextFromPdfViaDrive(fileId);
    if (!text) {
      return { ok: false, unsupported: false, autoReject: false, error: 'Could not auto-read PDF (queued for manual check)', file: file };
    }
    const pdfLeaks = detectPiiOrPersonalData(text, 'PDF');
    if (pdfLeaks.length > 0) {
      return {
        ok: false,
        unsupported: false,
        autoReject: true,
        error: `Privacy Lock blocked PDF (${pdfLeaks.join(', ')}) — upload a .mhtml snapshot or pre-sanitized .pdf`,
        file: file
      };
    }
    return {
      ok: true,
      unsupported: false,
      autoReject: false,
      sourceType: 'PDF',
      text: text,
      detectedVariant: detectVariantFromText(text),
      detectedCategoryCode: extractCategoryCodeSlug(text),
      brokenImages: 0,
      convertedPdfBlob: file.getBlob().setContentType(MimeType.PDF),
      file: file
    };
  }

  // Path 2: .mhtml snapshot -> DOM scrub, post-scrub fail-safe, 3-engine eager PDF render
  try {
    const rawContent = file.getBlob().getDataAsString('UTF-8');
    const emptyPattern = PIPELINE_CONFIG.documentRules.emptySnapshotPattern;
    if (emptyPattern && new RegExp(emptyPattern, 'i').test(rawContent)) {
      return { ok: false, unsupported: true, autoReject: true, error: 'Empty web snapshot — reload the source page and re-save as .mhtml', file: file };
    }

    const parsed = parseAndSanitizeMhtml(rawContent, bannerCategoryFallback, cfg);
    if (!parsed.html || parsed.plainText.length < 100) {
      return { ok: false, unsupported: false, autoReject: true, error: 'Empty or unreadable .mhtml snapshot — re-save as .mhtml or export a clean .pdf', file: file };
    }

    const residualLeaks = detectPiiOrPersonalData(parsed.plainText, 'MHTML_POST_SCRUB');
    if (residualLeaks.length > 0) {
      return { ok: false, unsupported: false, autoReject: true, error: `Privacy Lock halted .mhtml (residual ${residualLeaks.join(', ')})`, file: file };
    }

    if (parsed.brokenImages > 0) {
      return { ok: false, unsupported: false, autoReject: true, error: `Missing ${parsed.brokenImages} diagram(s) — scroll to the bottom before saving .mhtml`, file: file };
    }

    let pdfBlob;
    try {
      pdfBlob = renderHtmlToPdfBlob(parsed.html, 'converted.pdf');
    } catch (convErr) {
      return { ok: false, unsupported: false, autoReject: true, error: 'Could not render .mhtml to PDF — upload a pre-rendered clean .pdf', file: file };
    }

    return {
      ok: true,
      unsupported: false,
      autoReject: false,
      sourceType: 'MHTML',
      text: parsed.plainText,
      detectedVariant: parsed.detectedVariant,
      detectedCategoryCode: parsed.detectedCategoryCode,
      brokenImages: 0,
      convertedPdfBlob: pdfBlob,
      file: file
    };
  } catch (err) {
    return { ok: false, unsupported: false, autoReject: true, error: 'MHTML processing failed — re-save .mhtml or upload a clean .pdf', file: file };
  }
}

function normalizeImageMime_(mimeRaw, urlHint) {
  let mime = String(mimeRaw || '').split(';')[0].trim().toLowerCase();
  if (mime === 'image/jpg') mime = 'image/jpeg';
  if (mime.startsWith('image/')) return mime;
  return inferImageMime(String(urlHint || '').toLowerCase());
}

function inferImageMime(lowerUrl) {
  if (lowerUrl.includes('.png')) return 'image/png';
  if (lowerUrl.includes('.gif')) return 'image/gif';
  if (lowerUrl.includes('.webp')) return 'image/webp';
  if (lowerUrl.includes('.svg')) return 'image/svg+xml';
  return 'image/jpeg';
}

function fetchMissingImagesParallel(urls) {
  const result = {};
  if (!urls || urls.length === 0) return result;
  const chunkSize = PIPELINE_CONFIG.pdfRenderer.fetchChunkSize || 15;
  for (let i = 0; i < urls.length; i += chunkSize) {
    const chunk = urls.slice(i, i + chunkSize);
    const reqs = chunk.map(u => ({ url: u, muteHttpExceptions: true, followRedirects: true }));
    try {
      UrlFetchApp.fetchAll(reqs).forEach((resp, idx) => {
        if (resp.getResponseCode() === 200) {
          const blob = resp.getBlob();
          const bytes = blob.getBytes();
          const mime = normalizeImageMime_(blob.getContentType(), chunk[idx]);
          if (bytes && bytes.length > 50 && mime.startsWith('image/')) {
            result[chunk[idx]] = `data:${mime};base64,${Utilities.base64Encode(bytes)}`;
          }
        }
      });
    } catch (e) {}
  }
  return result;
}

/**
 * 3-Engine Eager PDF Renderer (forces immediate .getBytes() materialization):
 *  Engine 1: Built-in HTML -> PDF (skipped when HTML exceeds htmlByteLimit)
 *  Engine 2: Drive API v3 HTML -> Google Doc -> PDF
 *  Engine 3: Native DocumentApp Binary Image Blob Builder (handles diagram-heavy docs)
 */
function renderHtmlToPdfBlob(cleanHtml, pdfName) {
  const limit = PIPELINE_CONFIG.pdfRenderer.htmlByteLimit || (1.8 * 1024 * 1024);

  if (cleanHtml.length < limit) {
    try {
      const primaryBytes = Utilities.newBlob(cleanHtml, MimeType.HTML, pdfName).getAs(MimeType.PDF).getBytes();
      if (primaryBytes && primaryBytes.length > 500) {
        return Utilities.newBlob(primaryBytes, MimeType.PDF, pdfName);
      }
    } catch (e1) {
      Logger.log('Engine 1 (HTML->PDF) failed: ' + e1.message);
    }
  }

  if (cleanHtml.length < limit) {
    let tempDocId = null;
    try {
      const htmlBlob = Utilities.newBlob(cleanHtml, MimeType.HTML, 'temp_convert.html');
      const tempDoc = Drive.Files.create(
        { name: 'TEMP_MHTML_TO_PDF_' + Date.now(), mimeType: 'application/vnd.google-apps.document' },
        htmlBlob
      );
      tempDocId = tempDoc.id;
      const fallbackBytes = DriveApp.getFileById(tempDocId).getAs(MimeType.PDF).getBytes();
      if (fallbackBytes && fallbackBytes.length > 500) {
        return Utilities.newBlob(fallbackBytes, MimeType.PDF, pdfName);
      }
    } catch (e2) {
      Logger.log('Engine 2 (Drive HTML->Doc) failed: ' + e2.message);
    } finally {
      if (tempDocId) { try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e) {} }
    }
  }

  return buildPdfViaDocumentAppFallback_(cleanHtml, pdfName);
}

function buildPdfViaDocumentAppFallback_(cleanHtml, pdfName) {
  let docId = null;
  const maxWidth = PIPELINE_CONFIG.pdfRenderer.maxImageWidthPx || 460;
  try {
    const doc = DocumentApp.create('TEMP_DOC_NATIVE_' + Date.now());
    docId = doc.getId();
    const body = doc.getBody();
    body.setMarginTop(36).setMarginBottom(36).setMarginLeft(40).setMarginRight(40);

    const titleMatch = cleanHtml.match(/<div[^>]*class=["']doc-banner-title["'][^>]*>([\s\S]*?)<\/div>/i);
    const metaMatch = cleanHtml.match(/<div[^>]*class=["']doc-banner-meta["'][^>]*>([\s\S]*?)<\/div>/i);
    const titleText = titleMatch ? htmlToPlainText(titleMatch[1]) : PIPELINE_CONFIG.appTitle;
    const metaText = metaMatch ? htmlToPlainText(metaMatch[1]) : 'Anonymous Document Archive';

    const h1 = body.appendParagraph(titleText);
    h1.setHeading(DocumentApp.ParagraphHeading.HEADING2).editAsText().setForegroundColor('#1e3a8a').setBold(true);
    const sub = body.appendParagraph(metaText);
    sub.editAsText().setFontSize(9).setForegroundColor('#475569');
    body.appendHorizontalRule();

    const tbodyMatch = cleanHtml.match(/<tbody[^>]*>([\s\S]*?)<\/tbody>/i);
    const rowsHtml = tbodyMatch ? tbodyMatch[1] : cleanHtml;
    const rowMatches = [...rowsHtml.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)];

    rowMatches.forEach((rm, idx) => {
      const cells = [...rm[1].matchAll(/<td\b[^>]*>([\s\S]*?)<\/td>/gi)].map(c => c[1]);
      if (cells.length === 0) return;

      const itemId = htmlToPlainText(cells[0]);
      const itemBodyHtml = cells.length >= 2 ? cells[1] : cells[0];
      const metaCol = cells.length >= 3 ? htmlToPlainText(cells[2]).replace(/\n+/g, ' • ') : 'Section';

      const hdr = body.appendParagraph(`Item ${idx + 1}  |  ID: ${itemId}  |  ${metaCol}`);
      hdr.setSpacingBefore(8).setSpacingAfter(4);
      hdr.editAsText().setBold(true).setFontSize(9.5).setForegroundColor('#1e293b');

      const imgTokenRegex = /<img[^>]*src=["']data:([^;]+);base64,([^"']+)["'][^>]*>/gi;
      let lastIdx = 0;
      let im;
      while ((im = imgTokenRegex.exec(itemBodyHtml)) !== null) {
        appendStyledHtmlChunk_(body, itemBodyHtml.slice(lastIdx, im.index));
        try {
          const imgMime = normalizeImageMime_(im[1], '');
          const imgBytes = Utilities.base64Decode(im[2].replace(/\s+/g, ''));
          const imgBlob = Utilities.newBlob(imgBytes, imgMime, `item_${idx + 1}.jpg`);
          const inserted = body.appendImage(imgBlob);
          const w = inserted.getWidth();
          const h = inserted.getHeight();
          if (w > maxWidth && h > 0) {
            const scale = maxWidth / w;
            inserted.setWidth(maxWidth).setHeight(Math.round(h * scale));
          }
        } catch (imgErr) {
          body.appendParagraph('[Diagram render error]').editAsText().setItalic(true).setForegroundColor('#b71c1c');
        }
        lastIdx = imgTokenRegex.lastIndex;
      }
      appendStyledHtmlChunk_(body, itemBodyHtml.slice(lastIdx));
      body.appendHorizontalRule();
    });

    doc.saveAndClose();
    const pdfBytes = DriveApp.getFileById(docId).getAs(MimeType.PDF).getBytes();
    if (!pdfBytes || pdfBytes.length < 500) throw new Error('Native DocumentApp PDF export returned empty bytes');
    return Utilities.newBlob(pdfBytes, MimeType.PDF, pdfName);
  } finally {
    if (docId) { try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {} }
  }
}

function appendStyledHtmlChunk_(body, htmlChunk) {
  const plain = htmlToPlainText(htmlChunk);
  if (!plain) return;
  plain.split('\n').forEach(line => {
    const cleanLine = line.trim();
    if (!cleanLine) return;
    const p = body.appendParagraph(cleanLine);
    p.setSpacingAfter(2).editAsText().setFontSize(10);
    if (cleanLine.includes('✔')) {
      p.editAsText().setBold(true).setForegroundColor('#137333');
    }
  });
}

function parseAndSanitizeMhtml(rawText, bannerCategoryFallback, cfg) {
  let rawHtml = '';
  const imgByLoc = {};
  const imgByCid = {};
  const rules = PIPELINE_CONFIG.privacyRules;
  const ignoreImgRegex = rules.ignoreImageUrlPattern ? new RegExp(rules.ignoreImageUrlPattern, 'i') : null;
  const boundaryMatch = rawText.slice(0, 2500).match(/boundary=["']?([^"'\r\n;]+)["']?/i);

  if (boundaryMatch) {
    rawText.split('--' + boundaryMatch[1]).forEach(part => {
      const sepMatch = part.match(/\r?\n\r?\n/);
      if (!sepMatch) return;
      const rawHeaders = part.slice(0, sepMatch.index);
      const body = part.slice(sepMatch.index + sepMatch[0].length);
      if (body.endsWith('--') || body.trim() === '--') return;

      const unfolded = rawHeaders.replace(/\r?\n[ \t]+/g, ' ');
      const ctMatch = unfolded.match(/Content-Type:\s*([^\r\n;]+)/i);
      const encMatch = unfolded.match(/Content-Transfer-Encoding:\s*([^\r\n]+)/i);
      const locMatch = unfolded.match(/Content-Location:\s*([^\r\n]+)/i);
      const cidMatch = unfolded.match(/Content-ID:\s*<?([^>\r\n]+)>?/i);

      const contentType = ctMatch ? ctMatch[1].trim().toLowerCase() : '';
      const encoding = encMatch ? encMatch[1].trim().toLowerCase() : '';
      const location = locMatch ? locMatch[1].trim() : '';
      const cid = cidMatch ? cidMatch[1].trim() : '';

      if (contentType === 'text/html' && !rawHtml) {
        rawHtml = decodeMimeTextPart(body, encoding);
      } else if (contentType.startsWith('image/') && (!ignoreImgRegex || !ignoreImgRegex.test(location))) {
        const cleanB64 = body.replace(/\s+/g, '');
        if (cleanB64) {
          const imgMime = normalizeImageMime_(contentType, location);
          const dataUri = `data:${imgMime};base64,${cleanB64}`;
          if (location) {
            imgByLoc[location] = dataUri;
            imgByLoc[location.split('?')[0]] = dataUri;
          }
          if (cid) imgByCid['cid:' + cid] = dataUri;
        }
      }
    });
  } else {
    rawHtml = rawText;
  }

  if (!rawHtml) return { html: '', plainText: '', detectedVariant: '', detectedCategoryCode: '', brokenImages: 0 };

  const detectedVariant = detectVariantFromText(rawHtml);
  const detectedCategoryCode = extractCategoryCodeSlug(rawHtml);

  const startRegex = rules.mainRegionStartPattern ? new RegExp(rules.mainRegionStartPattern, 'i') : null;
  const endRegex = rules.mainRegionEndPattern ? new RegExp(rules.mainRegionEndPattern, 'i') : null;
  const regionMatch = startRegex ? rawHtml.match(startRegex) : null;

  let bodyContent = '';
  if (regionMatch) {
    const afterStart = rawHtml.slice(regionMatch.index);
    const endIdx = endRegex ? afterStart.search(endRegex) : -1;
    const region = endIdx > 0 ? afterStart.slice(0, endIdx) : afterStart;
    const tableEnd = region.lastIndexOf('</table>');
    bodyContent = tableEnd > 0 ? region.slice(0, tableEnd + 8) : region;

    const openDivs = (bodyContent.match(/<div\b/gi) || []).length;
    const closeDivs = (bodyContent.match(/<\/div>/gi) || []).length;
    if (openDivs > closeDivs) bodyContent += '</div>'.repeat(openDivs - closeDivs);

    (rules.domStripBlockPatterns || []).forEach(pat => {
      try { bodyContent = bodyContent.replace(new RegExp(pat, 'gi'), ''); } catch (e) {}
    });
  } else {
    const bodyMatch = rawHtml.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    bodyContent = bodyMatch ? bodyMatch[1] : rawHtml;
    bodyContent = bodyContent.replace(/<nav\b[\s\S]*?<\/nav>/gi, '');
    bodyContent = bodyContent.replace(/<button\b[\s\S]*?<\/button>/gi, '');
  }

  bodyContent = bodyContent.replace(/<script\b[\s\S]*?<\/script>/gi, '');
  bodyContent = bodyContent.replace(/<template\b[\s\S]*?<\/template>/gi, '');
  bodyContent = bodyContent.replace(/\s+loading=["']lazy["']/gi, '');

  if (rules.stripCssClasses && rules.stripCssClasses.length > 0) {
    const classRegex = new RegExp('\\b(?:' + rules.stripCssClasses.map(escapeRegex_).join('|') + ')\\b', 'gi');
    bodyContent = bodyContent.replace(classRegex, '');
  }

  (rules.textRedactions || []).forEach(rule => {
    try { bodyContent = bodyContent.replace(new RegExp(rule.pattern, 'gi'), rule.replacement); } catch (e) {}
  });

  const urlsToFetch = new Set();
  const imgRegex = /<img([^>]*?)src=["']([^"']+)["']([^>]*?)>/gi;
  let m;
  while ((m = imgRegex.exec(bodyContent)) !== null) {
    const src = decodeHtmlEntities(m[2]).trim();
    if (!src || /^data:/i.test(src) || (ignoreImgRegex && ignoreImgRegex.test(src))) continue;
    if (!(imgByCid[src] || imgByLoc[src] || imgByLoc[src.split('?')[0]]) && /^https?:\/\//i.test(src)) {
      urlsToFetch.add(src);
    }
  }

  const fetchedByUrl = fetchMissingImagesParallel([...urlsToFetch]);
  let brokenImages = 0;
  bodyContent = bodyContent.replace(/<img([^>]*?)src=["']([^"']+)["']([^>]*?)>/gi, (fullTag, before, srcRaw) => {
    const src = decodeHtmlEntities(srcRaw).trim();
    if (ignoreImgRegex && ignoreImgRegex.test(src)) return '';
    if (/^data:/i.test(src)) return `<img src="${src}">`;
    const embedded = imgByCid[src] || imgByLoc[src] || imgByLoc[src.split('?')[0]] || fetchedByUrl[src];
    if (embedded) return `<img src="${embedded}">`;
    brokenImages++;
    return '<span style="color:#b71c1c;font-style:italic;">[Diagram missing]</span>';
  });

  const plainText = htmlToPlainText(bodyContent);
  const extractedBanner = extractCategoryFromBanner(plainText);
  const titleText = bannerCategoryFallback || extractedBanner || PIPELINE_CONFIG.appTitle;
  const variantSuffix = (cfg && cfg.variantMode === 'Multi' && detectedVariant) ? ` (${detectedVariant})` : '';
  const metaLine = cfg ? `${cfg.batch.toUpperCase()} • ${cfg.cycle}${variantSuffix}` : 'Anonymous Document Archive';
  const codePrefix = detectedCategoryCode ? `${detectedCategoryCode} — ` : '';

  const cleanHtml = `<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><style>
  @page { size: A4; margin: 12mm; }
  body { font-family: Arial, Helvetica, sans-serif; font-size: 10.5pt; color: #111; background: #fff; margin: 0; padding: 0; line-height: 1.45; }
  .doc-banner { background: #1e3a8a; color: #fff; padding: 10px 14px; margin-bottom: 10px; border-radius: 4px; }
  .doc-banner-title { font-size: 13pt; font-weight: bold; }
  .doc-banner-meta { font-size: 9.5pt; color: #dbeafe; margin-top: 2px; }
  table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  th, td { border: 1px solid #cbd5e1; padding: 7px 9px; vertical-align: top; word-wrap: break-word; overflow-wrap: break-word; }
  thead th { background: #e2e8f0; text-align: left; font-size: 9.5pt; color: #0f172a; }
  img { max-width: 100%; height: auto; display: block; margin: 8px 0; }
  tr { page-break-inside: avoid; }
</style></head><body>
<div class="doc-banner">
  <div class="doc-banner-title">${escapeHtml(codePrefix + titleText)}</div>
  <div class="doc-banner-meta">${escapeHtml(metaLine)} • ${escapeHtml(PIPELINE_CONFIG.appTitle)}</div>
</div>
${bodyContent}
</body></html>`;

  return {
    html: cleanHtml,
    plainText: plainText,
    detectedVariant: detectedVariant,
    detectedCategoryCode: detectedCategoryCode,
    brokenImages: brokenImages
  };
}

function detectVariantFromText(raw) {
  const slice = String(raw || '').slice(0, 4000);
  const vp = PIPELINE_CONFIG.documentRules.variantPatterns || {};
  if (vp.variantA && new RegExp(vp.variantA, 'i').test(slice)) return 'Variant A';
  if (vp.variantB && new RegExp(vp.variantB, 'i').test(slice)) return 'Variant B';
  return '';
}

function extractCategoryCodeSlug(raw) {
  const slice = String(raw || '').slice(0, 4000);
  const pat = PIPELINE_CONFIG.documentRules.codeSlugPattern;
  if (!pat) return '';
  const m = slice.match(new RegExp(pat, 'i'));
  return m ? (m[1] || m[0]).toUpperCase() : '';
}

function decodeMimeTextPart(body, encoding) {
  if (encoding === 'base64') {
    return Utilities.newBlob(Utilities.base64Decode(body.replace(/\s+/g, ''))).getDataAsString('UTF-8');
  }
  if (encoding === 'quoted-printable') {
    return body.replace(/=\r?\n/g, '').replace(/(?:=[0-9A-Fa-f]{2})+/g, match => {
      const bytes = match.slice(1).split('=').map(h => { const v = parseInt(h, 16); return v > 127 ? v - 256 : v; });
      try { return Utilities.newBlob(bytes).getDataAsString('UTF-8'); } catch (e) { return match; }
    });
  }
  return body;
}

function decodeHtmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&nbsp;/g, ' ')
    .replace(/&middot;/g, '·').replace(/&#10004;/g, '✔');
}

function htmlToPlainText(html) {
  const noStyles = html.replace(/<style\b[\s\S]*?<\/style>/gi, ' ');
  const withBreaks = noStyles.replace(/<(?:br|\/tr|\/p|\/div|\/li|\/h[1-6]|td|th)\b[^>]*>/gi, '\n');
  return decodeHtmlEntities(withBreaks.replace(/<[^>]+>/g, ' ')).replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
}

function extractTextFromPdfViaDrive(fileId) {
  let tempDocId = null;
  try {
    const tempDoc = Drive.Files.copy(
      { name: 'TEMP_DOC_PARSE_' + Date.now(), mimeType: 'application/vnd.google-apps.document' },
      fileId
    );
    tempDocId = tempDoc.id;
    return DocumentApp.openById(tempDocId).getBody().getText();
  } catch (err) {
    return '';
  } finally {
    if (tempDocId) { try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e) {} }
  }
}

// ===================== LEGACY BACKFILL FORM SETUP & HANDLER =====================
function setupLegacyBackfillForm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();

  let logSheet = ss.getSheetByName(ARCHIVE_LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(ARCHIVE_LOG_SHEET_NAME);
    logSheet.getRange('A1:K1').setValues([['Timestamp', 'Batch', 'Cycle', 'Variant', 'Group', 'Category Code', 'Category Name', 'Fingerprint ID', 'Saved Filename', 'File Link', 'Status']]);
    logSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#5d4037').setFontColor('#ffffff');
    logSheet.setFrozenRows(1);
    logSheet.autoResizeColumns(1, 11);
  }

  const existingFormId = props.getProperty('BACKFILL_FORM_ID');
  if (existingFormId) {
    try {
      const file = DriveApp.getFileById(existingFormId);
      if (!file.isTrashed()) {
        const existingForm = FormApp.openById(existingFormId);
        upsertFormLinkRow(ss, '6. Legacy Backfill Form EDITOR (Add File Upload & Verified Email once)', existingForm.getEditUrl());
        upsertFormLinkRow(ss, '7. Legacy Backfill Form LIVE LINK (Maintainers Only)', existingForm.getPublishedUrl());
        return;
      }
    } catch (e) {}
  }

  const backfillForm = FormApp.create(`${PIPELINE_CONFIG.appTitle} — Legacy Backfill Uploader (Private)`);
  backfillForm.setDescription('PRIVATE MAINTAINER TOOL — Upload historical archive files (.mhtml or .pdf).');
  backfillForm.setCollectEmail(true);
  backfillForm.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  backfillForm.addTextItem().setTitle(BACKFILL_Q_BATCH).setHelpText('Enter batch identifier (e.g., 2025-Q1, 2025-Q2).').setRequired(true);
  const cycleItem = backfillForm.addMultipleChoiceItem().setTitle(BACKFILL_Q_CYCLE).setRequired(true);
  cycleItem.setChoices(PIPELINE_CONFIG.cycles.map(c => cycleItem.createChoice(c)));
  const variantItem = backfillForm.addMultipleChoiceItem().setTitle(BACKFILL_Q_VARIANT).setRequired(true);
  variantItem.setChoices([
    variantItem.createChoice('None / Standard'),
    variantItem.createChoice('Variant A'),
    variantItem.createChoice('Variant B')
  ]);
  backfillForm.addListItem()
    .setTitle(BACKFILL_Q_CATEGORY)
    .setChoiceValues([AUTO_DETECT_OPTION].concat(PIPELINE_CONFIG.categories.map(c => `${c.code} - ${c.name}`)))
    .setRequired(true);
  backfillForm.addTextItem().setTitle(BACKFILL_Q_CUSTOM).setRequired(false);
  backfillForm.addSectionHeaderItem()
    .setTitle('Upload Historical File(s) (.mhtml or .pdf)')
    .setHelpText('Add a File Upload field below in Form Editor with file-type restriction OFF.');

  props.setProperty('BACKFILL_FORM_ID', backfillForm.getId());
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'handleFormSubmit')) {
    ScriptApp.newTrigger('handleFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  }
  upsertFormLinkRow(ss, '6. Legacy Backfill Form EDITOR (Add File Upload & Verified Email once)', backfillForm.getEditUrl());
  upsertFormLinkRow(ss, '7. Legacy Backfill Form LIVE LINK (Maintainers Only)', backfillForm.getPublishedUrl());
}

function upsertFormLinkRow(ss, label, url) {
  let linksSheet = ss.getSheetByName(LINKS_SHEET_NAME);
  if (!linksSheet) {
    linksSheet = ss.insertSheet(LINKS_SHEET_NAME);
    linksSheet.getRange('A1:B1').setValues([['Link Type', 'URL']]);
    linksSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#445e91').setFontColor('#ffffff');
  }
  const lastRow = linksSheet.getLastRow();
  if (lastRow >= 2) {
    const labels = linksSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < labels.length; i++) {
      if (String(labels[i][0]).trim() === label) {
        linksSheet.getRange(i + 2, 2).setValue(url);
        return;
      }
    }
  }
  linksSheet.appendRow([label, url]);
  linksSheet.autoResizeColumns(1, 2);
}

function handleLegacyBackfillSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const nv = e.namedValues;

  const submitterEmail = getNamedValue(nv, 'Email Address').toLowerCase();
  const timestamp = getNamedValue(nv, 'Timestamp') || new Date().toLocaleString();
  const fileIds = extractAllDriveFileIds(nv);

  if (!isAuthorizedMaintainer_(cfg, submitterEmail)) {
    logRejection(ss, timestamp, 'LEGACY BACKFILL FORM', '', 'Unauthorized backfill upload attempt');
    fileIds.forEach(fid => trashFileByIdSafely(fid));
    return;
  }

  const batchCode = getNamedValue(nv, BACKFILL_Q_BATCH).toLowerCase().replace(/[^a-z0-9_-]/g, '');
  const cycleType = getNamedValue(nv, BACKFILL_Q_CYCLE);
  const variantRaw = getNamedValue(nv, BACKFILL_Q_VARIANT);
  const selectedCategory = getNamedValue(nv, BACKFILL_Q_CATEGORY) || AUTO_DETECT_OPTION;
  const customCategory = getNamedValue(nv, BACKFILL_Q_CUSTOM);
  if (!batchCode || !cycleType || fileIds.length === 0) return;

  const variantTag = variantRaw === 'Variant A' || variantRaw === 'Variant B' ? variantRaw : '';
  const cycleDisplayName = variantTag ? `${cycleType} ${variantTag}` : cycleType;
  const lockCycleTag = variantTag ? `${cycleType} (${variantTag})` : cycleType;

  let logSheet = ss.getSheetByName(ARCHIVE_LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(ARCHIVE_LOG_SHEET_NAME);
    logSheet.getRange('A1:K1').setValues([['Timestamp', 'Batch', 'Cycle', 'Variant', 'Group', 'Category Code', 'Category Name', 'Fingerprint ID', 'Saved Filename', 'File Link', 'Status']]);
    logSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#5d4037').setFontColor('#ffffff');
    logSheet.setFrozenRows(1);
  }

  const folders = ensureCycleFolderTree(cfg.rootFolderId, cycleType, batchCode);
  const masterCategories = getMasterCategoriesList(ss);
  let manualMatch = null;
  if (customCategory) {
    manualMatch = { group: PIPELINE_CONFIG.defaultUnlistedGroup, code: 'UNLISTED', name: customCategory };
  } else if (selectedCategory && !selectedCategory.startsWith('AUTO-DETECT')) {
    const codePart = selectedCategory.split(' - ')[0].trim().toUpperCase();
    const found = masterCategories.find(c => c.code.toUpperCase() === codePart);
    if (found) manualMatch = found;
  }

  const fakeCfg = { batch: batchCode, cycle: cycleType, variantMode: variantTag ? 'Multi' : 'Single' };
  const logRowsToAppend = [];

  fileIds.forEach(fileId => {
    let loaded;
    try { loaded = loadAndPrepareUploadedFile(fileId, manualMatch ? manualMatch.name : '', fakeCfg); } catch (err) {
      logRowsToAppend.push([timestamp, batchCode, cycleType, variantTag || 'Standard', '', '', '', '', '', '', 'Access error: ' + err.message]);
      return;
    }
    if (!loaded.ok) {
      trashFileByIdSafely(fileId);
      logRowsToAppend.push([timestamp, batchCode, cycleType, variantTag || 'Standard', '', '', '', '', '(Rejected)', '', 'Rejected: ' + loaded.error]);
      return;
    }

    const originalBaseName = loaded.file.getName().replace(/\.(pdf|mhtml|mht)$/i, '').trim();
    const fp = extractDocumentFingerprint(loaded.text);
    const headerSlice = buildCategoryHeaderSlice(loaded.text);
    const docId = fp.id;

    if (docId && isDuplicateFingerprint(ss, docId)) {
      trashFileByIdSafely(fileId);
      logRowsToAppend.push([timestamp, batchCode, cycleType, variantTag || 'Standard', '', '', manualMatch ? manualMatch.name : originalBaseName, docId, '(Trashed duplicate)', '', 'Duplicate Fingerprint ID — already blocked']);
      return;
    }

    let group = 'Unsorted_Review', code = '', categoryName = '', matchNote = '';
    if (manualMatch) {
      group = manualMatch.group; code = manualMatch.code; categoryName = manualMatch.name;
    } else {
      const auto = detectCategoryFromList(masterCategories, headerSlice);
      if (auto) { group = auto.group; code = auto.code; categoryName = auto.name; }
      else {
        const bannerCat = extractCategoryFromBanner(loaded.text);
        if (bannerCat) { group = PIPELINE_CONFIG.defaultUnlistedGroup; code = loaded.detectedCategoryCode || 'UNLISTED'; categoryName = bannerCat; matchNote = ` (Unlisted -> ${group})`; }
        else { categoryName = originalBaseName; matchNote = ' (Auto-detect missed -> Unsorted_Review)'; }
      }
    }

    const baseFileName = `${sanitizeFileNamePart(categoryName) || 'Unknown Category'} - ${batchCode} - ${cycleDisplayName}`;
    const targetFolder = folders[group] || getOrCreateSubfolder(folders.batchFolder, group);
    const uniqueName = getUniqueFilename(targetFolder, baseFileName, '.pdf');
    let savedFileUrl = '';
    try {
      savedFileUrl = targetFolder.createFile(loaded.convertedPdfBlob.setName(uniqueName)).getUrl();
      trashFileByIdSafely(fileId);
    } catch (err) {
      logRowsToAppend.push([timestamp, batchCode, cycleType, variantTag || 'Standard', group, code, categoryName, docId || 'Not found', uniqueName, '', 'Save failed: ' + err.message]);
      return;
    }

    const convTag = loaded.sourceType === 'MHTML' ? ' (MHTML->PDF)' : ' (Cloned PDF)';
    const statusMsg = docId
      ? (lockVerifiedFingerprint(ss, docId, batchCode, lockCycleTag, code || 'LEGACY', categoryName), `Filed${convTag} & ID Blocked${matchNote}`)
      : `Filed${convTag} (No ID found)${matchNote}`;
    logRowsToAppend.push([timestamp, batchCode, cycleType, variantTag || 'Standard', group, code, categoryName, docId || 'Not found', uniqueName, savedFileUrl, statusMsg]);
  });

  if (logRowsToAppend.length > 0) logSheet.getRange(logSheet.getLastRow() + 1, 1, logRowsToAppend.length, 11).setValues(logRowsToAppend);
}

// ===================== ONE-TIME SYSTEM BOOTSTRAP =====================
function setupArchiveSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rootFolder = PIPELINE_CONFIG.existingRootFolderId
    ? DriveApp.getFolderById(PIPELINE_CONFIG.existingRootFolderId)
    : getOrCreateSubfolder(DriveApp.getRootFolder(), PIPELINE_CONFIG.rootFolderName);

  if (!PIPELINE_CONFIG.existingRootFolderId) {
    try { rootFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  }
  PIPELINE_CONFIG.cycles.forEach(cy => getOrCreateSubfolder(rootFolder, cy));

  let configSheet = ss.getSheetByName(CONFIG_SHEET_NAME) || ss.insertSheet(CONFIG_SHEET_NAME, 0);
  safeClearSheet(configSheet);
  const ownerEmail = Session.getActiveUser().getEmail() || '';
  const authSet = new Set((PIPELINE_CONFIG.authorizedMaintainers || []).map(e => e.trim()).filter(Boolean));
  if (ownerEmail) authSet.add(ownerEmail);

  configSheet.getRange('A1:C12').setValues([
    ['Setting', 'Value', 'Description'],
    ['Active Batch', PIPELINE_CONFIG.defaultBatch, 'Updated automatically when Cycle Rollover Form is submitted'],
    ['Active Cycle', PIPELINE_CONFIG.defaultCycle, 'Configured collection cycle'],
    ['Cycle Date', '', 'Reference date updated by Cycle Rollover Form'],
    ['Variant Mode', 'Single', 'Single = 1 artifact closes slot | Multi = up to 2 variants per category'],
    ['Alert Email', PIPELINE_CONFIG.alertEmail, 'Receives flagged/unlisted approvals, completion alerts, and audit reports'],
    ['Authorized Maintainers', [...authSet].join(', '), 'Comma-separated allowlist for Rollover and Legacy Backfill Forms'],
    ['Archive Root Folder ID', rootFolder.getId(), 'Drive ID of the top-level Archive folder'],
    ['Archive Root Folder URL', rootFolder.getUrl(), 'Public Drive link displayed on Page 1 of the Public Intake Form'],
    ['Auto-Verify Clean Files', 'TRUE', 'TRUE = auto-verify clean .mhtml/.pdf | FALSE = stage all for manual review'],
    ['Min Current Batch Block ID', '0', 'Optional numeric floor to flag stale uploads (0 = disabled)'],
    ['Completion Mail Sent', 'NO', 'Auto-managed (resets to NO on each cycle rollover)']
  ]);
  configSheet.getRange('A1:C1').setFontWeight('bold').setBackground('#445e91').setFontColor('#ffffff');
  configSheet.setFrozenRows(1);
  configSheet.autoResizeColumns(1, 3);

  let masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet) {
    const firstSheet = ss.getSheetByName('Sheet1');
    masterSheet = firstSheet ? (firstSheet.setName(MASTER_SHEET_NAME), firstSheet) : ss.insertSheet(MASTER_SHEET_NAME);
  }
  safeClearSheet(masterSheet);
  masterSheet.getRange('A1:K1').setValues([[
    'Group', 'Category Code', 'Category Name', 'Status',
    'File Link 1', 'Fingerprint ID 1', 'File Link 2', 'Fingerprint ID 2',
    'Timestamp', 'Auto-Check & Notes', 'Drive Filing'
  ]]);
  const masterRows = PIPELINE_CONFIG.categories.map(c => [c.group, c.code, c.name, 'Open', '', '', '', '', '', '', '']);
  masterSheet.getRange(2, 1, masterRows.length, 11).setValues(masterRows);
  masterSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#445e91').setFontColor('#ffffff');
  masterSheet.setFrozenRows(1);
  SpreadsheetApp.flush();
  try {
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Open', '1 Collected', 'Verified', 'Flagged', 'Not Applicable', 'Reject'], true)
      .setAllowInvalid(false)
      .build();
    masterSheet.getRange(2, 4, masterRows.length, 1).setDataValidation(statusRule);
  } catch (e) {}
  masterSheet.autoResizeColumns(1, 11);

  if (!ss.getSheetByName(HISTORY_SHEET_NAME)) {
    const histSheet = ss.insertSheet(HISTORY_SHEET_NAME);
    histSheet.getRange('A1:I1').setValues([['Batch', 'Cycle', 'Cycle Date', 'Group', 'Category Code', 'Category Name', 'Fingerprint ID', 'File Link', 'Timestamp']]);
    histSheet.getRange('A1:I1').setFontWeight('bold').setBackground('#2e7d32').setFontColor('#ffffff');
    histSheet.setFrozenRows(1);
    histSheet.autoResizeColumns(1, 9);
  }
  if (!ss.getSheetByName(BLOCKED_IDS_SHEET_NAME)) {
    const blockedSheet = ss.insertSheet(BLOCKED_IDS_SHEET_NAME);
    blockedSheet.getRange('A1:D1').setValues([['Blocked Fingerprint ID', 'Batch', 'Cycle', 'Category']]);
    blockedSheet.getRange('A1:D1').setFontWeight('bold').setBackground('#546e7a').setFontColor('#ffffff');
    blockedSheet.setFrozenRows(1);
    blockedSheet.autoResizeColumns(1, 4);
  }
  if (!ss.getSheetByName(REJECTED_SHEET_NAME)) {
    const rejSheet = ss.insertSheet(REJECTED_SHEET_NAME);
    rejSheet.getRange('A1:D1').setValues([['Timestamp', 'Category / Source', 'Fingerprint ID', 'Rejection Reason']]);
    rejSheet.getRange('A1:D1').setFontWeight('bold').setBackground('#b71c1c').setFontColor('#ffffff');
    rejSheet.setFrozenRows(1);
    rejSheet.autoResizeColumns(1, 4);
  }

  const intakeForm = FormApp.create(`${PIPELINE_CONFIG.appTitle} — Public Intake Form`);
  intakeForm.setCollectEmail(false);
  intakeForm.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  const catSec = intakeForm.addPageBreakItem().setTitle('Select Category');
  const catDropdown = intakeForm.addListItem().setTitle('Select Category').setRequired(true);
  const unlistedItem = intakeForm.addTextItem().setTitle(UNLISTED_Q_TITLE).setHelpText('Leave blank for listed categories above.').setRequired(false);
  const uploadSec = intakeForm.addPageBreakItem()
    .setTitle('Upload Document (.mhtml or .pdf ONLY)')
    .setHelpText('Upload ONLY a single-file .mhtml snapshot or a clean, PII-free .pdf.');
  catSec.setGoToPage(uploadSec);

  const rolloverForm = FormApp.create(`${PIPELINE_CONFIG.appTitle} — Cycle Rollover Control Panel (Private)`);
  rolloverForm.setDescription('Submit to archive verified records and initialize a new collection cycle.');
  rolloverForm.setCollectEmail(true);
  rolloverForm.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  rolloverForm.addTextItem().setTitle('Batch Code (e.g., 2026-Q1, 2026-Q2)').setRequired(true);
  const cycleChoice = rolloverForm.addMultipleChoiceItem().setTitle('Cycle Type').setRequired(true);
  cycleChoice.setChoices(PIPELINE_CONFIG.cycles.map(c => cycleChoice.createChoice(c)));
  rolloverForm.addDateItem().setTitle('Cycle Date').setRequired(true);
  rolloverForm.addTextItem().setTitle('Maintainer Alert Email (Optional — leave blank to keep current)').setRequired(false);

  PropertiesService.getScriptProperties().setProperties({
    INTAKE_FORM_ID: intakeForm.getId(),
    CATEGORY_SEC_ID: String(catSec.getId()),
    CATEGORY_DD_ID: String(catDropdown.getId()),
    UNLISTED_NAME_ID: String(unlistedItem.getId()),
    ROLLOVER_FORM_ID: rolloverForm.getId()
  });

  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'handleFormSubmit' || fn === 'handleSheetEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('handleFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('handleSheetEdit').forSpreadsheet(ss).onEdit().create();

  let linksSheet = ss.getSheetByName(LINKS_SHEET_NAME) || ss.insertSheet(LINKS_SHEET_NAME);
  safeClearSheet(linksSheet);
  linksSheet.getRange('A1:B6').setValues([
    ['Link Type', 'URL'],
    ['1. Public Intake Form EDITOR (Open ONCE to add File Upload on Page 3 with type restriction OFF)', intakeForm.getEditUrl()],
    ['2. Public Intake Form SHARE LINK (Static public endpoint)', intakeForm.getPublishedUrl()],
    ['3. Cycle Rollover Form EDITOR (Open ONCE to set Collect Email = Verified)', rolloverForm.getEditUrl()],
    ['4. Cycle Rollover Form LIVE LINK (Maintainers Only)', rolloverForm.getPublishedUrl()],
    ['5. Public Archive Drive Root Folder', rootFolder.getUrl()]
  ]);
  linksSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#445e91').setFontColor('#ffffff');
  linksSheet.autoResizeColumns(1, 2);

  syncIntakeFormWithSheet();
  Logger.log('Zero-PII Serverless Archiver setup complete.');
}

// ===================== CONFIG & SHEET HELPERS =====================
function safeClearSheet(sheet) {
  try { sheet.clear(); SpreadsheetApp.flush(); } catch (e) { sheet.clearContent(); SpreadsheetApp.flush(); }
}

function getConfig(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const cfg = {
    batch: PIPELINE_CONFIG.defaultBatch,
    cycle: PIPELINE_CONFIG.defaultCycle,
    cycleDate: '',
    variantMode: 'Single',
    alertEmail: PIPELINE_CONFIG.alertEmail,
    authorizedMaintainers: (PIPELINE_CONFIG.authorizedMaintainers || []).join(', '),
    rootFolderId: PIPELINE_CONFIG.existingRootFolderId,
    rootFolderUrl: '',
    autoVerify: true,
    minBlockId: 0,
    completionSent: false
  };
  if (!sheet || sheet.getLastRow() < 2) return cfg;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
    const key = String(k).trim(), val = String(v).trim();
    if (key === 'Active Batch') cfg.batch = val;
    else if (key === 'Active Cycle') cfg.cycle = val;
    else if (key === 'Cycle Date') cfg.cycleDate = val;
    else if (key === 'Variant Mode') cfg.variantMode = val.toLowerCase() === 'multi' ? 'Multi' : 'Single';
    else if (key === 'Alert Email') cfg.alertEmail = val || PIPELINE_CONFIG.alertEmail;
    else if (key === 'Authorized Maintainers') cfg.authorizedMaintainers = val;
    else if (key === 'Archive Root Folder ID') cfg.rootFolderId = val;
    else if (key === 'Archive Root Folder URL') cfg.rootFolderUrl = val;
    else if (key === 'Auto-Verify Clean Files') cfg.autoVerify = val.toUpperCase() === 'TRUE';
    else if (key === 'Min Current Batch Block ID') cfg.minBlockId = Number(val) || 0;
    else if (key === 'Completion Mail Sent') cfg.completionSent = val.toUpperCase() === 'YES';
  });
  return cfg;
}

function setConfigValue(ss, settingName, newValue) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === settingName) { sheet.getRange(i + 2, 2).setValue(newValue); return; }
  }
}

function isAuthorizedMaintainer_(cfg, submitterEmail) {
  const allowedList = cfg.authorizedMaintainers.split(',').map(em => em.trim().toLowerCase()).filter(Boolean);
  const ownerEmail = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (ownerEmail) allowedList.push(ownerEmail);
  return allowedList.length === 0 || !submitterEmail || allowedList.includes(submitterEmail.toLowerCase());
}

function getMasterCategoriesList(ss) {
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet || masterSheet.getLastRow() < 2) {
    return PIPELINE_CONFIG.categories.map((c, idx) => ({ rowNum: idx + 2, group: c.group, code: c.code, name: c.name, status: 'Open' }));
  }
  const list = [];
  masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 4).getValues().forEach((r, idx) => {
    const group = String(r[0] || '').trim(), code = String(r[1] || '').trim(), name = String(r[2] || '').trim(), status = String(r[3] || '').trim();
    if (code && name) list.push({ rowNum: idx + 2, group, code, name, status });
  });
  return list;
}

function getCategoryAliases_(codeKey) {
  const found = (PIPELINE_CONFIG.categories || []).find(c => c.code.toUpperCase() === codeKey);
  return (found && found.aliases) ? found.aliases : [];
}

function getNamedValue(nv, targetKey) {
  if (!nv) return '';
  if (nv[targetKey] && nv[targetKey][0] !== undefined) return String(nv[targetKey][0]).trim();
  const matchedKey = Object.keys(nv).find(k => k.trim().toLowerCase() === targetKey.toLowerCase());
  return matchedKey && nv[matchedKey] && nv[matchedKey][0] !== undefined ? String(nv[matchedKey][0]).trim() : '';
}

function getNamedValueContains(nv, substring) {
  if (!nv) return '';
  const matchedKey = Object.keys(nv).find(k => k.trim().toLowerCase().includes(substring.toLowerCase()));
  return matchedKey && nv[matchedKey] && nv[matchedKey][0] !== undefined ? String(nv[matchedKey][0]).trim() : '';
}

// ===================== 3-FORM SUBMIT ROUTER =====================
function handleFormSubmit(e) {
  if (!e || !e.namedValues) return;
  const nv = e.namedValues;
  if (getNamedValue(nv, BACKFILL_Q_CYCLE) || getNamedValue(nv, BACKFILL_Q_BATCH)) handleLegacyBackfillSubmit(e);
  else if (getNamedValue(nv, 'Cycle Type')) handleCycleRolloverSubmit(e);
  else if (getNamedValue(nv, 'Select Category')) handlePublicIntakeSubmit(e);
}

// ===================== CYCLE ROLLOVER HANDLER =====================
function handleCycleRolloverSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const nv = e.namedValues;

  const submitterEmail = getNamedValue(nv, 'Email Address').toLowerCase();
  const timestamp = getNamedValue(nv, 'Timestamp') || new Date().toLocaleString();
  if (!isAuthorizedMaintainer_(cfg, submitterEmail)) {
    logRejection(ss, timestamp, 'CYCLE ROLLOVER FORM', '', 'Unauthorized maintainer email');
    return;
  }

  const newBatch = getNamedValue(nv, 'Batch Code (e.g., 2026-Q1, 2026-Q2)').toLowerCase();
  const newCycle = getNamedValue(nv, 'Cycle Type');
  const newDate = getNamedValue(nv, 'Cycle Date');
  const newAlertEmail = getNamedValue(nv, 'Maintainer Alert Email (Optional — leave blank to keep current)');
  if (!newBatch || !newCycle) return;

  archiveVerifiedMasterRows(ss, cfg);
  const multiKey = (PIPELINE_CONFIG.multiVariantCycleKeyword || 'final').toLowerCase();
  const newVariantMode = newCycle.toLowerCase().includes(multiKey) ? 'Multi' : 'Single';

  setConfigValue(ss, 'Active Batch', newBatch);
  setConfigValue(ss, 'Active Cycle', newCycle);
  setConfigValue(ss, 'Cycle Date', newDate);
  setConfigValue(ss, 'Variant Mode', newVariantMode);
  if (newAlertEmail) setConfigValue(ss, 'Alert Email', newAlertEmail);
  setConfigValue(ss, 'Completion Mail Sent', 'NO');

  const updatedCfg = getConfig(ss);
  const folders = ensureCycleFolderTree(updatedCfg.rootFolderId, newCycle, newBatch);

  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (masterSheet.getLastRow() >= 2) {
    const notesCol = masterSheet.getRange(2, 10, masterSheet.getLastRow() - 1, 1).getValues();
    for (let i = notesCol.length - 1; i >= 0; i--) {
      if (String(notesCol[i][0]).startsWith('PENDING UNLISTED')) masterSheet.deleteRow(i + 2);
    }
    const cleanLastRow = masterSheet.getLastRow();
    if (cleanLastRow >= 2) {
      const resetBlock = Array.from({ length: cleanLastRow - 1 }, () => ['Open', '', '', '', '', '', '', '']);
      masterSheet.getRange(2, 4, cleanLastRow - 1, 8).setValues(resetBlock);
    }
  }

  const intakeFormId = PropertiesService.getScriptProperties().getProperty('INTAKE_FORM_ID');
  let intakeFormUrl = '';
  if (intakeFormId) {
    const intakeForm = FormApp.openById(intakeFormId);
    try { intakeForm.deleteAllResponses(); } catch (err) {}
    intakeForm.setCollectEmail(false);
    intakeForm.setAcceptingResponses(true);
    intakeFormUrl = intakeForm.getPublishedUrl();
  }

  syncIntakeFormWithSheet();

  const groupLinks = PIPELINE_CONFIG.groups
    .map(g => `<li><a href="${escapeHtml(folders[g].getUrl())}">${escapeHtml(g)}</a></li>`)
    .join('');

  sendPipelineNotification(
    updatedCfg.alertEmail,
    `[Cycle Live] ${newBatch.toUpperCase()} — ${newCycle} (${newVariantMode}-Variant Mode)`,
    `New Collection Cycle Active: ${newBatch} ${newCycle} (${newVariantMode}). Intake Form: ${intakeFormUrl}`,
    `<div style="font-family:Arial,sans-serif;color:#222;line-height:1.6;max-width:620px;">
      <h2 style="color:#1a73e8;">New Collection Cycle Activated</h2>
      <p><b>Batch:</b> ${escapeHtml(newBatch)} | <b>Cycle:</b> ${escapeHtml(newCycle)} | <b>Mode:</b> ${escapeHtml(newVariantMode)} | <b>Date:</b> ${escapeHtml(newDate || 'N/A')}</p>
      <p><a href="${escapeHtml(intakeFormUrl)}" style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:5px;font-weight:bold;">Open Public Intake Form</a>
      &nbsp;<a href="${escapeHtml(ss.getUrl())}" style="display:inline-block;padding:10px 16px;background:#34a853;color:#fff;text-decoration:none;border-radius:5px;font-weight:bold;">Open Master Sheet</a></p>
      <ul>${groupLinks}</ul>
    </div>`
  );
}

// ===================== ANONYMOUS PUBLIC INTAKE HANDLER =====================
function handlePublicIntakeSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const nv = e.namedValues;

  const rawSelected = getNamedValue(nv, 'Select Category');
  if (!rawSelected) return;

  const typedUnlisted = getNamedValueContains(nv, 'unlisted');
  const timestamp = getNamedValue(nv, 'Timestamp') || new Date().toLocaleString();
  let fileLink = '';
  Object.keys(nv).forEach(key => { const val = nv[key] ? String(nv[key][0]) : ''; if (val.includes('drive.google.com')) fileLink = val; });

  scrubFormResponseRow(e);

  const idMatch = fileLink.match(/[-\w]{25,}/);
  const rawFileId = idMatch ? idMatch[0] : '';
  if (!rawFileId) return;

  const cleanedSelection = rawSelected.replace(MULTI_VARIANT_SUFFIX, '').trim();
  const isUnlisted = cleanedSelection === OTHER_CATEGORY_OPT;
  let targetCode = '', targetName = '';
  if (!isUnlisted) {
    const parts = cleanedSelection.split(' - ');
    targetCode = parts[0].trim();
    targetName = parts.slice(1).join(' - ').trim();
  }

  const loaded = loadAndPrepareUploadedFile(rawFileId, isUnlisted ? typedUnlisted : targetName, cfg);
  if (!loaded.ok) {
    if (loaded.unsupported || loaded.autoReject) {
      logRejection(ss, timestamp, cleanedSelection, '', loaded.error);
      trashFileByIdSafely(rawFileId);
      if (!isUnlisted) { recordOpenRejectionHint(ss, targetCode, loaded.error); syncIntakeFormWithSheet(); }
      return;
    }
    if (!isUnlisted) flagCategoryForReview(ss, cfg, targetCode, targetName, rawFileId, null, '', 'FLAGGED: ' + loaded.error, timestamp);
    else { logRejection(ss, timestamp, 'OTHER - ' + (typedUnlisted || 'Unlisted'), '', loaded.error); trashFileByIdSafely(rawFileId); }
    return;
  }

  const text = loaded.text;
  const headerSlice = buildCategoryHeaderSlice(text);
  const fp = extractDocumentFingerprint(text);
  const docId = fp.id;

  if (docId && isDuplicateFingerprint(ss, docId)) {
    const dupMsg = 'Duplicate / Previously Archived Fingerprint ID';
    logRejection(ss, timestamp, cleanedSelection, docId, dupMsg);
    trashFileByIdSafely(rawFileId);
    if (!isUnlisted) { recordOpenRejectionHint(ss, targetCode, dupMsg); syncIntakeFormWithSheet(); }
    return;
  }

  const genCheck = checkAuthenticityAndCompleteness(text, fp, loaded, cfg.minBlockId);
  const masterCategories = getMasterCategoriesList(ss);

  // PATH A: UNLISTED CATEGORY
  if (isUnlisted) {
    if (!genCheck.genuine || genCheck.flags.some(f => /incomplete|missing .* diagram|possible stale/i.test(f))) {
      logRejection(ss, timestamp, 'OTHER - ' + (typedUnlisted || 'Unlisted'), docId, genCheck.flags.join(' | '));
      trashFileByIdSafely(rawFileId);
      return;
    }

    const existingMatch = detectCategoryFromList(masterCategories, headerSlice);
    if (existingMatch) {
      processVerifiedOrFlaggedCategory(ss, cfg, existingMatch.code, existingMatch.name, rawFileId, loaded, fp, genCheck, timestamp);
      return;
    }

    const bannerCategory = extractCategoryFromBanner(text);
    const proposedName = sanitizeFileNamePart(typedUnlisted || bannerCategory || 'New Unlisted Category');
    const proposedCode = loaded.detectedCategoryCode || 'UNLISTED';
    const defaultGroup = PIPELINE_CONFIG.defaultUnlistedGroup;
    const stageRes = saveCleanPdfToDrive(rawFileId, defaultGroup, proposedName, cfg, loaded.convertedPdfBlob, true, cfg.variantMode === 'Multi' ? loaded.detectedVariant : '');
    if (!stageRes.ok) {
      logRejection(ss, timestamp, 'OTHER - ' + proposedName, docId, stageRes.status);
      trashFileByIdSafely(rawFileId);
      return;
    }

    const approvalNote = `PENDING UNLISTED APPROVAL | Submitted: "${typedUnlisted || 'None'}" | Header: "${bannerCategory || 'N/A'}"` +
      (genCheck.flags.length > 0 ? ' | Flags: ' + genCheck.flags.join(' | ') : ' | Verified Structure');

    const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
    const newRowNum = masterSheet.getLastRow() + 1;
    masterSheet.getRange(newRowNum, 1, 1, 11).setValues([[
      defaultGroup, proposedCode, proposedName, 'Flagged', stageRes.url, docId || 'Not found',
      '', '', timestamp, approvalNote, 'Staging PDF (Pending Approval)'
    ]]);
    SpreadsheetApp.flush();
    try {
      const statusRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(['Open', '1 Collected', 'Verified', 'Flagged', 'Not Applicable', 'Reject'], true)
        .setAllowInvalid(false)
        .build();
      masterSheet.getRange(newRowNum, 4).setDataValidation(statusRule);
      SpreadsheetApp.flush();
    } catch (e) {}

    try { sendUnlistedCategoryApprovalEmail(cfg.alertEmail, proposedCode, proposedName, typedUnlisted, bannerCategory, docId || 'Not found', genCheck.flags, stageRes.url, ss.getUrl(), newRowNum); } catch (err) {}
    syncIntakeFormWithSheet();
    return;
  }

  // PATH B: LISTED CATEGORY
  if (!matchesCategorySmart(headerSlice, targetCode, targetName)) {
    const detectedOther = detectCategoryFromList(masterCategories, headerSlice);
    if (detectedOther && detectedOther.code.toUpperCase() !== targetCode.toUpperCase()) {
      const wrongMsg = `Category mismatch (document matches ${detectedOther.code} - ${detectedOther.name}, not ${targetCode})`;
      logRejection(ss, timestamp, cleanedSelection, docId, wrongMsg);
      trashFileByIdSafely(rawFileId);
      recordOpenRejectionHint(ss, targetCode, wrongMsg);
      syncIntakeFormWithSheet();
      return;
    }
    const bannerCat = extractCategoryFromBanner(text);
    if (bannerCat && !matchesCategorySmart(bannerCat.toLowerCase(), targetCode, targetName)) {
      const wrongBannerMsg = `Category mismatch (header states "${bannerCat}" instead of ${targetCode})`;
      logRejection(ss, timestamp, cleanedSelection, docId, wrongBannerMsg);
      trashFileByIdSafely(rawFileId);
      recordOpenRejectionHint(ss, targetCode, wrongBannerMsg);
      syncIntakeFormWithSheet();
      return;
    }
    genCheck.flags.push('Category name mismatch');
  }

  processVerifiedOrFlaggedCategory(ss, cfg, targetCode, targetName, rawFileId, loaded, fp, genCheck, timestamp);
}

function processVerifiedOrFlaggedCategory(ss, cfg, categoryCode, categoryName, rawFileId, loaded, fp, genCheck, timestamp) {
  const docId = fp.id;
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  const rows = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 11).getValues();

  const rowIdx = rows.findIndex(r => String(r[1]).trim().toUpperCase() === categoryCode.toUpperCase());
  if (rowIdx === -1) { trashFileByIdSafely(rawFileId); return; }

  const rowNum = rowIdx + 2;
  const group = String(rows[rowIdx][0]).trim();
  const currentStatus = String(rows[rowIdx][3]).trim().toLowerCase();
  const existingLink1 = String(rows[rowIdx][4]).trim();
  const existingLink2 = String(rows[rowIdx][6]).trim();

  if (currentStatus === 'verified' || currentStatus === 'not applicable') {
    logRejection(ss, timestamp, `${categoryCode} - ${categoryName}`, docId, 'Category already closed / verified');
    trashFileByIdSafely(rawFileId);
    return;
  }
  if (cfg.variantMode === 'Multi' && existingLink1 && existingLink2) {
    logRejection(ss, timestamp, `${categoryCode} - ${categoryName}`, docId, 'All variants already collected');
    trashFileByIdSafely(rawFileId);
    return;
  }

  const hasObjectiveDefect = !genCheck.genuine || genCheck.flags.some(f => /incomplete|missing .* diagram|possible stale/i.test(f));
  if (hasObjectiveDefect) {
    const rejectReason = genCheck.flags.join(' | ');
    logRejection(ss, timestamp, `${categoryCode} - ${categoryName}`, docId, rejectReason);
    trashFileByIdSafely(rawFileId);
    recordOpenRejectionHint(ss, categoryCode, rejectReason);
    syncIntakeFormWithSheet();
    return;
  }

  const isSuspicious = genCheck.flags.length > 0;
  const autoCheckNote = isSuspicious
    ? 'FLAGGED: ' + genCheck.flags.join(' | ')
    : `Verified ${loaded.sourceType === 'MHTML' ? 'MHTML->PDF' : 'Cloned PDF'} & Category matched` + (cfg.variantMode === 'Multi' && loaded.detectedVariant ? ` (${loaded.detectedVariant})` : '');

  if (isSuspicious || !cfg.autoVerify) {
    flagCategoryForReview(ss, cfg, categoryCode, categoryName, rawFileId, loaded.convertedPdfBlob, docId, autoCheckNote, timestamp);
    return;
  }

  const isSecondVariant = cfg.variantMode === 'Multi' && Boolean(existingLink1);
  const variantTag = cfg.variantMode === 'Multi' ? (loaded.detectedVariant || (isSecondVariant ? 'Variant 2' : '')) : '';
  const moveRes = saveCleanPdfToDrive(rawFileId, group, categoryName, cfg, loaded.convertedPdfBlob, false, variantTag);

  // Failed-Save Guard: never commit Verified status or lock Fingerprint ID if Drive write fails
  if (!moveRes.ok) {
    logRejection(ss, timestamp, `${categoryCode} - ${categoryName}`, docId, moveRes.status);
    trashFileByIdSafely(rawFileId);
    recordOpenRejectionHint(ss, categoryCode, 'PDF save failed — please re-upload .mhtml or clean .pdf');
    syncIntakeFormWithSheet();
    return;
  }

  lockVerifiedFingerprint(ss, docId, cfg.batch, variantTag ? `${cfg.cycle} (${variantTag})` : cfg.cycle, categoryCode, categoryName);

  if (cfg.variantMode === 'Multi' && !isSecondVariant) {
    masterSheet.getRange(rowNum, 4, 1, 3).setValues([['1 Collected', moveRes.url, docId || 'Not found']]);
    masterSheet.getRange(rowNum, 9, 1, 3).setValues([[timestamp, autoCheckNote, moveRes.status]]);
  } else if (cfg.variantMode === 'Multi' && isSecondVariant) {
    masterSheet.getRange(rowNum, 4).setValue('Verified');
    masterSheet.getRange(rowNum, 7, 1, 5).setValues([[moveRes.url, docId || 'Not found', timestamp, autoCheckNote, moveRes.status]]);
  } else {
    masterSheet.getRange(rowNum, 4, 1, 3).setValues([['Verified', moveRes.url, docId || 'Not found']]);
    masterSheet.getRange(rowNum, 9, 1, 3).setValues([[timestamp, autoCheckNote, moveRes.status]]);
  }

  checkCompletionAndNotify(ss);
  syncIntakeFormWithSheet();
}

function flagCategoryForReview(ss, cfg, categoryCode, categoryName, rawFileId, pdfBlob, docId, note, timestamp) {
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  const rows = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 6).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][1]).trim().toUpperCase() === categoryCode.toUpperCase()) {
      const rowNum = i + 2;
      const group = String(rows[i][0]).trim();
      const stageRes = saveCleanPdfToDrive(rawFileId, group, categoryName, cfg, pdfBlob, true, '');
      if (cfg.variantMode === 'Multi' && String(rows[i][4]).trim()) {
        masterSheet.getRange(rowNum, 4).setValue('Flagged');
        masterSheet.getRange(rowNum, 7, 1, 5).setValues([[stageRes.url, docId || 'Not found', timestamp, note, stageRes.status]]);
      } else {
        masterSheet.getRange(rowNum, 4, 1, 3).setValues([['Flagged', stageRes.url, docId || 'Not found']]);
        masterSheet.getRange(rowNum, 9, 1, 3).setValues([[timestamp, note, stageRes.status]]);
      }
      try { sendManualReviewEmail(cfg.alertEmail, `${categoryCode} - ${categoryName}`, 'Flagged', docId || 'Not found', note, stageRes.url, ss.getUrl()); } catch (err) {}
      break;
    }
  }
  syncIntakeFormWithSheet();
}

function recordOpenRejectionHint(ss, categoryCode, reason) {
  if (!categoryCode || !reason) return;
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet || masterSheet.getLastRow() < 2) return;
  const rows = masterSheet.getRange(2, 2, masterSheet.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toUpperCase() === categoryCode.toUpperCase()) {
      const st = String(rows[i][2]).trim().toLowerCase();
      if (st === 'open' || st === '1 collected') masterSheet.getRange(i + 2, 10).setValue('RETRY: Last upload rejected — ' + reason);
      break;
    }
  }
}

function scrubFormResponseRow(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet(), row = e.range.getRow(), numCols = sheet.getLastColumn();
    if (row < 2 || numCols < 1) return;
    const headers = sheet.getRange(1, 1, 1, numCols).getValues()[0];
    const rowVals = sheet.getRange(row, 1, 1, numCols).getValues()[0];
    for (let c = 0; c < numCols; c++) {
      const h = String(headers[c] || '').toLowerCase(), v = String(rowVals[c] || '');
      if (h.includes('email') || (h.includes('name') && !h.includes('unlisted')) || h.includes('user') || v.includes('drive.google.com')) {
        sheet.getRange(row, c + 1).setValue('[Anonymized]');
      }
    }
  } catch (err) {}
}

// ===================== REACTIVE MASTER SHEET STATE MACHINE (onEdit) =====================
function handleSheetEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== MASTER_SHEET_NAME || e.range.getRow() < 2 || e.range.getColumn() !== 4) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const row = e.range.getRow();
  const rowVals = sheet.getRange(row, 1, 1, 11).getValues()[0];
  const group = String(rowVals[0]).trim() || PIPELINE_CONFIG.defaultUnlistedGroup;
  const code = String(rowVals[1]).trim(), name = String(rowVals[2]).trim();
  const statusVal = String(rowVals[3]).trim().toLowerCase();
  const link1 = String(rowVals[4]).trim(), id1 = String(rowVals[5]).trim();
  const link2 = String(rowVals[6]).trim(), id2 = String(rowVals[7]).trim();
  const notes = String(rowVals[9]).trim(), filingNote = String(rowVals[10]).trim();
  const isPendingUnlisted = notes.startsWith('PENDING UNLISTED');

  if (statusVal === 'reject' || (statusVal === 'open' && isPendingUnlisted)) {
    if (link1 && !filingNote.startsWith('Filed')) trashFileSafely(link1);
    if (link2 && !filingNote.startsWith('Filed')) trashFileSafely(link2);
    if (isPendingUnlisted) sheet.deleteRow(row);
    else sheet.getRange(row, 4, 1, 8).setValues([['Open', '', '', '', '', '', '', '']]);
    reopenIntakeFormIfClosed();
    syncIntakeFormWithSheet();
    return;
  }

  if (statusVal === 'open') {
    if (link1 && !filingNote.startsWith('Filed')) trashFileSafely(link1);
    if (link2 && !filingNote.startsWith('Filed')) trashFileSafely(link2);
    sheet.getRange(row, 5, 1, 7).clearContent();
    reopenIntakeFormIfClosed();
    syncIntakeFormWithSheet();
    return;
  }

  if (statusVal === 'not applicable') {
    checkCompletionAndNotify(ss);
    syncIntakeFormWithSheet();
    return;
  }

  if (statusVal === 'verified' || statusVal === '1 collected') {
    const targetIsLink2 = Boolean(link2) && filingNote.includes('Staging PDF');
    const activeLink = targetIsLink2 ? link2 : link1;
    const activeId = targetIsLink2 ? id2 : id1;
    const linkCol = targetIsLink2 ? 7 : 5;
    const idMatch = activeLink.match(/[-\w]{25,}/);
    const currentFileId = idMatch ? idMatch[0] : '';

    if (currentFileId && !filingNote.startsWith('Filed')) {
      try {
        const file = DriveApp.getFileById(currentFileId);
        const folders = ensureCycleFolderTree(cfg.rootFolderId, cfg.cycle, cfg.batch);
        const targetFolder = folders[group] || folders[PIPELINE_CONFIG.defaultUnlistedGroup];
        const cycleLabel = targetIsLink2 ? `${cfg.cycle} Variant 2` : cfg.cycle;
        const finalName = getUniqueFilename(targetFolder, `${sanitizeFileNamePart(name) || 'Document'} - ${cfg.batch} - ${cycleLabel}`, '.pdf');
        file.setName(finalName);
        file.moveTo(targetFolder);
        sheet.getRange(row, linkCol).setValue(file.getUrl());
        sheet.getRange(row, 11).setValue(`Filed -> ${cfg.cycle}/${cfg.batch}/${group}`);
        if (isPendingUnlisted) sheet.getRange(row, 10).setValue('Approved Unlisted Category (Added to Master)');
      } catch (err) {
        sheet.getRange(row, 11).setValue('Move failed: ' + err.message);
      }
    }

    if (activeId) lockVerifiedFingerprint(ss, activeId, cfg.batch, cfg.cycle, code, name);
    checkCompletionAndNotify(ss);
    syncIntakeFormWithSheet();
  }
}

function reopenIntakeFormIfClosed() {
  const id = PropertiesService.getScriptProperties().getProperty('INTAKE_FORM_ID');
  if (id) { try { FormApp.openById(id).setAcceptingResponses(true); } catch (e) {} }
}

// ===================== FINGERPRINT LOCKING & DRIVE FILING =====================
function lockVerifiedFingerprint(ss, fingerprintId, batch, cycle, categoryCode, categoryName) {
  const cleanId = String(fingerprintId || '').trim();
  if (!cleanId || cleanId.toLowerCase() === 'not found') return false;
  const blockedSheet = ss.getSheetByName(BLOCKED_IDS_SHEET_NAME);
  if (!blockedSheet) return false;
  if (getColumnSet(blockedSheet, 1).has(cleanId)) return false;
  blockedSheet.appendRow([cleanId, batch, cycle, `${categoryCode} - ${categoryName}`]);
  return true;
}

function getOrCreateSubfolder(parentFolder, folderName) {
  const iter = parentFolder.getFoldersByName(folderName);
  return iter.hasNext() ? iter.next() : parentFolder.createFolder(folderName);
}

function ensureCycleFolderTree(rootFolderId, cycleType, batchCode) {
  const root = rootFolderId
    ? DriveApp.getFolderById(rootFolderId)
    : getOrCreateSubfolder(DriveApp.getRootFolder(), PIPELINE_CONFIG.rootFolderName);
  const batchFolder = getOrCreateSubfolder(getOrCreateSubfolder(root, cycleType), batchCode);
  const result = { batchFolder: batchFolder };
  (PIPELINE_CONFIG.groups || []).forEach(g => {
    result[g] = getOrCreateSubfolder(batchFolder, g);
  });
  return result;
}

function saveCleanPdfToDrive(rawFileId, group, categoryName, cfg, pdfBlob, toStaging, variantTag) {
  try {
    const baseName = `${sanitizeFileNamePart(categoryName) || 'Unknown Category'} - ${cfg.batch} - ${variantTag ? cfg.cycle + ' ' + variantTag : cfg.cycle}`;
    let targetFolder, statusLabel;
    if (toStaging) {
      targetFolder = getOrCreateSubfolder(DriveApp.getRootFolder(), PIPELINE_CONFIG.stagingFolderName);
      statusLabel = 'Staging PDF (Pending Review)';
    } else {
      const folders = ensureCycleFolderTree(cfg.rootFolderId, cfg.cycle, cfg.batch);
      targetFolder = folders[group] || folders[PIPELINE_CONFIG.defaultUnlistedGroup];
      statusLabel = `Filed -> ${cfg.cycle}/${cfg.batch}/${group}`;
    }
    if (pdfBlob) {
      const createdPdf = targetFolder.createFile(pdfBlob.setName(getUniqueFilename(targetFolder, baseName, '.pdf')));
      trashFileByIdSafely(rawFileId);
      return { ok: true, url: createdPdf.getUrl(), status: statusLabel };
    }
    const rawFile = rawFileId ? DriveApp.getFileById(rawFileId) : null;
    return { ok: false, url: rawFile ? rawFile.getUrl() : '', status: 'Conversion failed — raw file retained in Drive' };
  } catch (err) {
    return { ok: false, url: rawFileId ? `https://drive.google.com/open?id=${rawFileId}` : '', status: 'Save failed: ' + err.message };
  }
}

function trashFileSafely(fileUrl) {
  const m = String(fileUrl || '').match(/[-\w]{25,}/);
  if (m) { try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (e) {} }
}

function trashFileByIdSafely(fileId) {
  if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
}

// ===================== ARCHIVE & 100% COMPLETION LOCK =====================
function archiveVerifiedMasterRows(ss, cfg) {
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  const histSheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  const blockedSheet = ss.getSheetByName(BLOCKED_IDS_SHEET_NAME);
  if (!masterSheet || !histSheet || !blockedSheet || masterSheet.getLastRow() < 2) return;

  const rows = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 9).getValues();
  const existingHistIds = getColumnSet(histSheet, 7);
  const existingBlocked = getColumnSet(blockedSheet, 1);
  const histToAdd = [], blockedToAdd = [];

  rows.forEach(r => {
    const status = String(r[3]).trim().toLowerCase();
    if (status !== 'verified' && status !== '1 collected') return;
    const [group, code, name, , link1, id1Raw, link2, id2Raw, ts] = r;
    const entries = [];
    if (link1) entries.push({ link: link1, id: String(id1Raw || '').trim(), suffix: '' });
    if (link2) entries.push({ link: link2, id: String(id2Raw || '').trim(), suffix: ' (Variant 2)' });

    entries.forEach(ent => {
      const dedupKey = ent.id && ent.id !== 'Not found' ? ent.id : `${cfg.batch}_${cfg.cycle}_${code}${ent.suffix}`;
      if (!existingHistIds.has(dedupKey)) {
        histToAdd.push([cfg.batch, cfg.cycle + ent.suffix, cfg.cycleDate, group, code, name, dedupKey, ent.link, ts]);
        existingHistIds.add(dedupKey);
      }
      if (ent.id && ent.id !== 'Not found' && !existingBlocked.has(ent.id)) {
        blockedToAdd.push([ent.id, cfg.batch, cfg.cycle + ent.suffix, `${code} - ${name}`]);
        existingBlocked.add(ent.id);
      }
    });
  });

  if (histToAdd.length > 0) histSheet.getRange(histSheet.getLastRow() + 1, 1, histToAdd.length, 9).setValues(histToAdd);
  if (blockedToAdd.length > 0) blockedSheet.getRange(blockedSheet.getLastRow() + 1, 1, blockedToAdd.length, 4).setValues(blockedToAdd);
}

function checkCompletionAndNotify(ss) {
  const cfg = getConfig(ss);
  if (cfg.completionSent) return;
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet || masterSheet.getLastRow() < 2) return;

  let activeTotal = 0, completed = 0;
  masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 4).getValues().forEach(r => {
    if (!String(r[1]).trim()) return;
    const st = String(r[3]).trim().toLowerCase();
    if (st === 'not applicable') return;
    activeTotal++;
    if (st === 'verified') completed++;
  });

  if (activeTotal > 0 && completed === activeTotal) {
    setConfigValue(ss, 'Completion Mail Sent', 'YES');
    archiveVerifiedMasterRows(ss, cfg);
    if (cfg.variantMode === 'Single') {
      const intakeFormId = PropertiesService.getScriptProperties().getProperty('INTAKE_FORM_ID');
      if (intakeFormId) {
        const form = FormApp.openById(intakeFormId);
        form.setCustomClosedFormMessage(
          `All ${activeTotal}/${activeTotal} items for ${cfg.batch.toUpperCase()} ${cfg.cycle} have been collected and verified.\n\nArchive Folder:\n${cfg.rootFolderUrl}`
        );
        form.setAcceptingResponses(false);
      }
    }
    sendPipelineNotification(
      cfg.alertEmail,
      `[100% Complete] All ${activeTotal} Items Verified for ${cfg.batch} ${cfg.cycle}`,
      `All ${activeTotal}/${activeTotal} items for ${cfg.batch} ${cfg.cycle} are verified.\nMaster Sheet: ${ss.getUrl()}\nArchive Drive: ${cfg.rootFolderUrl}`,
      `<div style="font-family:Arial,sans-serif;color:#222;line-height:1.6;max-width:600px;">
        <h2 style="color:#2e7d32;">100% Collection Milestone Reached</h2>
        <p>All <b>${activeTotal}/${activeTotal}</b> categories for <b>${escapeHtml(cfg.batch.toUpperCase())} ${escapeHtml(cfg.cycle)}</b> have been verified and archived.</p>
        <p><a href="${escapeHtml(ss.getUrl())}" style="display:inline-block;padding:10px 16px;background:#34a853;color:#fff;text-decoration:none;border-radius:4px;">Open Master Sheet</a></p>
      </div>`
    );
  }
}

// ===================== SYNC PUBLIC INTAKE FORM =====================
function syncIntakeFormWithSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  const props = PropertiesService.getScriptProperties();
  const formId = props.getProperty('INTAKE_FORM_ID');
  if (!formId || !masterSheet || masterSheet.getLastRow() < 2) return;

  const form = FormApp.openById(formId);
  const masterData = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 10).getValues();
  const openCategories = [], singleCollectedCategories = [], retryNotices = [], statusSummary = [];
  let activeTotal = 0, collectedCount = 0;

  masterData.forEach(row => {
    const code = String(row[1]).trim(), name = String(row[2]).trim(), status = String(row[3]).trim().toLowerCase(), notes = String(row[9]).trim();
    if (!code || !name || status === 'not applicable' || notes.startsWith('PENDING UNLISTED')) return;
    activeTotal++;
    const label = `${code} - ${name}`;

    if (status === 'open') {
      openCategories.push(label);
      if (notes.startsWith('RETRY:')) retryNotices.push(`[OPEN] ${label} — ${notes.replace(/^RETRY:\s*/, '')}`);
    } else if (status === '1 collected' && cfg.variantMode === 'Multi') {
      collectedCount++;
      singleCollectedCategories.push(label + MULTI_VARIANT_SUFFIX);
      const retryExtra = notes.startsWith('RETRY:') ? ` | ${notes.replace(/^RETRY:\s*/, '')}` : '';
      statusSummary.push(`[1/2] ${label} — 1 variant collected (open if different variant)${retryExtra}`);
    } else if (status === 'verified') {
      collectedCount++;
      statusSummary.push(`[DONE] ${label} — Collected & Verified`);
    } else if (status === 'flagged') {
      const cleanReason = notes.replace(/^FLAGGED:\s*/i, '').trim();
      statusSummary.push(cleanReason ? `[REVIEW] ${label} — Under Manual Check (${cleanReason})` : `[REVIEW] ${label} — Under Manual Check`);
    } else {
      statusSummary.push(`[LOCKED] ${label} — Under Review`);
    }
  });

  const dateTag = cfg.cycleDate ? ` (${cfg.cycleDate})` : '';
  form.setTitle(`${PIPELINE_CONFIG.appTitle} — ${cfg.batch.toUpperCase()} ${cfg.cycle}`);
  form.setDescription(
    `Active Cycle: ${cfg.batch.toUpperCase()} — ${cfg.cycle}${dateTag}\n` +
    `Collection Progress: ${collectedCount} / ${activeTotal} categories collected.\n\n` +
    (cfg.rootFolderUrl ? `Verified Archive Folder:\n${cfg.rootFolderUrl}\n\n` : '') +
    `ZERO-PII ANONYMOUS MODE\n` +
    `- No emails, names, or user identifiers are collected or stored.\n` +
    `- The Privacy Safety Lock strips configured PII from .mhtml snapshots and blocks native .pdf files containing embedded identifiers.\n\n` +
    `ACCEPTED FORMATS: Single-file .mhtml snapshots or pre-sanitized .pdf documents only.`
  );

  form.getItemById(Number(props.getProperty('CATEGORY_DD_ID'))).asListItem().setChoiceValues(
    openCategories.concat(singleCollectedCategories).concat([OTHER_CATEGORY_OPT])
  );
  const helpParts = [];
  if (retryNotices.length > 0) helpParts.push('Recent Auto-Reject Diagnostics (Please Fix & Re-Upload):\n' + retryNotices.join('\n'));
  if (statusSummary.length > 0) helpParts.push('Collected / Under Review:\n' + statusSummary.join('\n'));
  else if (retryNotices.length === 0) helpParts.push(`All ${activeTotal} categories are currently open for anonymous upload.`);
  form.getItemById(Number(props.getProperty('CATEGORY_SEC_ID'))).asPageBreakItem().setHelpText(helpParts.join('\n\n'));
}

// ===================== 3-TIER CONTENT FINGERPRINTING & MATCHING =====================
function extractDocumentFingerprint(text) {
  const rules = PIPELINE_CONFIG.documentRules;
  const blockMatch = rules.blockIdPattern ? text.match(new RegExp(rules.blockIdPattern, 'i')) : null;
  if (blockMatch) {
    return { id: blockMatch[1].trim(), isBlockId: true, itemCount: Math.max(countItemIds(text), countNumberedItems(text)) };
  }

  const explicitIds = rules.explicitItemIdPattern
    ? [...text.matchAll(new RegExp(rules.explicitItemIdPattern, 'gi'))].map(m => m[1].trim())
    : [];
  const inlineIds = [...text.matchAll(/\b(\d{12,15})\b(?![ \t]*:)/g)].map(m => m[1].trim());
  const uniqueIds = [...new Set(explicitIds.concat(inlineIds))];
  if (uniqueIds.length > 0) {
    const minId = uniqueIds.sort((a, b) => (a.length - b.length) || a.localeCompare(b))[0];
    return { id: 'ID:' + minId, isBlockId: false, itemCount: Math.max(uniqueIds.length, countNumberedItems(text)) };
  }

  const numberedCount = countNumberedItems(text);
  if (numberedCount >= 2 && text.length >= 250) {
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text.toLowerCase().replace(/[^a-z0-9]/g, '').slice(0, 6000));
    const hex = digest.slice(0, 6).map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
    return { id: 'HASH:' + hex, isBlockId: false, isContentHash: true, itemCount: numberedCount };
  }

  return { id: '', isBlockId: false, itemCount: numberedCount };
}

function countItemIds(text) {
  const pat = PIPELINE_CONFIG.documentRules.explicitItemIdPattern;
  const explicitIds = pat ? [...text.matchAll(new RegExp(pat, 'gi'))].map(m => m[1].trim()) : [];
  const inlineIds = [...text.matchAll(/\b(\d{12,15})\b(?![ \t]*:)/g)].map(m => m[1].trim());
  return new Set(explicitIds.concat(inlineIds)).size;
}

function countNumberedItems(text) {
  const tagged = [...text.matchAll(/(?:^|\n|\s)(?:Item|Q\.?)\s*(?:Number\s*:\s*)?(\d{1,3})(?=\s*[\.\):\]\-\n])/gi)].map(m => m[1]);
  const lineNums = [...text.matchAll(/(?:^|\n)\s*(\d{1,2})\s*[\.\)]\s+[^\n]{12,}/g)].map(m => m[1]);
  return Math.max(new Set(tagged).size, new Set(lineNums).size);
}

function buildCategoryHeaderSlice(text) {
  const pat = PIPELINE_CONFIG.documentRules.categoryBannerPattern;
  const bannerMatch = pat ? text.match(new RegExp(pat, 'i')) : null;
  const rawHeader = bannerMatch ? text.slice(0, bannerMatch.index + 350) : text.slice(0, 1200);
  return rawHeader.toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ');
}

function checkAuthenticityAndCompleteness(text, fp, loaded, minBlockId) {
  const normFull = text.toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ');
  const flags = [];
  const rules = PIPELINE_CONFIG.documentRules;

  const hasMarker = (rules.authenticMarkers || []).some(mk => normFull.includes(mk.toLowerCase()));
  const tokenHits = (rules.structuralTokens || []).filter(t => new RegExp('\\b' + escapeRegex_(t) + '\\b', 'i').test(normFull)).length;
  const hasValidMarkers = hasMarker || (tokenHits >= 2 && fp.itemCount >= 2);
  const genuine = hasValidMarkers && fp.itemCount >= 2 && Boolean(fp.id);

  if (!genuine) {
    const reasons = [];
    if (!hasValidMarkers) reasons.push('missing structural document markers');
    if (fp.itemCount < 2) reasons.push(`only ${fp.itemCount} item(s) detected`);
    if (!fp.id) reasons.push('no fingerprint ID or readable text');
    flags.push(`Failed authenticity check (${reasons.join(', ')})`);
  }
  if (fp.isBlockId && minBlockId > 0 && Number(fp.id) < minBlockId) {
    flags.push('Possible stale document (low Block ID)');
  }
  const declaredMatch = rules.declaredItemCountPattern ? text.match(new RegExp(rules.declaredItemCountPattern, 'i')) : null;
  if (declaredMatch && Number(declaredMatch[1]) > 0 && fp.itemCount < Number(declaredMatch[1]) - 2) {
    flags.push(`Incomplete document (${fp.itemCount}/${declaredMatch[1]} items found)`);
  }
  if (loaded.brokenImages > 0) flags.push(`Missing ${loaded.brokenImages} diagram image(s)`);
  return { genuine: genuine, flags: flags };
}

function extractCategoryFromBanner(text) {
  const pat = PIPELINE_CONFIG.documentRules.categoryBannerPattern;
  if (!pat) return '';
  const m = text.match(new RegExp(pat, 'i'));
  return m && m[1] ? m[1].trim().replace(/\w\S*/g, w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()) : '';
}

function matchesCategorySmart(headerText, categoryCode, expectedName) {
  const codeKey = String(categoryCode || '').trim().toUpperCase();
  const normName = expectedName.toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
  if (codeKey && codeKey !== 'UNLISTED' && new RegExp(escapeRegex_(codeKey), 'i').test(headerText)) return true;

  const matchesPhrase = (phrase) => {
    const escaped = escapeRegex_(phrase).replace(/\s+/g, '\\s+');
    const boundarySuffix = /\bi$/i.test(phrase) ? '\\b(?!\\s*i\\b)' : '\\b';
    return new RegExp('\\b' + escaped + boundarySuffix, 'i').test(headerText);
  };
  if (normName && matchesPhrase(normName)) return true;
  for (const alt of getCategoryAliases_(codeKey)) { if (matchesPhrase(alt)) return true; }

  const stopWords = new Set(['and', 'the', 'to', 'of', 'in', 'for', 'i', 'ii', '1', '2']);
  const keywords = normName.split(' ').filter(w => w.length > 2 && !stopWords.has(w));
  if (keywords.length >= 2) {
    const hits = keywords.filter(w => new RegExp('\\b' + escapeRegex_(w) + '\\b', 'i').test(headerText)).length;
    if (hits / keywords.length >= 0.75) return true;
  }
  return false;
}

function detectCategoryFromList(categoryList, headerSlice) {
  if (!headerSlice) return null;
  for (const c of categoryList) {
    if (c.code && c.code !== 'UNLISTED' && new RegExp(escapeRegex_(c.code), 'i').test(headerSlice)) return c;
  }

  const candidates = [];
  categoryList.forEach(c => {
    const normName = c.name.toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
    if (normName) candidates.push({ cat: c, phrase: normName });
    getCategoryAliases_(c.code.toUpperCase()).forEach(alt => candidates.push({ cat: c, phrase: alt }));
  });
  candidates.sort((a, b) => b.phrase.length - a.phrase.length);

  for (const item of candidates) {
    const escaped = escapeRegex_(item.phrase).replace(/\s+/g, '\\s+');
    const boundarySuffix = /\bi$/i.test(item.phrase) ? '\\b(?!\\s*i\\b)' : '\\b';
    if (new RegExp('\\b' + escaped + boundarySuffix, 'i').test(headerSlice)) return item.cat;
  }

  const stopWords = new Set(['and', 'the', 'to', 'of', 'in', 'for', 'i', 'ii', '1', '2']);
  let best = null, bestScore = 0, bestHits = 0;
  categoryList.forEach(c => {
    const normName = c.name.toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
    const keywords = normName.split(' ').filter(w => w.length > 2 && !stopWords.has(w));
    if (keywords.length < 2) return;
    const hits = keywords.filter(w => new RegExp('\\b' + escapeRegex_(w) + '\\b', 'i').test(headerSlice)).length;
    const score = hits / keywords.length;
    if (score >= 0.75 && (score > bestScore || (score === bestScore && hits > bestHits))) {
      bestScore = score; bestHits = hits; best = c;
    }
  });
  return best;
}

// ===================== DUPLICATE LOCKING & UTILITIES =====================
function getColumnSet(sheet, colIndex) {
  const set = new Set();
  if (!sheet || sheet.getLastRow() < 2) return set;
  sheet.getRange(2, colIndex, sheet.getLastRow() - 1, 1).getValues().forEach(r => { const v = String(r[0]).trim(); if (v) set.add(v); });
  return set;
}

function isDuplicateFingerprint(ss, fingerprintId) {
  const target = String(fingerprintId).trim();
  if (!target) return false;
  if (getColumnSet(ss.getSheetByName(BLOCKED_IDS_SHEET_NAME), 1).has(target)) return true;
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!masterSheet || masterSheet.getLastRow() < 2) return false;
  return masterSheet.getRange(2, 4, masterSheet.getLastRow() - 1, 5).getValues().some(r => {
    const st = String(r[0]).trim().toLowerCase();
    return (st === 'verified' || st === '1 collected') && (String(r[2]).trim() === target || String(r[4]).trim() === target);
  });
}

function logRejection(ss, timestamp, category, docId, reason) {
  const rejSheet = ss.getSheetByName(REJECTED_SHEET_NAME);
  if (rejSheet) rejSheet.appendRow([timestamp, category, docId || '', reason]);
}

function extractAllDriveFileIds(nv) {
  const ids = [], seen = new Set();
  Object.keys(nv).forEach(key => {
    const raw = nv[key] ? String(nv[key][0]) : '';
    if (!raw.includes('drive.google.com')) return;
    raw.split(',').forEach(chunk => {
      const specific = chunk.trim().match(/(?:id=|\/d\/)([-\w]{25,})/);
      const fallback = chunk.trim().match(/[-\w]{25,}/);
      const id = specific ? specific[1] : (fallback ? fallback[0] : '');
      if (id && !seen.has(id)) { seen.add(id); ids.push(id); }
    });
  });
  return ids;
}

function sanitizeFileNamePart(str) {
  return String(str || '').replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim();
}

function getUniqueFilename(folder, baseName, extension) {
  let candidate = baseName + extension, counter = 2;
  while (folder.getFilesByName(candidate).hasNext()) { candidate = `${baseName} (${counter})${extension}`; counter++; }
  return candidate;
}

function escapeHtml(str) {
  return String(str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function escapeRegex_(str) {
  return String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ===================== EVENT-DRIVEN HTML ALERT ENGINE =====================
function sendPipelineNotification(alertEmail, subject, plainBody, htmlBody) {
  if (!alertEmail) return;
  MailApp.sendEmail({ to: alertEmail, subject: subject, body: plainBody, htmlBody: htmlBody });
}

function sendManualReviewEmail(alertEmail, category, status, docId, reason, fileLink, sheetUrl) {
  sendPipelineNotification(
    alertEmail,
    `[Review Needed] ${status}: ${category}`,
    `Manual Verification Needed (${status})\nCategory: ${category}\nFingerprint ID: ${docId}\nReason: ${reason}\nPreview PDF: ${fileLink}\nSheet: ${sheetUrl}`,
    `<div style="font-family:Arial,sans-serif;color:#222;line-height:1.5;max-width:600px;">
      <h2 style="color:#b71c1c;">Manual Verification Needed (${escapeHtml(status)})</h2>
      <p><b>Category:</b> ${escapeHtml(category)}<br><b>Fingerprint ID:</b> ${escapeHtml(docId)}<br><b>Auto-Check:</b> ${escapeHtml(reason)}</p>
      <p>${fileLink ? `<a href="${escapeHtml(fileLink)}" style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:4px;margin-right:8px;">Preview PDF</a>` : ''}
      <a href="${escapeHtml(sheetUrl)}" style="display:inline-block;padding:10px 16px;background:#34a853;color:#fff;text-decoration:none;border-radius:4px;">Open Master Sheet</a></p>
    </div>`
  );
}

function sendUnlistedCategoryApprovalEmail(alertEmail, code, proposedName, submittedName, bannerName, docId, flags, fileLink, sheetUrl, rowNum) {
  const flagSummary = flags.length > 0 ? flags.join(' | ') : 'Verified document structure';
  sendPipelineNotification(
    alertEmail,
    `[Unlisted Category Approval] ${code} — ${proposedName}`,
    `Unlisted category staged on Master Row ${rowNum}.\nCode: ${code}\nSubmitted: ${submittedName}\nHeader: ${bannerName}\nFingerprint ID: ${docId}\nPreview: ${fileLink}\nSheet: ${sheetUrl}`,
    `<div style="font-family:Arial,sans-serif;color:#222;line-height:1.5;max-width:620px;">
      <h2 style="color:#1a73e8;">Unlisted Category — Approval Needed (Row ${rowNum})</h2>
      <p><b>Proposed Code:</b> ${escapeHtml(code)}<br><b>Submitted Name:</b> ${escapeHtml(submittedName || '(blank)')}<br><b>Header Banner:</b> ${escapeHtml(bannerName || '(none)')}<br><b>Fingerprint ID:</b> ${escapeHtml(docId)}<br><b>Auto-Check:</b> ${escapeHtml(flagSummary)}</p>
      <p>${fileLink ? `<a href="${escapeHtml(fileLink)}" style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:4px;margin-right:8px;">Preview PDF</a>` : ''}
      <a href="${escapeHtml(sheetUrl)}" style="display:inline-block;padding:10px 16px;background:#34a853;color:#fff;text-decoration:none;border-radius:4px;">Open Master (Row ${rowNum})</a></p>
      <p style="font-size:12px;color:#555;">Set Status to <b>Verified</b> to promote & file, or <b>Reject</b> to remove Row ${rowNum}.</p>
    </div>`
  );
}

function testEmailAlert() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  sendUnlistedCategoryApprovalEmail(
    cfg.alertEmail, 'CAT999', 'Sample Unlisted Category', 'Sample Unlisted Category',
    'Sample Unlisted Category', 'ID:1000000000001', [], 'https://drive.google.com', ss.getUrl(), 8
  );
  Logger.log('Test alert email dispatched to ' + cfg.alertEmail);
}

// =========================================================================================
// ================= RESUMABLE BULK LEGACY CRAWLER + IN-MEMORY PDF CHUNKER =================
// =========================================================================================

async function previewBulkIndexDrive() {
  await runBulkArchiveCrawler_(true);
}

async function runBulkIndexDrive() {
  clearBulkResumeTriggers_();
  await runBulkArchiveCrawler_(false);
}

async function resumeBulkIndexDrive_() {
  clearBulkResumeTriggers_();
  await runBulkArchiveCrawler_(false);
}

function stopBulkAutoResume() {
  const count = clearBulkResumeTriggers_();
  Logger.log(`Stopped & deleted ${count} bulk auto-resume trigger(s).`);
}

function resetBulkIndexLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(BULK_LOG_SHEET_NAME);
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }
  Logger.log('Bulk Index Log cleared — next run will scan from scratch.');
}

async function runBulkArchiveCrawler_(dryRun) {
  const startTime = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig(ss);
  const masterCategories = getMasterCategoriesList(ss);

  if (!cfg.rootFolderId) throw new Error('Archive Root Folder ID is missing in Config tab.');

  let logSheet = ss.getSheetByName(BULK_LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(BULK_LOG_SHEET_NAME);
    logSheet.getRange('A1:N1').setValues([[
      'Timestamp', 'Mode', 'Cycle', 'Batch', 'Target Group', 'Original Name',
      'New Name', 'File Size (MB)', 'Blocks Found', 'Categories Detected (Codes)',
      'IDs Locked', 'File ID', 'File URL', 'Status'
    ]]);
    logSheet.getRange('A1:N1').setFontWeight('bold').setBackground('#37474f').setFontColor('#ffffff');
    logSheet.setFrozenRows(1);
    logSheet.autoResizeColumns(1, 14);
  }

  const processedFileIds = new Set();
  const seenVariantKeys = new Set();
  if (!dryRun && logSheet.getLastRow() >= 2) {
    logSheet.getRange(2, 2, logSheet.getLastRow() - 1, 13).getValues().forEach(r => {
      if (String(r[0]).trim() !== 'LIVE') return;
      const fid = String(r[10]).trim();
      if (fid) processedFileIds.add(fid);
      if (Number(r[7]) >= 2) {
        const varM = String(r[5]).match(/\b(Variant\s*[AB])\b/i);
        const vKey = `${r[1]}|${r[2]}|${r[3]}|${varM ? varM[1] : 'STD'}`.toLowerCase();
        seenVariantKeys.add(vKey);
      }
    });
  }

  const blockedSheet = ss.getSheetByName(BLOCKED_IDS_SHEET_NAME);
  const existingBlockedIds = getColumnSet(blockedSheet, 1);
  const rootFolder = DriveApp.getFolderById(cfg.rootFolderId);
  const queue = collectPdfQueue_(rootFolder, cfg);

  let scannedCount = 0, skippedCount = 0, totalIdsLocked = 0, pausedEarly = false;
  const maxRuntime = PIPELINE_CONFIG.crawler.maxRuntimeMs || (4 * 60 * 1000);

  for (let idx = 0; idx < queue.length; idx++) {
    const item = queue[idx];
    const fileId = item.file.getId();

    if (!dryRun && processedFileIds.has(fileId)) {
      skippedCount++;
      continue;
    }

    if (Date.now() - startTime > maxRuntime) {
      pausedEarly = true;
      if (!dryRun) scheduleBulkResumeTrigger_();
      Logger.log(`Paused safely at runtime limit (${scannedCount} scanned, ${queue.length - idx} remaining).`);
      break;
    }

    const res = await processSingleArchivePdf_(item, masterCategories, existingBlockedIds, blockedSheet, seenVariantKeys, dryRun);
    totalIdsLocked += res.idsLocked;
    scannedCount++;

    logSheet.appendRow([
      new Date().toLocaleString(),
      dryRun ? 'PREVIEW' : 'LIVE',
      item.cycle,
      item.batch,
      res.targetGroup,
      res.originalName,
      res.newName,
      res.sizeMb,
      res.blocksCount,
      res.detectedCodes.join(', '),
      res.idsLocked,
      fileId,
      item.file.getUrl(),
      res.status
    ]);
    SpreadsheetApp.flush();
  }

  if (!dryRun && !pausedEarly) {
    clearBulkResumeTriggers_();
    const auditRes = generateGapAuditExcelReport();
    sendBulkIndexSummaryEmail_(cfg.alertEmail, { scannedCount, skippedCount, totalIdsLocked, totalFiles: queue.length }, auditRes, ss.getUrl());
    Logger.log(`Bulk index complete. Scanned: ${scannedCount} | Skipped: ${skippedCount} | IDs Locked: ${totalIdsLocked}`);
  } else {
    Logger.log(`${dryRun ? '[PREVIEW]' : '[LIVE PARTIAL]'} Scanned: ${scannedCount} | Skipped: ${skippedCount} | IDs Locked: ${totalIdsLocked}`);
  }
}

function collectPdfQueue_(rootFolder, cfg) {
  const queue = [];
  const cycleIter = rootFolder.getFolders();
  while (cycleIter.hasNext()) {
    const cycleFolder = cycleIter.next();
    const cycleName = cycleFolder.getName().trim();
    if (cycleName === PIPELINE_CONFIG.stagingFolderName || cycleName === PIPELINE_CONFIG.auditReportsFolderName) continue;

    const batchIter = cycleFolder.getFolders();
    while (batchIter.hasNext()) {
      const batchFolder = batchIter.next();
      const batchName = batchFolder.getName().trim();
      if (PIPELINE_CONFIG.skipActiveCycleOnBulkScan &&
          cycleName.toLowerCase() === cfg.cycle.toLowerCase() &&
          batchName.toLowerCase() === cfg.batch.toLowerCase()) {
        continue;
      }

      const rootFiles = batchFolder.getFiles();
      while (rootFiles.hasNext()) {
        const f = rootFiles.next();
        if (isPdfFile_(f)) queue.push({ file: f, parentFolder: batchFolder, batchFolder: batchFolder, cycle: cycleName, batch: batchName, group: '' });
      }

      const groupIter = batchFolder.getFolders();
      while (groupIter.hasNext()) {
        const groupFolder = groupIter.next();
        const groupName = groupFolder.getName().trim();
        const groupFiles = groupFolder.getFiles();
        while (groupFiles.hasNext()) {
          const f = groupFiles.next();
          if (isPdfFile_(f)) queue.push({ file: f, parentFolder: groupFolder, batchFolder: batchFolder, cycle: cycleName, batch: batchName, group: groupName });
        }
      }
    }
  }
  return queue;
}

function isPdfFile_(file) {
  return String(file.getMimeType() || '').toLowerCase() === 'application/pdf' || file.getName().toLowerCase().endsWith('.pdf');
}

function loadPdfLib_() {
  if (CACHED_PDFLIB_) return CACHED_PDFLIB_;
  if (typeof globalThis.setTimeout === 'undefined') {
    globalThis.setTimeout = function(fn) { fn(); return 0; };
    globalThis.clearTimeout = function() {};
  }
  if (typeof globalThis.self === 'undefined') globalThis.self = globalThis;
  if (typeof globalThis.window === 'undefined') globalThis.window = globalThis;

  const jsCode = UrlFetchApp.fetch(PIPELINE_CONFIG.crawler.pdfLibCdnUrl, { muteHttpExceptions: false }).getContentText();
  (0, eval)(jsCode);
  if (!globalThis.PDFLib) throw new Error('pdf-lib failed to initialize in V8 runtime');
  CACHED_PDFLIB_ = globalThis.PDFLib;
  return CACHED_PDFLIB_;
}

function ocrPdfBlobViaDrive_(pdfBlob) {
  let tempDocId = null;
  try {
    const tempDoc = Drive.Files.create(
      { name: 'TEMP_CHUNK_OCR_' + Date.now(), mimeType: 'application/vnd.google-apps.document' },
      pdfBlob
    );
    tempDocId = tempDoc.id;
    return DocumentApp.openById(tempDocId).getBody().getText();
  } catch (err) {
    return '';
  } finally {
    if (tempDocId) { try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e) {} }
  }
}

async function extractFullPdfTextSmart_(file) {
  const sizeBytes = file.getSize();
  const cCfg = PIPELINE_CONFIG.crawler;
  if (sizeBytes <= cCfg.ocrChunkThresholdBytes) {
    return { text: extractTextFromPdfViaDrive(file.getId()), chunkInfo: 'Direct OCR' };
  }

  try {
    const PDFLib = loadPdfLib_();
    const rawBytes = file.getBlob().getBytes();
    const srcDoc = await PDFLib.PDFDocument.load(new Uint8Array(rawBytes), { ignoreEncryption: true });
    const totalPages = srcDoc.getPageCount();
    const sizeMb = sizeBytes / (1024 * 1024);

    const targetChunks = Math.max(2, Math.ceil(sizeMb / (cCfg.targetChunkSizeMb || 1.3)));
    const pagesPerChunk = Math.max(cCfg.minPagesPerChunk || 4, Math.min(cCfg.maxPagesPerChunk || 20, Math.ceil(totalPages / targetChunks)));

    const renderRangeText = async (startPage, endPage, depth) => {
      const chunkDoc = await PDFLib.PDFDocument.create();
      const pageIndices = [];
      for (let p = startPage; p < endPage; p++) pageIndices.push(p);
      const copiedPages = await chunkDoc.copyPages(srcDoc, pageIndices);
      copiedPages.forEach(pg => chunkDoc.addPage(pg));

      const outUint8 = await chunkDoc.save();
      const signed = new Array(outUint8.length);
      for (let i = 0; i < outUint8.length; i++) signed[i] = outUint8[i] > 127 ? outUint8[i] - 256 : outUint8[i];
      const blob = Utilities.newBlob(signed, MimeType.PDF, `chunk_${startPage}_${endPage}.pdf`);

      const chunkText = ocrPdfBlobViaDrive_(blob);
      if (chunkText && chunkText.length > 30) return chunkText;

      if (depth < 1 && (endPage - startPage) >= 4) {
        const mid = Math.floor((startPage + endPage) / 2);
        const left = await renderRangeText(startPage, mid, depth + 1);
        const right = await renderRangeText(mid, endPage, depth + 1);
        return left + '\n' + right;
      }
      return '';
    };

    const parts = [];
    let chunksUsed = 0;
    for (let start = 0; start < totalPages; start += pagesPerChunk) {
      const end = Math.min(totalPages, start + pagesPerChunk);
      const t = await renderRangeText(start, end, 0);
      if (t) parts.push(t);
      chunksUsed++;
    }

    const combined = parts.join('\n');
    if (combined.length > 100) {
      return { text: combined, chunkInfo: `Auto-chunked (${totalPages}p in ${chunksUsed} chunks)` };
    }
  } catch (err) {
    Logger.log(`pdf-lib chunking fallback for "${file.getName()}": ${err.message}`);
  }

  return { text: extractTextFromPdfViaDrive(file.getId()), chunkInfo: 'Direct OCR (fallback)' };
}

async function processSingleArchivePdf_(item, masterCategories, existingBlockedIds, blockedSheet, seenVariantKeys, dryRun) {
  const file = item.file;
  const originalName = file.getName();
  const sizeMb = Number((file.getSize() / (1024 * 1024)).toFixed(2));
  const extracted = await extractFullPdfTextSmart_(file);
  const text = extracted.text;

  if (!text || text.length < 80) {
    const strippedName = originalName.replace(/^copy\s+of\s+/i, '').trim();
    if (!dryRun && strippedName && strippedName !== originalName) {
      file.setName(getUniqueFilename(item.parentFolder, strippedName.replace(/\.pdf$/i, ''), '.pdf'));
    }
    return {
      originalName, newName: strippedName, targetGroup: item.group || 'Unsorted_Review',
      sizeMb, blocksCount: 0, detectedCodes: [], idsLocked: 0,
      status: `Unreadable OCR (${sizeMb} MB — scanned or encrypted PDF)`
    };
  }

  const blocks = extractAllBlocksFromText_(text);
  const variantTag = detectBulkVariant_(text, originalName);
  const cycleLabel = variantTag ? `${item.cycle} ${variantTag}` : item.cycle;
  const lockCycleLabel = variantTag ? `${item.cycle} (${variantTag})` : item.cycle;

  const idsToAppend = [];
  const detectedCodesSet = new Set();
  let targetBaseName = '';
  let targetGroup = item.group || '';
  let variantNote = '';

  if (blocks.length >= 2) {
    const groupVotes = {};
    (PIPELINE_CONFIG.groups || []).forEach(g => { groupVotes[g] = 0; });

    blocks.forEach(blk => {
      const matched = detectCategoryFromList(masterCategories, blk.headingSlice);
      if (matched) {
        detectedCodesSet.add(matched.code);
        if (groupVotes[matched.group] !== undefined) groupVotes[matched.group]++;
      }
      const catLabel = matched ? `${matched.code} - ${matched.name}` : (blk.bannerName || 'Combined Booklet Section');
      if (blk.blockId && !existingBlockedIds.has(blk.blockId)) {
        idsToAppend.push([blk.blockId, item.batch, lockCycleLabel, catLabel]);
        existingBlockedIds.add(blk.blockId);
      }
      if (blk.minItemId && !existingBlockedIds.has(blk.minItemId)) {
        idsToAppend.push([blk.minItemId, item.batch, lockCycleLabel, catLabel]);
        existingBlockedIds.add(blk.minItemId);
      }
    });

    const headerGroup = detectGroupFromHeader_(text);
    const votedGroup = Object.keys(groupVotes).sort((a, b) => groupVotes[b] - groupVotes[a])[0];
    if (!targetGroup || targetGroup === 'Unsorted_Review') {
      targetGroup = headerGroup || (groupVotes[votedGroup] > 0 ? votedGroup : 'Combined');
    }

    targetBaseName = `${sanitizeFileNamePart(targetGroup)} Combined Booklet - ${item.batch} - ${cycleLabel}`;
    const variantKey = `${item.cycle}|${item.batch}|${targetGroup}|${variantTag || 'STD'}`.toLowerCase();
    if (seenVariantKeys.has(variantKey)) {
      variantNote = ' | Duplicate variant copy detected (IDs locked)';
    } else {
      seenVariantKeys.add(variantKey);
    }
  } else {
    const headerSlice = buildCategoryHeaderSlice(text);
    const matched = detectCategoryFromList(masterCategories, headerSlice);
    const bannerCat = extractCategoryFromBanner(text);
    if (matched) detectedCodesSet.add(matched.code);

    const categoryName = matched ? matched.name : (bannerCat || originalName.replace(/^copy\s+of\s+/i, '').replace(/\.pdf$/i, '').trim());
    const catLabel = matched ? `${matched.code} - ${matched.name}` : categoryName;

    if (!targetGroup || targetGroup === 'Unsorted_Review') {
      targetGroup = (matched ? matched.group : '') || detectGroupFromHeader_(text) || 'Unsorted_Review';
    }

    if (blocks.length === 1) {
      const blk = blocks[0];
      if (blk.blockId && !existingBlockedIds.has(blk.blockId)) {
        idsToAppend.push([blk.blockId, item.batch, lockCycleLabel, catLabel]);
        existingBlockedIds.add(blk.blockId);
      }
      if (blk.minItemId && !existingBlockedIds.has(blk.minItemId)) {
        idsToAppend.push([blk.minItemId, item.batch, lockCycleLabel, catLabel]);
        existingBlockedIds.add(blk.minItemId);
      }
    } else {
      const fp = extractDocumentFingerprint(text);
      if (fp.id && !existingBlockedIds.has(fp.id)) {
        idsToAppend.push([fp.id, item.batch, lockCycleLabel, catLabel]);
        existingBlockedIds.add(fp.id);
      }
    }

    targetBaseName = `${sanitizeFileNamePart(categoryName)} - ${item.batch} - ${cycleLabel}`;
  }

  if (!dryRun && idsToAppend.length > 0 && blockedSheet) {
    blockedSheet.getRange(blockedSheet.getLastRow() + 1, 1, idsToAppend.length, 4).setValues(idsToAppend);
  }

  let destFolder = item.parentFolder;
  let movedNote = '';
  const needsMove = !item.group || (item.group === 'Unsorted_Review' && targetGroup !== 'Unsorted_Review');
  if (needsMove) {
    if (dryRun) {
      movedNote = ` | Would move -> ${targetGroup}/`;
    } else {
      destFolder = getOrCreateSubfolder(item.batchFolder, targetGroup);
      file.moveTo(destFolder);
      movedNote = ` | Moved -> ${targetGroup}/`;
    }
  }

  const desiredName = targetBaseName + '.pdf';
  let finalName = originalName;
  let renameNote = '';
  if (originalName.toLowerCase() !== desiredName.toLowerCase()) {
    if (dryRun) {
      finalName = desiredName;
      renameNote = ' | Would rename';
    } else {
      finalName = getUniqueFilename(destFolder, targetBaseName, '.pdf');
      file.setName(finalName);
      renameNote = ' | Renamed';
    }
  }

  const modeTag = blocks.length >= 2 ? `Combined (${blocks.length} blocks)` : 'Single';
  return {
    originalName,
    newName: finalName,
    targetGroup,
    sizeMb,
    blocksCount: Math.max(1, blocks.length),
    detectedCodes: [...detectedCodesSet],
    idsLocked: idsToAppend.length,
    status: `${modeTag} [${extracted.chunkInfo}]${movedNote}${renameNote}${variantNote}`
  };
}

function extractAllBlocksFromText_(text) {
  const blocks = [];
  const rules = PIPELINE_CONFIG.documentRules;
  if (!rules.blockIdPattern) return blocks;

  const matches = [...text.matchAll(new RegExp(rules.blockIdPattern, 'gi'))];
  for (let i = 0; i < matches.length; i++) {
    const m = matches[i];
    const blockId = m[1].trim();
    const startIdx = m.index;
    const endIdx = i + 1 < matches.length ? matches[i + 1].index : text.length;
    const preText = text.slice(Math.max(0, startIdx - 250), startIdx);
    const chunk = text.slice(startIdx, endIdx);

    const itemMatches = rules.explicitItemIdPattern
      ? [...chunk.matchAll(new RegExp(rules.explicitItemIdPattern, 'gi'))].map(q => q[1].trim())
      : [];
    let minItemId = '';
    if (itemMatches.length > 0) {
      const uniqueItems = [...new Set(itemMatches)].sort((a, b) => (a.length - b.length) || a.localeCompare(b));
      minItemId = 'ID:' + uniqueItems[0];
    }

    const bannerName = extractCategoryFromBanner(chunk);
    const headingSlice = (preText + ' ' + chunk.slice(0, 900)).toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ');
    blocks.push({ blockId, minItemId, bannerName, headingSlice });
  }
  return blocks;
}

function detectBulkVariant_(text, fileName) {
  const fromText = detectVariantFromText(text);
  if (fromText) return fromText;
  const lowerFile = String(fileName || '').toLowerCase();
  if (/(?:^|[_\-\s])(variant[_\-\s]?a|set[_\-\s]?a)(?:[_\-\s\.]|$)/.test(lowerFile)) return 'Variant A';
  if (/(?:^|[_\-\s])(variant[_\-\s]?b|set[_\-\s]?b)(?:[_\-\s\.]|$)/.test(lowerFile)) return 'Variant B';
  return '';
}

function detectGroupFromHeader_(text) {
  const topHeader = String(text || '').slice(0, 1500);
  for (const g of (PIPELINE_CONFIG.groups || [])) {
    if (new RegExp('\\b' + escapeRegex_(g) + '\\b', 'i').test(topHeader)) return g;
  }
  return '';
}

function scheduleBulkResumeTrigger_() {
  clearBulkResumeTriggers_();
  ScriptApp.newTrigger('resumeBulkIndexDrive_').timeBased().after(PIPELINE_CONFIG.crawler.resumeDelayMs || 60000).create();
}

function clearBulkResumeTriggers_() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'resumeBulkIndexDrive_') { ScriptApp.deleteTrigger(t); removed++; }
  });
  return removed;
}

// =========================================================================================
// =============== GAP AUDIT TAB + STANDALONE 2-TAB EXCEL (.XLSX) EXPORTER =================
// =========================================================================================

function generateGapAuditExcelReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const audit = buildGapAuditData_(ss);

  let auditSheet = ss.getSheetByName(MISSING_AUDIT_SHEET_NAME);
  if (!auditSheet) auditSheet = ss.insertSheet(MISSING_AUDIT_SHEET_NAME);
  safeClearSheet(auditSheet);

  auditSheet.getRange('A1:G1').setValues([['Batch', 'Cycle', 'Group', 'Category Code', 'Category Name', 'Status', 'Action Notes']]);
  auditSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#b71c1c').setFontColor('#ffffff');
  if (audit.missingRows.length > 0) {
    auditSheet.getRange(2, 1, audit.missingRows.length, 7).setValues(audit.missingRows);
  } else {
    auditSheet.getRange('A2').setValue('Zero missing items across all indexed batches.');
  }
  auditSheet.setFrozenRows(1);
  auditSheet.autoResizeColumns(1, 7);

  const dateStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const xlsxName = `Archive_Gap_Audit_${dateStamp}.xlsx`;
  const reportsFolder = getOrCreateSubfolder(DriveApp.getRootFolder(), PIPELINE_CONFIG.auditReportsFolderName);

  let tempSs = null;
  let excelUrl = '';
  try {
    tempSs = SpreadsheetApp.create('TEMP_GAP_AUDIT_' + Date.now());

    const sh1 = tempSs.getSheets()[0];
    sh1.setName('Missing Items');
    sh1.getRange('A1:G1').setValues([['Batch', 'Cycle', 'Group', 'Category Code', 'Category Name', 'Status', 'Action Notes']]);
    sh1.getRange('A1:G1').setFontWeight('bold').setBackground('#b71c1c').setFontColor('#ffffff');
    if (audit.missingRows.length > 0) {
      sh1.getRange(2, 1, audit.missingRows.length, 7).setValues(audit.missingRows);
    } else {
      sh1.getRange('A2').setValue('No missing items found.');
    }
    sh1.setFrozenRows(1);
    sh1.autoResizeColumns(1, 7);

    const sh2 = tempSs.insertSheet('Coverage Matrix');
    const matrixHeaders = ['Group', 'Category Code', 'Category Name'].concat(audit.cycleColumns.map(c => c.label));
    sh2.getRange(1, 1, 1, matrixHeaders.length).setValues([matrixHeaders]);
    sh2.getRange(1, 1, 1, matrixHeaders.length).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    if (audit.matrixRows.length > 0) {
      sh2.getRange(2, 1, audit.matrixRows.length, matrixHeaders.length).setValues(audit.matrixRows);
      sh2.getRange(audit.matrixRows.length + 1, 1, 1, matrixHeaders.length).setFontWeight('bold').setBackground('#e2e8f0');
    }
    sh2.setFrozenRows(1);
    sh2.setFrozenColumns(3);
    sh2.autoResizeColumns(1, matrixHeaders.length);

    SpreadsheetApp.flush();

    const exportUrl = `https://docs.google.com/spreadsheets/d/${tempSs.getId()}/export?format=xlsx`;
    const resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });

    if (resp.getResponseCode() === 200) {
      const xlsxBlob = resp.getBlob().setName(getUniqueFilename(reportsFolder, xlsxName.replace(/\.xlsx$/i, ''), '.xlsx'));
      const savedExcel = reportsFolder.createFile(xlsxBlob);
      excelUrl = savedExcel.getUrl();
      DriveApp.getFileById(tempSs.getId()).setTrashed(true);
    } else {
      const fallbackFile = DriveApp.getFileById(tempSs.getId());
      fallbackFile.setName(`Archive_Gap_Audit_${dateStamp}`);
      fallbackFile.moveTo(reportsFolder);
      excelUrl = fallbackFile.getUrl();
    }
  } catch (err) {
    Logger.log('Excel export error: ' + err.message);
    if (tempSs) { try { DriveApp.getFileById(tempSs.getId()).setTrashed(true); } catch (e) {} }
  }

  if (excelUrl) {
    upsertFormLinkRow(ss, `8. Gap Audit Excel Report (.xlsx — inside ${PIPELINE_CONFIG.auditReportsFolderName})`, excelUrl);
  }

  Logger.log(`Gap audit complete. Missing entries: ${audit.missingRows.length} across ${audit.cycleColumns.length} batch-cycle drive(s).`);
  return { missingCount: audit.missingRows.length, cycleCount: audit.cycleColumns.length, excelUrl: excelUrl };
}

function buildGapAuditData_(ss) {
  const categories = getMasterCategoriesList(ss).filter(c => c.code && c.code !== 'UNLISTED');
  const validCodes = new Set(categories.map(c => c.code.toUpperCase()));

  const bucketMap = {};
  const addFound = (batchRaw, cycleRaw, codeRaw, tag) => {
    const batch = String(batchRaw || '').trim().toLowerCase();
    const baseCycle = String(cycleRaw || '').replace(/\s*\((?:Variant\s*[AB2]|Set\s*[AB2])\)/gi, '').replace(/\s+Variant\s*[AB2]$/i, '').trim();
    const code = String(codeRaw || '').trim().toUpperCase();
    if (!batch || !baseCycle) return;
    const key = `${batch}|${baseCycle.toLowerCase()}`;
    if (!bucketMap[key]) bucketMap[key] = { batch, cycle: baseCycle, foundCodes: {} };
    if (code && validCodes.has(code)) {
      if (!bucketMap[key].foundCodes[code]) bucketMap[key].foundCodes[code] = new Set();
      bucketMap[key].foundCodes[code].add(tag || 'Found');
    }
  };

  const bulkSheet = ss.getSheetByName(BULK_LOG_SHEET_NAME);
  if (bulkSheet && bulkSheet.getLastRow() >= 2) {
    const bRows = bulkSheet.getRange(2, 2, bulkSheet.getLastRow() - 1, 9).getValues();
    const hasLive = bRows.some(r => String(r[0]).trim() === 'LIVE');
    bRows.forEach(r => {
      const mode = String(r[0]).trim();
      if (hasLive && mode !== 'LIVE') return;
      const cycle = String(r[1]).trim(), batch = String(r[2]).trim(), codesStr = String(r[8]).trim();
      const isCombined = Number(r[7]) >= 2;
      if (!codesStr) { addFound(batch, cycle, '', ''); return; }
      codesStr.split(',').forEach(c => addFound(batch, cycle, c.trim(), isCombined ? 'Combined PDF' : 'Single PDF'));
    });
  }

  const blockedSheet = ss.getSheetByName(BLOCKED_IDS_SHEET_NAME);
  if (blockedSheet && blockedSheet.getLastRow() >= 2) {
    blockedSheet.getRange(2, 2, blockedSheet.getLastRow() - 1, 3).getValues().forEach(r => {
      const code = String(r[2] || '').split(' - ')[0].trim();
      addFound(r[0], r[1], code, 'Locked ID');
    });
  }

  const histSheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  if (histSheet && histSheet.getLastRow() >= 2) {
    histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 5).getValues().forEach(r => {
      addFound(r[0], r[1], r[4], 'History');
    });
  }

  const cfg = getConfig(ss);
  const masterSheet = ss.getSheetByName(MASTER_SHEET_NAME);
  if (masterSheet && masterSheet.getLastRow() >= 2) {
    masterSheet.getRange(2, 2, masterSheet.getLastRow() - 1, 3).getValues().forEach(r => {
      const st = String(r[2] || '').trim().toLowerCase();
      if (st === 'verified' || st === '1 collected') addFound(cfg.batch, cfg.cycle, r[0], 'Active Master');
    });
  }

  const cycleOrder = (cy) => {
    const idx = (PIPELINE_CONFIG.cycles || []).findIndex(c => c.toLowerCase() === cy.toLowerCase());
    return idx >= 0 ? idx : 99;
  };
  const cycleColumns = Object.values(bucketMap)
    .sort((a, b) => a.batch.localeCompare(b.batch) || (cycleOrder(a.cycle) - cycleOrder(b.cycle)))
    .map(b => ({ key: `${b.batch}|${b.cycle.toLowerCase()}`, batch: b.batch, cycle: b.cycle, label: `${b.batch.toUpperCase()} — ${b.cycle}`, foundCodes: b.foundCodes }));

  const missingRows = [];
  const matrixRows = [];
  const colFoundCounts = new Array(cycleColumns.length).fill(0);

  categories.forEach(c => {
    const codeU = c.code.toUpperCase();
    const row = [c.group, c.code, c.name];
    cycleColumns.forEach((col, cIdx) => {
      const tags = col.foundCodes[codeU];
      if (tags && tags.size > 0) {
        colFoundCounts[cIdx]++;
        row.push(`Found (${[...tags][0]})`);
      } else {
        row.push('MISSING');
        missingRows.push([col.batch.toUpperCase(), col.cycle, c.group, c.code, c.name, 'Missing', 'Verify & upload via Legacy Backfill Form']);
      }
    });
    matrixRows.push(row);
  });

  const groupOrder = (gr) => {
    const idx = (PIPELINE_CONFIG.groups || []).indexOf(gr);
    return idx >= 0 ? idx : 99;
  };
  missingRows.sort((a, b) => a[0].localeCompare(b[0]) || (cycleOrder(a[1]) - cycleOrder(b[1])) || (groupOrder(a[2]) - groupOrder(b[2])) || a[3].localeCompare(b[3]));

  if (cycleColumns.length > 0) {
    matrixRows.push(['TOTAL', `${categories.length} Categories`, 'Collected / Total'].concat(colFoundCounts.map(c => `${c} / ${categories.length}`)));
  }

  return { cycleColumns, missingRows, matrixRows };
}

function sendBulkIndexSummaryEmail_(alertEmail, stats, auditRes, sheetUrl) {
  sendPipelineNotification(
    alertEmail,
    `[Bulk Archive Complete] ${stats.scannedCount} PDFs Indexed | ${auditRes.missingCount} Missing Entries`,
    `Bulk Legacy Archive Indexing Complete.\n\n` +
      `- PDFs scanned: ${stats.scannedCount} (Total in archive: ${stats.totalFiles})\n` +
      `- New Fingerprint IDs locked: ${stats.totalIdsLocked}\n` +
      `- Missing entries across ${auditRes.cycleCount} batch-cycle drive(s): ${auditRes.missingCount}\n\n` +
      `Gap Audit Excel (.xlsx): ${auditRes.excelUrl || PIPELINE_CONFIG.auditReportsFolderName}\n` +
      `Master Sheet: ${sheetUrl}`,
    `<div style="font-family:Arial,sans-serif;color:#222;line-height:1.6;max-width:620px;">
      <h2 style="color:#2e7d32;">Bulk Archive Indexing & Gap Audit Complete</h2>
      <ul>
        <li><b>PDFs Scanned:</b> ${stats.scannedCount} (Skipped: ${stats.skippedCount} | Total in Drive: ${stats.totalFiles})</li>
        <li><b>New Fingerprint IDs Locked:</b> ${stats.totalIdsLocked}</li>
        <li><b>Missing Entries:</b> ${auditRes.missingCount} across ${auditRes.cycleCount} batch-cycle drive(s)</li>
      </ul>
      <p style="margin-top:16px;">
        ${auditRes.excelUrl ? `<a href="${escapeHtml(auditRes.excelUrl)}" style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:4px;font-weight:bold;margin-right:8px;">Open Gap Audit Excel (.xlsx)</a>` : ''}
        <a href="${escapeHtml(sheetUrl)}" style="display:inline-block;padding:10px 16px;background:#34a853;color:#fff;text-decoration:none;border-radius:4px;font-weight:bold;">Open Master Sheet</a>
      </p>
    </div>`
  );
}