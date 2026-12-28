/**
 * Purchase Inbox Consolidator (Google Apps Script)
 *
 * Polls Google Drive for exported Gemini "PURCHASE_LOG" Google Docs,
 * normalizes each block with a deterministic entry_id, inserts them under the
 * `UNPROCESSED` heading in the canonical `Purchase Inbox` Doc, and moves
 * processed temp docs to Trash (disappears from Docs/Drive immediately,
 * recoverable in Drive Trash for 30 days).
 */

// Replace with the Google Doc ID from your Purchase Inbox URL:
// https://docs.google.com/document/d/<YOUR_PURCHASE_INBOX_DOC_ID>/edit
const INBOX_DOC_ID = 'YOUR_PURCHASE_INBOX_DOC_ID';
const ARCHIVE_FOLDER_NAME = 'Purchase Archive';
// Set true to send processed temp docs to Trash (hides them from Google Docs Home & Drive).
// Set false to keep them in the Drive `Purchase Archive` folder instead.
const TRASH_PROCESSED_DOCS = true;

const CANONICAL_KEYS = [
  'entry_id',
  'date',
  'merchant',
  'category',
  'description',
  'amount',
  'payment_method',
  'notes',
  'confidence'
];

/**
 * Main scheduled entry point. Consolidates any new Google Docs containing
 * PURCHASE_LOG blocks into the canonical Purchase Inbox Doc.
 */
function consolidatePurchaseDocs() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('Could not acquire script lock within 30s; skipping this run.');
    return;
  }

  try {
    const archiveFolder = getOrCreateArchiveFolder_(ARCHIVE_FOLDER_NAME);
    const archiveFolderId = archiveFolder.getId();

    const query =
      "mimeType = 'application/vnd.google-apps.document' and " +
      'trashed = false and ' +
      "(title contains 'PURCHASE_LOG' or fullText contains 'PURCHASE_LOG')";

    const files = DriveApp.searchFiles(query);
    const candidateFiles = [];

    while (files.hasNext()) {
      const file = files.next();
      const fileId = file.getId();

      if (fileId === INBOX_DOC_ID) {
        continue;
      }
      if (isFileInFolder_(file, archiveFolderId)) {
        continue;
      }
      candidateFiles.push(file);
    }

    if (candidateFiles.length === 0) {
      Logger.log('No new PURCHASE_LOG docs found.');
      return;
    }

    const inboxDoc = DocumentApp.openById(INBOX_DOC_ID);
    const inboxBody = inboxDoc.getBody();
    const insertIndex = findUnprocessedInsertIndex_(inboxBody);

    if (insertIndex === -1) {
      throw new Error(
        'Could not find UNPROCESSED heading in Purchase Inbox Doc (' +
          INBOX_DOC_ID +
          '). Aborting to protect LIVE BUDGET SNAPSHOT.'
      );
    }

    let currentInsertIndex = insertIndex;
    const existingInboxText = inboxBody.getText();
    const seenEntryIds = {};
    const processedFiles = [];
    let totalInserted = 0;

    for (let f = 0; f < candidateFiles.length; f++) {
      const file = candidateFiles[f];
      const fileId = file.getId();
      const fileName = file.getName();

      let docText = '';
      try {
        docText = DocumentApp.openById(fileId).getBody().getText();
      } catch (err) {
        Logger.log('Skipping unreadable doc ' + fileName + ' (' + fileId + '): ' + err);
        continue;
      }

      if (!isPurchaseExport_(docText)) {
        Logger.log('"' + fileName + '" (' + fileId + ') only mentions PURCHASE_LOG; leaving in place.');
        continue;
      }

      const blocks = extractPurchaseBlocks_(docText);
      if (blocks.length === 0) {
        Logger.log('No valid PURCHASE_LOG blocks parsed from "' + fileName + '" (' + fileId + '); leaving in place.');
        continue;
      }

      for (let b = 0; b < blocks.length; b++) {
        const block = blocks[b];
        const entryId =
          block.fields.entry_id && block.fields.entry_id.trim() !== ''
            ? block.fields.entry_id.trim()
            : computeEntryId_(
                fileId,
                b,
                block.fields.date || '',
                block.fields.merchant || '',
                block.fields.amount || ''
              );

        block.fields.entry_id = entryId;

        if (existingInboxText.indexOf(entryId) !== -1 || seenEntryIds[entryId]) {
          Logger.log('Skipping duplicate entry_id ' + entryId + ' from "' + fileName + '".');
          continue;
        }

        const formattedBlock = formatPurchaseBlock_(block.fields, block.extraKeys);
        const insertedPara = inboxBody.insertParagraph(currentInsertIndex, formattedBlock);
        insertedPara.setHeading(DocumentApp.ParagraphHeading.NORMAL);
        currentInsertIndex++;

        const spacerPara = inboxBody.insertParagraph(currentInsertIndex, '');
        spacerPara.setHeading(DocumentApp.ParagraphHeading.NORMAL);
        currentInsertIndex++;

        seenEntryIds[entryId] = true;
        totalInserted++;
      }

      processedFiles.push(file);
    }

    // Save the inbox before removing any source doc, so a failed save loses nothing.
    inboxDoc.saveAndClose();

    // Clean up the processed temp docs so they disappear from Docs/Drive and are never re-imported
    for (let p = 0; p < processedFiles.length; p++) {
      const file = processedFiles[p];
      if (TRASH_PROCESSED_DOCS) {
        file.setTrashed(true);
        Logger.log('Processed and trashed "' + file.getName() + '" (' + file.getId() + ').');
      } else {
        archiveFile_(file, archiveFolder);
        Logger.log('Processed and archived "' + file.getName() + '" (' + file.getId() + ').');
      }
    }
    Logger.log('Consolidation complete. Inserted ' + totalInserted + ' block(s).');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Removes any duplicate triggers for consolidatePurchaseDocs and installs a
 * clean 15-minute time-driven trigger.
 */
function setupTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let deleted = 0;

  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'consolidatePurchaseDocs') {
      ScriptApp.deleteTrigger(triggers[i]);
      deleted++;
    }
  }

  ScriptApp.newTrigger('consolidatePurchaseDocs')
    .timeBased()
    .everyMinutes(15)
    .create();

  Logger.log(
    'Trigger setup complete. Removed ' +
      deleted +
      ' old trigger(s); created 15-minute trigger for consolidatePurchaseDocs.'
  );
}

/**
 * Diagnostic check: verifies access to Purchase Inbox Doc and confirms the
 * UNPROCESSED heading exists.
 */
function testConnection() {
  const inboxDoc = DocumentApp.openById(INBOX_DOC_ID);
  const title = inboxDoc.getName();
  const body = inboxDoc.getBody();
  const insertIndex = findUnprocessedInsertIndex_(body);

  Logger.log('Inbox Doc Title: ' + title);
  Logger.log('Inbox Doc ID: ' + INBOX_DOC_ID);

  if (insertIndex === -1) {
    Logger.log('FAIL: UNPROCESSED heading not found in document.');
    throw new Error('UNPROCESSED heading not found in Purchase Inbox Doc.');
  }

  Logger.log('PASS: UNPROCESSED heading found. New blocks will insert at child index ' + insertIndex + '.');

  const archiveFolders = DriveApp.getFoldersByName(ARCHIVE_FOLDER_NAME);
  if (archiveFolders.hasNext()) {
    Logger.log('Archive folder "' + ARCHIVE_FOLDER_NAME + '" exists.');
  } else {
    Logger.log('Archive folder "' + ARCHIVE_FOLDER_NAME + '" does not exist yet (not needed while TRASH_PROCESSED_DOCS = true).');
  }
}

/**
 * One-time cleanup helper: moves any previously archived temp docs inside the
 * `Purchase Archive` folder to Google Drive Trash so they disappear from Docs Home.
 */
function trashArchivedDocs() {
  const folders = DriveApp.getFoldersByName(ARCHIVE_FOLDER_NAME);
  let trashedCount = 0;
  while (folders.hasNext()) {
    const folder = folders.next();
    if (folder.isTrashed()) {
      continue;
    }
    const files = folder.getFiles();
    while (files.hasNext()) {
      const file = files.next();
      if (file.getId() === INBOX_DOC_ID) {
        continue;
      }
      file.setTrashed(true);
      Logger.log('Trashed previously archived doc "' + file.getName() + '" (' + file.getId() + ').');
      trashedCount++;
    }
  }
  Logger.log('Cleanup complete. Trashed ' + trashedCount + ' previously archived doc(s).');
}

/**
 * Finds the child index immediately after the UNPROCESSED heading paragraph
 * (case-insensitive, ignoring leading markdown # characters).
 * Returns -1 if not found.
 */
function findUnprocessedInsertIndex_(body) {
  const numChildren = body.getNumChildren();
  for (let i = 0; i < numChildren; i++) {
    const child = body.getChild(i);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      const rawText = child.asParagraph().getText();
      const normalized = rawText.replace(/^#+\s*/, '').trim().toUpperCase();
      if (normalized === 'UNPROCESSED') {
        return i + 1;
      }
    }
  }
  return -1;
}

/**
 * True when the doc is an exported purchase, which opens with its PURCHASE_LOG block.
 * The skill prompt, or a copy of the Purchase Inbox, has plenty of other text before its first block.
 */
function isPurchaseExport_(text) {
  const lineStart = text.search(/^[#>*\s`_]*PURCHASE[_\s-]*LOG/im);
  const start = lineStart !== -1 ? lineStart : text.search(/PURCHASE[_\s-]*LOG/i);
  return start !== -1 && start <= 200;
}

/**
 * Parses one or more PURCHASE_LOG blocks from raw document text.
 * Resilient to Google Docs' Markdown-to-Docs export quirks:
 *   1. Classic multi-line blocks delimited by `---`
 *   2. Bulleted or plain multi-line blocks where `---` was converted to a
 *      Setext H2 heading or native Horizontal Rule (omitted from getText())
 *   3. Collapsed single-line blocks where Gemini Export to Docs joined all
 *      `key: value` pairs onto one line (e.g., `date: ... merchant: ...`).
 */
function extractPurchaseBlocks_(rawText) {
  const normalized = String(rawText || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\u000b/g, '\n')
    .replace(/\u00a0/g, ' ');

  // Must contain a PURCHASE_LOG marker somewhere in the doc
  if (!/PURCHASE[_\s-]*LOG/i.test(normalized)) {
    return [];
  }

  // Strip leading markdown heading hashes / bullets / bold around markers & split on PURCHASE_LOG headers
  // First normalize any "PURCHASE_LOG_START" / "PURCHASE_LOG_END" or "PURCHASE_LOG" markers
  const cleaned = normalized
    .replace(/^[#>*\s`_]+(?=PURCHASE[_\s-]*LOG\b)/gim, '')
    .replace(/PURCHASE[_\s-]*LOG[_\s-]*END\b/gi, '\n---\n');

  // Split document into chunks starting at each PURCHASE_LOG marker (ignoring text before the first marker)
  const markerRegex = /\bPURCHASE[_\s-]*LOG(?:[_\s-]*START)?\b/gi;
  const markers = [];
  let m;
  while ((m = markerRegex.exec(cleaned)) !== null) {
    markers.push({ start: m.index, bodyStart: m.index + m[0].length });
  }

  const blocks = [];
  for (let i = 0; i < markers.length; i++) {
    const start = markers[i].bodyStart;
    const end = i + 1 < markers.length ? markers[i + 1].start : cleaned.length;
    const chunk = cleaned.slice(start, end);
    const chunkBlocks = parseChunkIntoBlocks_(chunk);
    for (let k = 0; k < chunkBlocks.length; k++) {
      blocks.push(chunkBlocks[k]);
    }
  }

  return blocks;
}

/**
 * Extracts one or more purchase blocks from a chunk following a PURCHASE_LOG marker.
 * Supports multi-line, bulleted, and collapsed single-line `key: value` formats.
 */
function parseChunkIntoBlocks_(chunk) {
  // Known keys regex matching either at line start (with optional bullet/bold/hash)
  // or inline preceded by whitespace (collapsed single-line export).
  const keyPattern =
    /(?:^|[\n\s])(?:[-•\u2022]\s+)?(?:[#*`]+\s*)?(entry_id|date|merchant|category|description|amount|payment_method|notes|confidence)\s*[*`]*\s*:(?:[*`]+)?/gi;

  const matches = [];
  let match;
  while ((match = keyPattern.exec(chunk)) !== null) {
    const key = match[1].toLowerCase();
    const valueStart = match.index + match[0].length;
    matches.push({
      key: key,
      matchStart: match.index,
      valueStart: valueStart
    });
  }

  if (matches.length === 0) {
    return [];
  }

  const blocks = [];
  let currentFields = {};

  function flushCurrent_() {
    if (
      Object.keys(currentFields).length > 0 &&
      (currentFields.merchant || currentFields.amount || currentFields.date)
    ) {
      blocks.push({ fields: currentFields, extraKeys: [] });
    }
    currentFields = {};
  }

  for (let i = 0; i < matches.length; i++) {
    const cur = matches[i];
    const nextStart = i + 1 < matches.length ? matches[i + 1].matchStart : chunk.length;
    let rawVal = chunk.slice(cur.valueStart, nextStart);

    // Trim trailing horizontal rules (`---`, `===`), markdown fences, or extra blank lines
    rawVal = rawVal
      .replace(/\n\s*[-=]{3,}\s*[\s\S]*$/g, '')
      .replace(/\s*[-=]{3,}\s*$/g, '')
      .replace(/```[\s\S]*$/g, '')
      .replace(/^\s+|\s+$/g, '')
      .replace(/\s*\n+\s*/g, ' ');

    // Strip wrapping markdown bold/backticks if Gemini styled values
    rawVal = rawVal.replace(/^\*{1,2}([^*]+)\*{1,2}$/, '$1').replace(/^`([^`]+)`$/, '$1').trim();

    // If we encounter a duplicate core key (e.g., a second `date:` or `entry_id:` in one chunk),
    // start a new block so split receipts without repeated PURCHASE_LOG headers still split cleanly.
    if (Object.prototype.hasOwnProperty.call(currentFields, cur.key)) {
      flushCurrent_();
    }

    currentFields[cur.key] = rawVal;
  }

  flushCurrent_();
  return blocks;
}

/**
 * Formats a PURCHASE_LOG block in the exact canonical schema.
 */
function formatPurchaseBlock_(fields, extraKeys) {
  const out = ['PURCHASE_LOG', '---'];

  for (let i = 0; i < CANONICAL_KEYS.length; i++) {
    const key = CANONICAL_KEYS[i];
    const val = fields[key] !== undefined && fields[key] !== null ? String(fields[key]).trim() : '';
    out.push(val === '' ? key + ':' : key + ': ' + val);
  }

  if (extraKeys && extraKeys.length > 0) {
    for (let j = 0; j < extraKeys.length; j++) {
      const ek = extraKeys[j];
      const ev = fields[ek] !== undefined && fields[ek] !== null ? String(fields[ek]).trim() : '';
      out.push(ev === '' ? ek + ':' : ek + ': ' + ev);
    }
  }

  out.push('---');
  return out.join('\n');
}

/**
 * Computes a deterministic entry_id:
 * PL-<YYYYMMDD>-<4-char hex hash of docId + blockIndex + merchant + amount>
 */
function computeEntryId_(docId, blockIndex, dateStr, merchant, amount) {
  const digits = String(dateStr || '').replace(/\D/g, '');
  let datePart = '';
  if (digits.length === 8) {
    datePart = digits;
  } else {
    const tz = Session.getScriptTimeZone() || 'America/New_York';
    datePart = Utilities.formatDate(new Date(), tz, 'yyyyMMdd');
  }

  const seed = String(docId) + '|' + String(blockIndex) + '|' + String(merchant) + '|' + String(amount);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed);

  let hex4 = '';
  for (let i = 0; i < 2; i++) {
    const byteVal = digest[i] & 0xff;
    hex4 += ('0' + byteVal.toString(16)).slice(-2);
  }

  return 'PL-' + datePart + '-' + hex4;
}

/**
 * Returns the named Drive folder, creating it in Drive root if missing.
 */
function getOrCreateArchiveFolder_(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  while (folders.hasNext()) {
    const folder = folders.next();
    if (!folder.isTrashed()) {
      return folder;
    }
  }
  return DriveApp.createFolder(folderName);
}

/**
 * Checks whether a Drive file currently resides inside the specified folder ID.
 */
function isFileInFolder_(file, targetFolderId) {
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === targetFolderId) {
      return true;
    }
  }
  return false;
}

/**
 * Moves a processed file into the archive folder, removing it from root/prior parents.
 */
function archiveFile_(file, archiveFolder) {
  if (typeof file.moveTo === 'function') {
    file.moveTo(archiveFolder);
    return;
  }

  // Fallback for older DriveApp environments
  archiveFolder.addFile(file);
  const parents = file.getParents();
  const archiveId = archiveFolder.getId();
  while (parents.hasNext()) {
    const parent = parents.next();
    if (parent.getId() !== archiveId) {
      parent.removeFile(file);
    }
  }
}
