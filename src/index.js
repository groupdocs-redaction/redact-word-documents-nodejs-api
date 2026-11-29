// Topic: Redact sensitive text and metadata in Word documents with the Node.js via Java API.
// Uses GroupDocs.Redaction: RegexRedaction, ExactPhraseRedaction, and EraseMetadataRedaction.

const fs = require('fs');
const path = require('path');
const java = require('java');
const redaction = require('@groupdocs/groupdocs.redaction');

const FileOutputStream = java.import('java.io.FileOutputStream');

const DOCS = 'documents';
const RESULT = 'Result';

function main() {
  fs.mkdirSync(DOCS, { recursive: true });
  fs.mkdirSync(RESULT, { recursive: true });
  applyLicense();

  const sourceDocx = path.join(DOCS, 'document.docx');
  if (!fs.existsSync(sourceDocx)) {
    console.error('Missing source document: ' + path.resolve(sourceDocx));
    process.exit(1);
  }

  const regexOut = path.join(RESULT, 'regex-redacted.docx');
  const phraseOut = path.join(RESULT, 'exact-phrase-redacted.docx');
  const cleanOut = path.join(RESULT, 'metadata-cleaned.docx');

  const regexStatus = redactWithRegex(sourceDocx, regexOut, '\\s+essential tool', ' [redacted]');
  console.log('Regex status: ' + regexStatus);
  console.log('Regex output: ' + path.resolve(regexOut));

  const phraseStatus = redactExactPhrase(sourceDocx, phraseOut, 'essential tool', '[REDACTED]');
  console.log('Exact phrase status: ' + phraseStatus);
  console.log('Exact phrase output: ' + path.resolve(phraseOut));

  const metaStatus = eraseAllMetadata(sourceDocx, cleanOut);
  console.log('Metadata erase status: ' + metaStatus);
  console.log('Metadata-cleaned output: ' + path.resolve(cleanOut));

  const failed = redaction.RedactionStatus.Failed;
  const ok =
    regexStatus !== failed &&
    phraseStatus !== failed &&
    metaStatus !== failed &&
    fs.existsSync(regexOut) &&
    fs.existsSync(phraseOut) &&
    fs.existsSync(cleanOut);

  process.exit(ok ? 0 : 2);
}

function applyLicense() {
  // Point this at your .lic file to remove evaluation limits.
  // Get a free temporary licence: https://purchase.groupdocs.com/temporary-license
  const licensePath = 'REPLACE_WITH_YOUR_LICENSE_PATH';
  const license = new redaction.License();
  if (fs.existsSync(licensePath)) {
    license.setLicense(licensePath);
    console.log('[license] applied');
  } else {
    console.log('[license] no licence set - running in evaluation mode');
  }
}

/**
 * Replaces text matching a regular expression with a replacement string.
 * @remarks Loads the document with Redactor, applies RegexRedaction plus
 *          ReplacementOptions, and saves an editable DOCX to outputPath with
 *          rasterization disabled via FileOutputStream.
 */
function redactWithRegex(sourcePath, outputPath, pattern, replacement) {
  const redactor = new redaction.Redactor(sourcePath);
  try {
    const result = redactor.apply(
      new redaction.RegexRedaction(pattern, new redaction.ReplacementOptions(replacement))
    );
    if (result.getStatus() !== redaction.RedactionStatus.Failed) {
      saveAsOriginalFormat(redactor, outputPath);
    }
    return result.getStatus();
  } finally {
    redactor.close();
  }
}

/**
 * Replaces every occurrence of an exact phrase with a token.
 * @remarks Applies ExactPhraseRedaction with a string ReplacementOptions value
 *          and writes the redacted document to outputPath via stream save.
 */
function redactExactPhrase(sourcePath, outputPath, phrase, replacement) {
  const redactor = new redaction.Redactor(sourcePath);
  try {
    const result = redactor.apply(
      new redaction.ExactPhraseRedaction(phrase, new redaction.ReplacementOptions(replacement))
    );
    if (result.getStatus() !== redaction.RedactionStatus.Failed) {
      saveAsOriginalFormat(redactor, outputPath);
    }
    return result.getStatus();
  } finally {
    redactor.close();
  }
}

/**
 * Clears document metadata before the file leaves the redaction step.
 * @remarks Applies EraseMetadataRedaction with MetadataFilters.All so author,
 *          company, and other metadata fields are blanked in the output DOCX.
 */
function eraseAllMetadata(sourcePath, outputPath) {
  const redactor = new redaction.Redactor(sourcePath);
  try {
    const result = redactor.apply(
      new redaction.EraseMetadataRedaction(redaction.MetadataFilters.All)
    );
    if (result.getStatus() !== redaction.RedactionStatus.Failed) {
      saveAsOriginalFormat(redactor, outputPath);
    }
    return result.getStatus();
  } finally {
    redactor.close();
  }
}

function saveAsOriginalFormat(redactor, outputPath) {
  const rasterizationOptions = new redaction.RasterizationOptions();
  rasterizationOptions.setEnabled(false);
  const output = new FileOutputStream(path.resolve(outputPath));
  try {
    redactor.save(output, rasterizationOptions);
  } finally {
    output.close();
  }
}

main();
