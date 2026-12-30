
/**
 * Extract text from a PDF or DOCX stored in Google Drive.
 * Uses Google Drive API v3 to convert the file temporarily
 * into a Google Doc, extracts its text, then deletes the
 * temporary document.
 */

function extractCvTextFromUrl(cvUrl) {
  let tempDocId = null;

  try {
    const fileId = getDriveFileId(cvUrl);
    const sourceFile = DriveApp.getFileById(fileId);
    const mimeType = sourceFile.getMimeType();

    const supportedTypes = [
      'application/pdf',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    ];

    if (!supportedTypes.includes(mimeType)) {
      throw new Error('Unsupported CV format: ' + mimeType);
    }

    // Convert the uploaded file into a temporary Google Doc.
    const convertedFile = Drive.Files.create(
      {
        name: 'TEMP_CV_' + sourceFile.getName(),
        mimeType: 'application/vnd.google-apps.document'
      },
      sourceFile.getBlob(),
      {
        fields: 'id,name',
        ocrLanguage: 'en'
      }
    );

    tempDocId = convertedFile.id;

    // Read extracted text.
    const document = DocumentApp.openById(tempDocId);
    const extractedText = document.getBody().getText().trim();

    if (!extractedText) {
      throw new Error(
        'No text extracted. The CV may be scanned, blank or unreadable.'
      );
    }

    return {
      success: true,
      text: extractedText,
      fileName: sourceFile.getName()
    };

  } catch (error) {
    console.error('CV extraction failed: ' + error.message);

    return {
      success: false,
      text: '',
      error: error.message
    };

  } finally {
    // Remove temporary Google Doc.
    if (tempDocId) {
      try {
        DriveApp.getFileById(tempDocId).setTrashed(true);
      } catch (cleanupError) {
        console.error('Temporary file cleanup failed: ' +
          cleanupError.message);
      }
    }
  }
}


/**
 * Extract Google Drive file ID from a URL or accept a raw ID.
 */
function getDriveFileId(urlOrId) {
  const value = String(urlOrId || '').trim();

  const match = value.match(/[-\w]{25,}/);

  if (!match) {
    throw new Error('Invalid Google Drive file URL or ID.');
  }

  return match[0];
}


/**
 * TEST: Replace the URL below with an actual uploaded CV link.
 */
function testCvExtraction() {
  const cvUrl = 'https://drive.google.com/open?id=1ehJZVwRSuZyhNZayLMM_bO8hLAfAy0_I';

  const result = extractCvTextFromUrl(cvUrl);

  if (result.success) {
    console.log('CV: ' + result.fileName);
    console.log('Extracted text:');
    console.log(result.text);
  } else {
    console.error('Extraction error: ' + result.error);
  }
}
