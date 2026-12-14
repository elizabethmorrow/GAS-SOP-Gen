function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SOP Tools')
    .addItem('Publish SOPs', 'regenerateBoundPdf')
    .addToUi();
}

async function regenerateBoundPdf() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const rows = sheet.getDataRange().getValues();
  const token = ScriptApp.getOAuthToken();
  const tocEntries = [];
  let currentPage = 1; 

  // Read Master PDF URL or ID from cell G1
  const masterPdfInput = sheet.getRange('G1').getValue();
  const masterPdfId = extractFileId(masterPdfInput);

  try {
    const docBlobs = [];
    const tocBlobs = [];

    // Collect each checked Google Doc as a PDF Blob
    for (let i = 1; i < rows.length; i++) {
      const include = rows[i][0];
      const title = rows[i][1] || 'Missing Title'; // better error msg
      const docUrl = rows[i][2];

      if (include === true) {
        // define section divider by title + no URL 
        if(title && !docUrl)
        {
          // Section divider page
          const dividerBlob = createSectionDividerBlob(title);
          docBlobs.push(dividerBlob);

          tocEntries.push({
            title: title,
            startPage: currentPage,
            isSection: true
          });

          currentPage += 1;
        }
        else{
          const docId = extractFileId(docUrl);
          if (!docId) continue;

          const pdfBlob = DriveApp.getFileById(docId).getAs('application/pdf');
          const pageCount = countPdfPages(pdfBlob);

          tocEntries.push({
            title: title,
            startPage: currentPage
          });

          docBlobs.push(pdfBlob);
          currentPage += pageCount;
        }
      }
    }

    if (docBlobs.length === 0) {
      console.log('No documents checked to include.');
      return;
    }
    // Merge all the policy documents first
    const bodyBlob = await PDFApp.mergePDFs(docBlobs);

    // Stamp page numbers onto the bottom center of the body pages
    // Options for x: 'left', 'center', or 'right' | y: distance in points from bottom edge
    const numberedBodyBlob = await PDFApp.setPDFBlob(bodyBlob).addPageNumbers({ size: 10, x: 'center', y: 18 });

    // For now, static title page 
    const titlePageId = extractFileId(sheet.getRange('G4').getValue());
    const titlePageBlob = DriveApp.getFileById(titlePageId).getAs('application/pdf');
    // Build the Table of Contents page as a PDF Blob and put it first
    const tocBlob = createTocBlob(tocEntries).getAs('application/pdf');
    const mergedBlob = await PDFApp.mergePDFs([titlePageBlob,tocBlob,numberedBodyBlob]);
    mergedBlob.setName('Bound_Packet.pdf');

    // Overwrite the existing Master PDF in your Shared Drive
    Drive.Files.update({}, masterPdfId, mergedBlob, { supportsAllDrives: true });

    sheet.getRange('G2').setValue('Last generated: ' + new Date().toLocaleString());
    ui.alert('Done!', `Bound PDF updated with ${docBlobs.length} documents.`, ui.ButtonSet.OK);
    console.log("we got to the end");

  } catch (err) {
    ui.alert('Error', err.message, ui.ButtonSet.OK);
    console.log(err.message);
  }
}

function createTocBlob(entries) {
  const rowsHtml = entries.map(entry => {
    if (entry.isSection) {
      return `
        <tr style="page-break-inside: avoid; break-inside: avoid;">
          <td style="padding: 16px 0 6px 0; font-weight: bold; font-size: 14px; color: #111; border-bottom: 1px solid #444;">
            ${escapeHtml(entry.title)}
          </td>
          <td style="padding: 16px 0 6px 0; text-align: right; font-weight: bold; font-size: 14px; border-bottom: 1px solid #444; vertical-align: bottom;">
            ${entry.startPage}
          </td>
        </tr>
      `;
    }
    return `
      <tr style="page-break-inside: avoid; break-inside: avoid;">
        <td style="padding: 6px 12px 6px 16px; border-bottom: 1px dotted #aaa; color: #333;">
          ${escapeHtml(entry.title)}
        </td>
        <td style="padding: 6px 0; border-bottom: 1px dotted #aaa; text-align: right; font-weight: bold; vertical-align: bottom;">
          ${entry.startPage}
        </td>
      </tr>
    `;
  }).join('');

  const html = `
    <html>
      <head>
        <style>
          @page { margin: 0.6in; }
          body { font-family: Arial, sans-serif; color: #222; margin: 0; }
          table { width: 100%; border-collapse: collapse; font-size: 13px; }
        </style>
      </head>
      <body>
        <h1 style="border-bottom: 2px solid #222; padding-bottom: 8px; margin-top: 0;">Table of Contents</h1>
        <p style="color: #666; font-size: 11px; margin-bottom: 16px;">Generated ${new Date().toLocaleDateString()}</p>
        <table>
          ${rowsHtml}
        </table>
      </body>
    </html>
  `;

  return Utilities.newBlob(html, 'text/html', 'toc.html').getAs('application/pdf');
}

function createSectionDividerBlob(sectionTitle) {
  const html = `
    <html>
      <body style="font-family: Arial, sans-serif; margin: 0; padding: 0;">
        <div style="
          display: flex;
          flex-direction: column;
          justify-content: center;
          align-items: center;
          height: 92vh;
          text-align: center;
          padding: 0 60px;
        ">
          <div style="width: 80px; border-top: 3px solid #222; margin-bottom: 24px;"></div>
          <h1 style="font-size: 28px; letter-spacing: 1px; color: #111; margin: 0;">
            ${escapeHtml(sectionTitle)}
          </h1>
          <div style="width: 80px; border-bottom: 3px solid #222; margin-top: 24px;"></div>
        </div>
      </body>
    </html>
  `;

  return Utilities.newBlob(html, 'text/html', 'divider.html').getAs('application/pdf');
}

function countPdfPages(pdfBlob) {
  const text = pdfBlob.getDataAsString('ISO-8859-1');
  const matches = text.match(/\/Type\s*\/Page[^s]/g);
  return matches ? matches.length : 1;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function extractFileId(url) {
  const match = String(url).match(/[-\w]{25,}/);
  return match ? match[0] : null;
}
