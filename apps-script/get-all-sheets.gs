function doGet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets().map((sheet) => {
    const values = sheet.getDataRange().getDisplayValues();
    const headerRowIndex = values.findIndex((row) => {
      return row.filter((cell) => String(cell).trim()).length >= 3;
    });

    if (headerRowIndex === -1) {
      return {
        name: sheet.getName(),
        columns: [],
        rows: [],
      };
    }

    const headers = values[headerRowIndex].map((header, index) => {
      return String(header).trim() || `Column ${index + 1}`;
    });

    const rows = values
      .slice(headerRowIndex + 1)
      .map((row) => {
        return headers.reduce((record, header, index) => {
          record[header] = row[index];
          return record;
        }, {});
      })
      .filter((row) => {
        return Object.values(row).some((value) => String(value).trim());
      });

    return {
      name: sheet.getName(),
      columns: headers,
      rows,
    };
  });

  return ContentService.createTextOutput(
    JSON.stringify({
      status: "success",
      sheets,
    }),
  ).setMimeType(ContentService.MimeType.JSON);
}
