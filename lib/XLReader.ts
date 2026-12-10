import * as XLSX from "xlsx";

export class XLReader {
  sheet = undefined;
  constructor(fileBuffer) {
    const excelFile = XLSX.read(fileBuffer);
    let sheetName = excelFile.SheetNames[0];
    this.sheet = excelFile.Sheets[sheetName];
  }

  getSheet() {
    return this.sheet;
  }

  getColumns() {
    // Convert the sheet to normal JavaScript objects.
    const rows = XLSX.utils.sheet_to_json(this.sheet, {
      header: 1,
      defval: "",
    });

    if (rows.length === 0) {
      return [];
    }

    // The keys of the first row are the Excel column names.
    const firstRow = rows[0];
    return firstRow;
  }
}
