import { XLReader } from "../lib/XLReader";
import { Chat } from "../lib/Chat";
import * as XLSX from "xlsx";

export const runtime = "nodejs";

export function GET() {
  const html = `
    <html>
      <body>
        <h1>Excel Upload</h1>

        <form action="/" method="post" enctype="multipart/form-data">
          <p>First Excel file:</p>
          <input type="file" name="file1" />

          <p>Second Excel file:</p>
          <input type="file" name="file2" />

          <p>
            <button type="submit">Upload</button>
          </p>
        </form>
      </body>
    </html>
  `;

  return new Response(html, {
    headers: {
      "Content-Type": "text/html",
    },
  });
}

export async function POST(request: Request) {
  const formData = await request.formData();

  // Get file date
  const file1 = formData.get("file1") as File;
  const file2 = formData.get("file2") as File;

  // Convert file data to array buffer
  const file1Buffer = await file1.arrayBuffer();
  const file2Buffer = await file2.arrayBuffer();

  //Get the columns from the excel file
  const sheet1 = new XLReader(file1Buffer);
  const file1Columns = sheet1.getColumns();

  //Get the columns from the second excel file
  const sheet2 = new XLReader(file2Buffer);
  const file2Columns = sheet2.getColumns();

  //Debug log (remove later)
  console.log(`columne 1 = ${file1Columns}, column 2 = ${file2Columns}`);

  //Setting the prompt
  const prompt = `
You are a column mapping assistant.

Source columns: ${JSON.stringify(file1Columns)}
Target columns: ${JSON.stringify(file2Columns)}

Match headers using their exact names. Omit a source column if it has no suitable target.

Return ONLY valid JSON.
Do not use markdown.
Do not wrap the response in triple backticks.
Do not write the word json.

Return a JSON array of objects.
Each object must have EXACTLY these keys:

- sourceColumn
- targetColumn
- confidence

Do NOT use these keys:
- source_column
- target_column

Use this exact format:

[
  {
    "sourceColumn": "Name_id",
    "targetColumn": "नाम",
    "confidence": 100
  }
]
`;

  //Creating a new Chat object that uses Gemini
  const chat = new Chat();

  //Asking the chatbot a query
  const response = await chat.ask(prompt);
  console.log(`response = ${response.text}`);

  //Cleaning the response (removes ```json`)
  let cleanedResponse = response.text
    .replace(/^```json\s*/i, "")
    .replace(/^```\s*/i, "")
    .replace(/\s*```$/i, "")
    .trim();

  let mappings: unknown;
  try {
    mappings = JSON.parse(cleanedResponse);
  } catch {
    return new Response("Invalid mapping response. Please retry.", { status: 502 });
  }
  if (!Array.isArray(mappings)) {
    return new Response("Expected a list of column mappings. Please retry.", { status: 502 });
  }

  const worksheet = sheet1.getSheet();
  const range = XLSX.utils.decode_range(worksheet["!ref"] || "A1");
  if (!Array.isArray(file1Columns) || !Array.isArray(file2Columns)) {
    return new Response("Expected a header row in both workbooks.", { status: 422 });
  }
  const sourceNames = file1Columns.map(String);
  const targetNames = new Set(file2Columns.map(String));
  const renames = new Map<string, string>();
  for (const entry of mappings) {
    const source = entry?.sourceColumn;
    const target = entry?.targetColumn;
    if (typeof source !== "string" || !source.trim() ||
        !sourceNames.includes(source) || typeof target !== "string" ||
        !target.trim() || !targetNames.has(target)) {
      return new Response("Mapping contains an unknown or empty header. Please retry.", { status: 422 });
    }
    if (sourceNames.indexOf(source) !== sourceNames.lastIndexOf(source) ||
        (renames.has(source) && renames.get(source) !== target)) {
      return new Response("Ambiguous mapping. Use unique source headers and retry.", { status: 422 });
    }
    renames.set(source, target);
  }

  // Change only the matched header cells in the first used row.
  sourceNames.forEach((name, index) => {
    if (renames.has(name)) {
      const origin = { r: range.s.r, c: range.s.c + index };
      XLSX.utils.sheet_add_aoa(worksheet, [[renames.get(name)]], { origin });
    }
  });

  //Saving the worksheet to a new workbook
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, worksheet, "Mapped Data");

  //Writing the workbook to a buffer
  const excelBuffer = XLSX.write(newWorkbook, {
    bookType: "xlsx",
    type: "array",
  });

  //Return the Buffer as a Response object (allows download)
  return new Response(excelBuffer, {
    status: 200,
    headers: {
      "Content-Type":
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": 'attachment; filename="output.xlsx"',
    },
  });
}

// let html = "<html><body>";
// html = html + "<h1>Uploaded Excel Columns</h1>";
//
// if (file1 && file1.size > 0) {
//   const fileData = await file1.arrayBuffer();
//   const fileBuffer = Buffer.from(fileData);
//   const columns = reader.getColumns(fileBuffer);
//
//   html = html + "<h2>File 1: " + file1.name + "</h2>";
//   html = html + "<p>Columns: " + columns.join(", ") + "</p>";
// }
//
// if (file2 && file2.size > 0) {
//   const fileData = await file2.arrayBuffer();
//   const fileBuffer = Buffer.from(fileData);
//   const columns = reader.getColumns(fileBuffer);
//
//   html = html + "<h2>File 2: " + file2.name + "</h2>";
//   html = html + "<p>Columns: " + columns.join(", ") + "</p>";
// }
//
// html = html + '<p><a href="/">Upload again</a></p>';
// html = html + "</body></html>";
//
//   let html = `saved file output.xlsx`;
//   return new Response(html, {
//     headers: {
//       "Content-Type": "text/html",
//     },
//   });
// }
