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

Source columns: ${file1Columns}
Target columns: ${file2Columns}

Suggest which source column maps to which target column.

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

  //Parsing the string response into JSON
  let responseJSON = JSON.parse(cleanedResponse);
  console.log(responseJSON[0]);

  //Bulding an array from the JSON response
  let headerArray = [];
  for (const column of responseJSON) {
    headerArray.push(column.targetColumn);
  }

  //Debug log (remove later)
  console.log(`header array = ${headerArray}`);

  //Getting the worksheet of the first file
  const worksheet = sheet1.getSheet();

  //Replacing the headers of the first file
  XLSX.utils.sheet_add_aoa(worksheet, [headerArray], { origin: "A1" });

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
