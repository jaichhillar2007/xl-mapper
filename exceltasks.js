import * as XLSX from "xlsx";
import { readFileSync } from "fs";

const buffer = readFileSync("input.xlsx");

const workbook = XLSX.read(buffer, { type: "buffer", cellDates: true });

const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];

const matrix = XLSX.utils.sheet_to_json(sheet, {
  header: 1,
  defval: null,
  raw: false,
});
console.log(matrix);
const headerRow = matrix[0];
console.log(headerRow);
// const rows = [];
//
// for (let i = 1; i < matrix.length; i++) {
//   const obj = {};
//
//   for (let j = 0; j < headerRow.length; j++) {
//     obj[headerRow[j]] = matrix[i][j] ?? null;
//   }
//
//   rows.push(obj);
// }

// console.log("Headers :", headerRow);
// console.log("Rows    :");
// console.log(rows);
// console.log("Task-1 Done");
//  Task 2

const headerAoa = [headerRow];

const worksheet = XLSX.utils.aoa_to_sheet(headerAoa);

console.log(worksheet);
console.log("Task-2 Done");
// //  Task 3
//
// const dataAsAoa = [];
//
// for (let i = 0; i < rows.length; i++) {
//   const rowArray = [];
//
//   for (let j = 0; j < headerRow.length; j++) {
//     rowArray.push(rows[i][headerRow[j]] ?? null);
//   }
//
//   dataAsAoa.push(rowArray);
// }
matrix.shift();
console.log(matrix);
XLSX.utils.sheet_add_aoa(worksheet, matrix, { origin: "A2" });
console.log(worksheet);
console.log("Task-3 Done");
//  Task 4

const outputWorkbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(outputWorkbook, worksheet, "Employees");
XLSX.writeFile(outputWorkbook, "output.xlsx");
console.log("Task-4 Done");

// Task 5
//node exceltasks.js "Name,Age,City,Department" "Full Name,Years,Location,Team"
import { GoogleGenAI } from "@google/genai";

const sourceColumnsInput = process.argv[2];
const targetColumnsInput = process.argv[3];

if (!sourceColumnsInput || !targetColumnsInput) {
  console.log("Please provide two strings.");
  console.log(
    'Example: node gemini-notes.js "Name,Age,City" "Full Name,Years,Location"',
  );
  process.exit(1);
}

console.log("Source columns :", sourceColumnsInput);
console.log("Target columns :", targetColumnsInput);
console.log("Asking Gemini to suggest mappings...\n");

const prompt =
  "You are a column mapping assistant.\n" +
  "Source columns: " +
  sourceColumnsInput +
  "\n" +
  "Target columns: " +
  targetColumnsInput +
  "\n\n" +
  "Suggest which source column maps to which target column.\n" +
  "Return ONLY a JSON object array. No explanation, no extra text.\n" +
  "Use this exact format:\n" +
  "only give confidence in percent";
"[\n" +
  '  { "sourceColumn": "Name", "targetColumn": "Full Name", "confidence" : "75%"},\n' +
  '  { "sourceColumn": "Age",  "targetColumn": "Years" , "confidence" : "90%"}\n' +
  "]";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

async function main() {
  const response = await ai.models.generateContent({
    model: "gemini-2.5-flash",
    contents: prompt,
  });

  console.log(response);
  //Access internal elements of the response
  console.log(response.text);

  for (let i = 0; i < response.candidates.length; i++) {
    const candidate = response.candidates[i];
    console.log("Candidate index :", i);
    console.log("Finish reason   :", candidate.finishReason);

    const parts = candidate.content.parts;

    for (let j = 0; j < parts.length; j++) {
      console.log("Part index      :", j);
      console.log("Part text       :", parts[j].text);
    }
  }
  // mapping
  const cleanedText = response.text
    .replace("```json", "")
    .replace("```", "")
    .trim();

  const mappings = JSON.parse(cleanedText);

  for (let i = 0; i < mappings.length; i++) {
    const mapping = mappings[i];
    console.log(
      "Mapping " +
        (i + 1) +
        " :  " +
        mapping.sourceColumn +
        "  →  " +
        mapping.targetColumn,
    );
  }
}

main();

