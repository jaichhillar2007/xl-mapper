# xl-mapper

An internship prototype for renaming spreadsheet columns when two teams use different labels for the same data. Upload a source workbook and a target template. The app reads the first worksheet of each, asks Gemini to match their headers by meaning, and returns a new workbook with the source data under the suggested labels.

## Run locally

You need Git, Node.js 20.9 or newer, npm, and a Gemini API key with access to the web app's configured model, `gemini-3.5-flash`.

```sh
git clone https://github.com/jaichhillar2007/xl-mapper.git
cd xl-mapper
npm ci
```

Create a file named `.env` in the repository root. Replace the placeholder with your own key. The repository's ignore rules cover this file.

```dotenv
GEMINI_API_KEY=your_key_here
```

Run `npm run dev` and open [localhost:3000](http://localhost:3000), or the local address printed in the terminal. The upload form can be inspected without a key. Submitting both files calls Gemini and requires network access. Restart the server after changing the key.

## Try a two-column example

Create two Excel workbooks in a spreadsheet editor. Start each first worksheet at cell A1 and save both as `.xlsx`.

| Workbook | Row | Column A | Column B |
| --- | --- | --- | --- |
| source.xlsx | 1 | Employee Name | City |
| source.xlsx | 2 | Alex | Pune |
| target.xlsx | 1 | Full Name | Location |

1. Select **source.xlsx** under **First Excel file** and **target.xlsx** under **Second Excel file**.
2. Click **Upload** and open the downloaded **output.xlsx**.
3. Inspect the **Mapped Data** sheet. For the intended mapping, A1 reads **Full Name**, B1 reads **Location**, and row 2 still contains **Alex** and **Pune**.

**Check the column order.** The exporter writes target names in the order returned by Gemini while source values stay in their original columns. It does not align the response by source-column name or check the confidence scores. A reordered or incomplete response can mislabel data. Compare each output header with the value beneath it before using the result.

## Reviewing the implementation

- [Web route](app/route.ts) serves the upload form, accepts both files, constructs the prompt, parses the model response, and returns the download.
- [Workbook reader](lib/XLReader.ts) extracts headers from the first worksheet. Additional source sheets are omitted from the export.
- [Gemini client](lib/Chat.ts) reads the server-side API key and calls the model. The prompt contains both header lists. The server logs the prompt and model response, so use synthetic headers for review.
- [Earlier command-line experiment](exceltasks.js) is a separate script. The web demo runs through the Next.js route.

If an upload fails, check the server terminal. Confirm both workbooks were selected, each starts with a populated header row, and the API key can access the model named in the Gemini client. The current route expects parseable model-generated JSON and does not provide a recovery screen for malformed responses.
