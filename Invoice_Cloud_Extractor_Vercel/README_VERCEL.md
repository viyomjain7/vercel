# Deploy Invoice Extractor API on Vercel

## What this does
Deploys the FastAPI/PyMuPDF invoice extraction API to Vercel. Excel calls the deployed `/extract` endpoint using the VBA module.

## 1. Push this folder to GitHub
Create a private GitHub repository and upload the contents of this folder. Keep `app/main.py` and `requirements.txt` in the repository root structure shown here.

## 2. Import into Vercel
1. Sign in at https://vercel.com/
2. Select **Add New → Project**.
3. Import the GitHub repository.
4. Leave Framework Preset on the detected Python/FastAPI option if shown.
5. Deploy. Vercel supports FastAPI apps with an `app` instance in `app/main.py`; it detects dependencies from `requirements.txt`.

## 3. Add the API key
1. Open the project in Vercel → Settings → Environment Variables.
2. Add `API_KEY` with a long random secret value.
3. Add it to Production (and Preview if you will test Preview deployments).
4. Redeploy after adding/changing environment variables.
5. Keep the key private; do not commit it to GitHub or share the workbook with untrusted people if the key is embedded in its VBA.

## 4. Test the deployment
Open:
`https://YOUR-PROJECT.vercel.app/health`

Expected response:
`{"status":"ok"}`

Your extraction endpoint is:
`https://YOUR-PROJECT.vercel.app/extract`

## 5. Connect Excel
1. Open `Invoice_Extractor.xlsm`.
2. Press Alt+F11.
3. Remove the previous local/Word or Render VBA module.
4. Import `Invoice_Cloud_Upload.bas`.
5. In the module, set:
   - `API_URL` to `https://YOUR-PROJECT.vercel.app/extract`
   - `API_KEY` to the exact Vercel `API_KEY` value.
6. Save the workbook.
7. Right-click the Upload PDF button → Assign Macro → `UploadInvoicePDF`.

## Vercel request-size note
Vercel Functions have a 4.5 MB default request-body limit. This VBA client base64-encodes the PDF inside JSON, so this starter caps the raw PDF at 3 MB by default to leave room for encoding overhead. Larger uploads require a different upload design, such as direct-to-object-storage uploads, or the documented larger-body feature where eligible.

## Other limitations
- The API currently extracts selectable text; scanned PDFs need OCR fallback.
- The parser is tuned to the provided sample and currently maps the first line item only.
- Always review extracted values before using them for accounting.
- For production use, add proper user authentication, key rotation, rate limiting, and a secure approach that does not embed one shared API secret in every distributed workbook.
