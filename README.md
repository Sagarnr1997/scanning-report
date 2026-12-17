# Scan to Excel / PDF

Upload a scanned or photographed form. The app returns the same template as an Excel file and a PDF, with the printed and handwritten (pen / pencil) values typed in.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository (private is fine) and upload these files to its top level:
   `app.py`, `requirements.txt`, `packages.txt`.
2. Go to https://share.streamlit.io, choose **Create app**, pick the repository and set the main file to `app.py`.
3. Open **Advanced settings**. Choose Python 3.13 and paste your secrets:

   ```toml
   # one of these two is enough
   ANTHROPIC_API_KEY = "your Claude API key"
   GEMINI_API_KEY = "your Gemini API key"

   # recommended: without it, anyone who has the link spends your API credit
   APP_PASSWORD = "choose a password"
   ```

4. Press **Deploy**. The first start takes several minutes because LibreOffice is installed.

API keys: https://platform.claude.com (Claude) or https://aistudio.google.com (Gemini).
Never put a key in `app.py` or in the repository.

## Run on your own computer

```
pip install -r requirements.txt
streamlit run app.py
```

Type the API key in the sidebar. Install LibreOffice too if you want PDFs from your own Excel templates.

## The two modes

| Mode | Use it when | What you get |
|---|---|---|
| Rebuild it from the scan | You only have the paper form | Rows, columns, merged cells, borders, shading, logo and signatures are rebuilt from the scan |
| Use my blank Excel template | You have the form as .xlsx | Values are written into your own file. Its formatting and formulas are kept |

## Getting good results

- Scan at 200 to 300 dpi. For a phone photo, get the whole sheet in the frame on a darker surface.
- Check the rows marked ⚠ before you download. Handwriting reading is never 100 % right.
- Cells joined together in the output: turn on **Faint or broken table lines** and convert again.
- Page is sideways: use **Rotate pages**.

## Limits

- Rebuilding works best on forms with ruled lines. Tables without lines come out less tidy when cells hold several lines of text.
- Signatures, stamps and logos are kept as pictures, not typed.
- Dates are kept as text, exactly as written, so day and month cannot be swapped.
- Template mode: shapes, text boxes and charts in your .xlsx are not carried over. Old .xls files must be saved as .xlsx first.

## Settings in the code

At the top of `app.py`: `MODELS` (model names), `CELLS_PER_REQUEST` (lower it if small writing is misread), `PARALLEL_REQUESTS` (lower it if you hit rate limits).
