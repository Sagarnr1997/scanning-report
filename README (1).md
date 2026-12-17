# Scan to Excel / PDF

Upload a scanned or photographed form. The app returns the same template as an Excel file and a PDF, with the printed and handwritten (pen / pencil) values typed in.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository (private is fine) and upload these files to its top level:
   `app.py`, `requirements.txt`, `packages.txt`.
2. Go to https://share.streamlit.io, choose **Create app**, pick the repository and set the main file to `app.py`.
3. Open **Advanced settings**. Choose Python 3.13 and paste your secrets:

   ```toml
   # replace with your full key; use the second line instead for Gemini
   ANTHROPIC_API_KEY = "sk-ant-..."
   # GEMINI_API_KEY = "..."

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

Type the API key in the sidebar each time, or save it once in a file named `.streamlit/secrets.toml` next to `app.py`:

```toml
ANTHROPIC_API_KEY = "sk-ant-..."
```

Never upload that file to GitHub. Install LibreOffice too if you want PDFs from your own Excel templates.

## If the API key is not accepted

Press **Test key** in the sidebar. The message shows the last 4 characters of the key the app is using.

- The Claude Console shows the full key only once, when you create it. A key copied later from the list is shortened and will not work. Create a new one at https://platform.claude.com/keys/api-keys.
- When creating it, choose a long enough **Expires** setting and set **Scope** to one workspace.
- A Claude Pro subscription does not include API use. API use is billed separately in the Console.
- After changing a secret on Streamlit, save it and wait about a minute, or reboot the app.
- If the key covers the whole organization, also add `ANTHROPIC_WORKSPACE_ID` to the secrets.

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
