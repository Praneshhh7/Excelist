# Excelist on Windows

Open the **Excelist** folder in VS Code. Choose **Terminal → New Terminal**, then select **Command Prompt** from the terminal dropdown. Run each command on its own line. The commands below use the project's Python directly, so activation is optional.

## Start Excelist each day

If you've already installed the current dependencies, run this from the Excelist folder.

```cmd
.venv\Scripts\python.exe -m streamlit run app.py --server.address localhost --theme.base light --server.maxUploadSize 500
```

Open [http://localhost:8501](http://localhost:8501) or the local URL printed in the terminal. Keep the terminal open. Press **Ctrl+C** to stop Excelist before updating files.

## Update an existing installation to Milestone 2

1. Copy the matching versions of `app.py`, `engine.py` and `requirements.txt` into your existing Excelist folder. Save each file using **Ctrl+S**. Keep your local `.env` and `.venv`.
2. Check the current folder and confirm that the virtual environment exists.

```cmd
cd
dir /a
dir .venv\Scripts\python.exe
```

3. If the executable exists, go straight to **Install and verify**. If it is missing, check the folder first, then follow the first-time setup.

## First-time setup

If the terminal opened in a different folder, replace the example path with the actual location. Keep the quotes for paths containing spaces.

```cmd
cd /d "D:\Projects\Excelist"
dir /a
```

Check that you can see `app.py`, `engine.py` and `requirements.txt`. Use Python 3.11 or newer. If you have the Windows Python launcher and Python 3.11 installed, run these commands.

```cmd
py -3.11 --version
py -3.11 -m venv .venv
```

If the launcher is unavailable, use these commands instead. Check the version before creating the environment.

```cmd
python --version
python -m venv .venv
```

## Install and verify

Run these commands for a new installation or after updating dependencies.

```cmd
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m pip check
.venv\Scripts\python.exe -m py_compile app.py engine.py
.venv\Scripts\python.exe -c "import engine; print(engine.__file__); from engine import diagnostics, inspect_csv, understand_workbook; from google import genai; print('Milestone 2 imports OK')"
```

The printed path should point to the `engine.py` beside your `app.py`. If an import fails, check that you copied and saved both Python files completely, then rerun these checks.

For **XLSX**, install and open desktop Microsoft Excel once to finish setup. Check Excel connectivity from Command Prompt.

```cmd
.venv\Scripts\python.exe -c "import engine; print(engine.diagnostics())"
```

Check that Excel COM reports `True` and an Excel version. **CSV preview works without Excel.** Both file types can be inspected without configuring Gemini.

## Optional Vertex AI setup

To enable **AI Understanding**, open the local configuration file. If it doesn't exist, allow Notepad to create it. Save it as `.env` in the Excelist folder, with no `.txt` extension.

```cmd
notepad .env
```

Keep any working values. Add missing settings and replace the project, location and model placeholders with approved values. Use `gemini-2.5-flash` only if available in your location.

```dotenv
GOOGLE_CLOUD_PROJECT=your-project-id
GOOGLE_CLOUD_LOCATION=your-approved-location
GOOGLE_APPLICATION_CREDENTIALS=
GEMINI_MODEL=your-approved-model-id
GEMINI_TEMPERATURE=0.2
GEMINI_MAX_OUTPUT_TOKENS=8192
GEMINI_CONTEXT_BYTES=96000
```

Use one approved authentication method.

- **Application Default Credentials** — Leave `GOOGLE_APPLICATION_CREDENTIALS` blank if ADC is already configured. If your organisation allows Google Cloud CLI sign-in and the CLI is installed, run the command below and follow the browser prompts.

  ```cmd
  gcloud auth application-default login
  ```

- **Service account** — Set `GOOGLE_APPLICATION_CREDENTIALS=C:/Credentials/approved-service-account.json` in `.env`, replacing the example path with the location of your approved credential file. Keep the JSON outside the project.

Keep populated `.env` files, credential JSON, `business_memory.json` and confidential workbooks out of the public GitHub repository.

## Run a quick test

Launch Excelist using the command at the top of this guide.

1. **CSV** — Upload a small CSV. Check column names, record count and leading zeros. Adjust **CSV settings** if columns are combined.
2. **Excel** — Upload a trusted `.xlsx` copy. Compare the Pivot Explorer values with Excel. Apply one slicer in Filter Playground, compare results and reset it.
3. **Gemini** — In **AI Settings**, select **Test Connection**. This sends a small request to Vertex AI. After it succeeds, open **AI Understanding** and review the exact outgoing context. Use **Understand Workbook** only for approved data.
4. **Clarifications** — Correct a definition and click **Confirm and Continue**. Leave **Remember this definition for future workbooks** unchecked for session-only testing.

## Common Command Prompt issues

| Symptom | What to do |
|---|---|
| The system cannot find the path specified | Run `cd` and `dir /a`. Check that you are in the folder containing both `app.py` and `.venv`. |
| Missing `diagnostics` or `understand_workbook` | Stop Streamlit. Check the imported file path using the verification command. Replace an incomplete or outdated `engine.py`, save and restart. |
| Excel COM fails | Open desktop Excel manually, complete setup, then rerun the Excel diagnostics command. |
| Test Connection is disabled | Check the project ID, location, model and numeric settings in **AI Settings**. Restart after editing `.env`. |
| Vertex denies access | Confirm the approved identity, project, region, model access and permissions with your administrator. |
| Port 8501 is busy | Append `--server.port 8502` to the launch command and open [http://localhost:8502](http://localhost:8502). |
