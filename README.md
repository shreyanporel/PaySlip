# Payslip Maker — Pokhrama Foundation Academy

A simple website that turns your monthly salary Excel sheet into ready-to-send
payslips for every employee, all downloaded as one .zip file.

This website uses the same logic as your original `generate_payslips.py`
script (bundled inside `scripts/`), so the payslips it creates are identical.
The website just gives you buttons and boxes to click instead of typing
commands.

## What you need installed on this computer (one time only)

1. **Node.js** (version 18 or newer): https://nodejs.org — choose the
   "LTS" version and click through the installer.
2. **Python** (version 3.9 or newer) with two packages: https://python.org
   After installing Python, open a Command Prompt (search "cmd" in the
   Start menu) and run:

   ```
   pip install pandas openpyxl
   ```

If you already generate payslips today with the Python script, Python is
already installed and you can skip step 2.

## First-time setup (one time only)

1. Unzip this project folder somewhere easy to find, for example
   `Documents\payslip-portal`.
2. Open a Command Prompt in that folder (in the folder window, click the
   address bar, type `cmd`, and press Enter).
3. Run:

   ```
   npm install
   ```

   This downloads the pieces the website needs. It only has to be done once,
   and may take a minute or two.

## Using it every month

1. In the same Command Prompt, run:

   ```
   npm run dev
   ```

2. Leave that window open. Open your web browser (Chrome, Edge, etc.) and
   go to:

   ```
   http://localhost:3000
   ```

3. Follow the three steps on the page:
   - Choose this month's salary Excel file.
   - Confirm the month.
   - Click "Generate Payslips."

4. A file named `Payslips_<Month>.zip` will appear in your Downloads
   folder. Double-click it to see one payslip per employee inside.

5. When you are finished, go back to the Command Prompt window and press
   `Ctrl + C` to stop the website. It is safe to close the window after that.

## If the payslip template changes

The website already includes your current template
(`scripts/default_template.docx`) and uses it automatically. If the
Academy's letterhead or logo ever changes, open "Show advanced options" on
the page and upload the new template file there instead of replacing
anything on the computer.

## If something goes wrong

- **"Could not start Python"**: Python is not installed, or is installed
  under a different command. Try installing Python again from
  https://python.org and make sure to tick "Add Python to PATH" during
  installation.
- **"No payslips were created"**: Double check that you picked the right
  sheet (tab) name from the Excel file, and that the Excel file has not
  had its columns reordered.
- Nothing in your original Excel file is ever changed or deleted. It is
  only read.

## Project structure

```
payslip-portal/
  app/
    page.tsx              the homepage
    api/generate/route.ts the part that runs the Python script and zips results
  scripts/
    generate_payslips.py  your original payslip generator, unchanged
    default_template.docx the current payslip template
```
