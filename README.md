# KDBC PivotGen — AI-Powered Excel Automation & Executive Dashboard Add-In

KDBC PivotGen integrates Google Gemini directly into Microsoft Excel as a native task pane add-in. Build multi-chart executive dashboards, clone reference dashboard mockups, insert live formulas, apply multi-rule conditional formatting, and undo any AI-generated change with **`Ctrl + Z`**.

## Demo Video

<!-- Keep your uploaded https://github.com/user-attachments/assets/... video link here -->

---

## Quick Installation (End Users)

**Download and run the installer only—no Python setup, coding, or manual file copying required.**

1. Open the **[Releases](https://github.com/Sarkar10001/KDBC-pivotgen/releases)** page on the right side of this repository.
2. Under the latest release (**v1.0.0**), download **`KDBC_PivotGen_Setup.exe`**.
3. Run **`KDBC_PivotGen_Setup.exe`** and complete the setup wizard.
4. Open **Microsoft Excel**, go to the **Home** tab on the ribbon, and click **KDBC PivotGen** to open the assistant panel.

---

## How to Get a Free Gemini API Key

KDBC PivotGen uses your own Gemini API key (free tier available—no credit card or billing required).

1. **Open Google AI Studio:** Go to **[aistudio.google.com/api-keys](https://aistudio.google.com/api-keys)** in your browser.
2. **Sign In:** Log in with a personal Google (Gmail) account. *(Work or school Google Workspace accounts may restrict API key creation depending on organization policies.)*
3. **Accept Terms:** If this is your first visit, review and accept the Google APIs Terms of Service.
4. **Create Your API Key:**
   - If Google AI Studio already displays a default key for your account, click **Copy** next to it.
   - Otherwise, click **Create API key** in the top-right corner, select an existing Google Cloud project (or let AI Studio create a new one), and copy the generated key (starts with `AIza...`).
5. **Activate in Excel:**
   - Open the **KDBC PivotGen** task pane in Excel.
   - Click the **Key** button in the top-right corner of the panel.
   - Paste your Gemini API key and click **Save**. Your key is stored locally on your PC at `%APPDATA%\KDBC_PivotGen\config.json` and is never uploaded anywhere except directly to Google's Gemini API.

---

## Key Features

- **Reference-to-Dashboard Cloning (`Ref`):** Click **Ref** to attach any dashboard screenshot (`.png`, `.jpg`, `.webp`) or Excel template (`.xlsx`) and replicate its KPI strip, `1-3-1` bento chart grid, and multi-column slicer layout onto your dataset.
- **6 Built-In Dashboard Layouts:**
  - **Executive:** Top KPI strip + 2-column chart grid + shared slicers.
  - **Spotlight:** Top KPI strip + stacked wide trend/comparison charts + tall right-hand doughnut panel.
  - **Split KPI:** Vertical left KPI card stack + multi-row chart grid.
  - **Financial Scorecard:** Multi-row KPI scorecard matrix (Total, Average, Highest, Lowest, Above-Average Count) + ranked horizontal bar & trend charts.
  - **Distribution:** Top KPI strip + doughnut, pie, and horizontal bar breakdown.
  - **Reference Bento (`1-3-1`):** Single-row KPI strip + 1-3-1 chart grid + 2-column right slicer sidebar.
- **In-Place Dashboard Editing:** Add slicers connected to all PivotTables and charts or switch chart types (`column`, `bar`, `line`, `area`, `pie`, `doughnut`) directly on your active sheet without spawning duplicate tabs.
- **Currency-Aware Live Formulas:** Automatically inspects your source columns for explicit currency symbols (`₹`, `$`, `€`, `£`, `¥`) or plain numeric formatting so KPI cards and calculated columns match your workbook.
- **Multi-Rule Conditional Formatting & Data Prep:** Insert calculated columns, append summary rows, sort/filter tables, and apply data bars, 3-color scales, or threshold highlights in one prompt.
- **Instant `Ctrl + Z` Undo:** Saves pre-action workbook snapshots so pressing **`Ctrl + Z`** in Excel reverts any AI-generated dashboard, slicer, formula, or formatting change.

---

## Example Prompts

- **Full Dashboard:** `Build a Financial Scorecard dashboard from Student_Data featuring 6 live-formula KPI cards, a horizontal bar chart of Annual_Fee by Department, a doughnut chart of student count by Placement_Status, a line chart of Annual_Fee by Enrollment_Date, and shared slicers for Department and Campus_City in new sheet`
- **Clone Reference Mockup:** Click **Ref**, select a dashboard image/template, and send: `add all chart like ref`
- **Calculated Column:** `Add a Net_Fee_Payable column right after Scholarship_Grant calculated as Annual_Fee - Scholarship_Grant`
- **Conditional Formatting:** `Apply blue data bars to CGPA and highlight Attendance_Rate below 0.75 in light red on Student_Data`
- **In-Place Edits:** `Add a Batch_Year slicer to the dashboard` or `Change the horizontal bar chart to a column chart`

---

## System Requirements

- **OS:** Windows 10 or Windows 11
- **Software:** Microsoft Excel (Desktop / Microsoft 365)
- **Network:** Active internet connection for Gemini API requests
