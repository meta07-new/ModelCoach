# ModelCoach

**An AI-assisted financial model auditor and real-time formula coach built directly into Microsoft Excel.**

ModelCoach brings institutional investment banking quality-control standards into an interactive Excel taskpane add-in. Designed to eliminate common modeling errors without requiring paid enterprise plugins, it combines a deterministic JavaScript/Office.js auditing engine with plain-English coaching powered by Google's Gemini API.

---

## Why I Built This

In financial modeling and valuation workflows, minor structural mistakes—such as hardcoded growth rates buried inside projection formulas, broken drag-across consistency, or non-standard font coloring—can silently distort outputs and undermine model credibility. Existing commercial auditing suites are expensive and locked behind corporate licenses.

I engineered **ModelCoach** as a zero-cost, layout-agnostic alternative that works across any company template or 3-statement model structure.

---

## Key Capabilities & Technical Architecture

### 1. Deterministic Model Auditing Engine (Client-Side JavaScript + Office.js)
* **Formula Error & Hardcode Scanner:** Parses up to 600 rows × 50 columns per worksheet to flag Excel errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`) and isolate hardcoded numeric constants embedded inside active formulas.
* **Horizontal Row Formula Consistency:** Converts cell references into relative row/column offset signatures (`C[Δ]R[Δ]`) across projection timelines to detect broken drag-across formulas, mathematically reconstructing the expected formula for safe one-click repair.
* **Institutional Font-Color Compliance:** Audits cells against Wall Street formatting conventions—**Blue (`#0000FF`)** for hardcoded inputs, **Black (`#000000`)** for same-sheet formulas, and **Green (`#008000`)** for cross-sheet links—with one-click formatting fixes.
* **Layout-Agnostic Context Resolution:** Dynamically locates table boundaries and searches leftward and upward from every cell to resolve line-item labels and period headers (`2025A`, `FY26E`, etc.), supporting indented rows and vertically stacked 3-statement sheets without fixed cell coordinates.

### 2. AI Coaching & Formula Reverse-Engineering (Gemini REST API)
* **Batch VP Review:** Batches flagged anomalies into a single structured JSON API request (`gemini-3.5-flash-lite`) to deliver concise, 2-sentence explanations of *why* each issue violates modeling best practices—with strict prompt guardrails preventing hallucinated sheet references.
* **One-Click Cell Explainer:** Inspects any selected cell alongside its surrounding row and column headers to translate complex nested formulas into plain English.

### 3. Zero-Backend, Privacy-First Deployment
* **100% Client-Side Execution:** Built with HTML/CSS, vanilla JavaScript, and Office.js, bundled via Webpack, and hosted over HTTPS on **GitHub Pages**.
* **Bring-Your-Own-Key (BYOK) Security:** Users supply their own free Google AI Studio API key, stored strictly in local browser/Excel `localStorage` with zero server-side logging or credential exposure.

---

## Complete Setup Guide (No Coding Required)

### Step 1: Download `manifest.xml`
1. Click **`manifest.xml`** in the file list at the top of this repository.
2. Click the **Download raw file** icon in the top-right corner of the file viewer to save `manifest.xml` to your computer.

---

### Step 2: Generate a Free Gemini API Key
1. Visit [Google AI Studio](https://aistudio.google.com/) and sign in with a Google account.
2. Click **Get API key** -> **Create API key** and copy your key (starts with `AIza...`).
3. Keep this key handy—you will paste it once into the ModelCoach sidebar inside Excel.

> **Cost & Data Note:** Google AI Studio's free tier requires **$0** within daily rate limits. Because free-tier prompts may be used by Google to improve its models, use ModelCoach on practice models, case studies, or anonymized spreadsheets rather than confidential client files.

---

### Step 3: Load ModelCoach Into Microsoft Excel

#### Option A: Excel for the Web (Fastest — Windows & Mac)
1. Open any workbook at [excel.cloud.microsoft](https://excel.cloud.microsoft/).
2. In the top ribbon, navigate to **Home** -> **Add-ins** -> **More Add-ins** -> **My Add-ins**.
3. Click **Manage My Add-ins** (top right) -> **Upload My Add-in**.
4. Select your downloaded `manifest.xml` file and click **Upload**.
5. Open **ModelCoach** from the **Home** tab, paste your `AIza...` API key, and click **Audit Sheet**.

#### Option B: Windows Desktop Excel (Permanent Toolbar Button)
1. Create a dedicated folder on your PC (e.g., `C:\ExcelAddins`) and move `manifest.xml` into it.
2. Right-click `C:\ExcelAddins` -> **Properties** -> **Sharing** tab -> click **Share...** -> **Share** -> **Done**.
3. Copy the **Network Path** displayed on that Sharing tab (formatted as `\\YOUR-PC-NAME\ExcelAddins`).
4. Open Desktop Excel and go to **File** -> **Options** -> **Trust Center** -> **Trust Center Settings...** -> **Trusted Add-in Catalogs**.
5. Paste your Network Path into **Catalog Url**, click **Add catalog**, check **Show in Menu**, and click **OK** twice.
6. Close all Excel windows completely and reopen Excel.
7. Go to **Home** -> **Add-ins** -> **More Add-ins** -> **Shared Folder** tab -> select **ModelCoach** -> **Add**.
8. Paste your `AIza...` API key once in the sidebar to begin auditing.

---

## Troubleshooting

* **Sidebar shows `localhost refused to connect`:** If you previously tested a local development build, clear Excel's add-in cache by closing Excel, pressing `Win + R`, opening `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef`, deleting the cached folders inside, and reopening Excel.
* **Toolbar icons missing:** Ensure `manifest.xml` is loaded from this repository (pointing to `https://meta07-new.github.io/ModelCoach/`).

---

## Tech Stack
* **Office Integration:** Microsoft Office.js (`Excel.run` batch proxy API)
* **Frontend & Bundling:** HTML5, CSS3, ES6+ JavaScript, Webpack 5
* **AI Integration:** Google Gemini REST API (`gemini-3.5-flash-lite` with structured JSON output)
* **Hosting:** GitHub Pages (HTTPS static deployment)
