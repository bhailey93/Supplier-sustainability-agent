# Supplier Sustainability Agent

Automatically researches publicly reported emissions and human rights data for your top suppliers, then exports a structured spreadsheet for annual sustainability reporting.

## What it does

- Upload your supplier list (Excel/CSV with Supplier Name, Internal Supplier ID, Spend)
- Agent researches each supplier for:
  - Scope 1, 2, 3 absolute emissions
  - Reporting year, methodology, verification/assurance status
  - Human rights policy or supplier code of conduct
  - Source URLs for all data
- Flags uncertain matches, outdated data (>2 years), and missing data for manual outreach
- Exports a structured .xlsx spreadsheet ready for your sustainability report

## Setup

### 1. Get an Anthropic API key

Go to [console.anthropic.com/settings/keys](https://console.anthropic.com/settings/keys) and create a new API key.

### 2. Configure your API key

```bash
cp .env.example .env
```

Open `.env` and replace `your_api_key_here` with your actual API key:

```
VITE_ANTHROPIC_API_KEY=sk-ant-...
```

### 3. Install dependencies

You need [Node.js](https://nodejs.org) installed (version 16 or higher).

```bash
npm install
```

### 4. Run the app

```bash
npm run dev
```

Open [http://localhost:5173](http://localhost:5173) in your browser.

## Usage

1. Upload your supplier Excel file (columns: Supplier Name, Internal Supplier ID, Spend)
2. Confirm the supplier list loaded correctly
3. Click **Run Agent**
4. Watch live progress in the log panel
5. Click **Export Spreadsheet** when done

## Output columns

| Column | Description |
|--------|-------------|
| Internal Supplier ID | From your input file |
| Supplier Name | From your input file |
| Spend | From your input file |
| Match Confidence | high / medium / low |
| Match Note | Notes if confidence is not high |
| Scope 1 (absolute) | Emissions value + unit |
| Scope 2 (absolute) | Emissions value + unit |
| Scope 3 (absolute) | Emissions value + unit |
| Reporting Year | Year the data covers |
| Methodology | e.g. GHG Protocol |
| Verification Status | Third-party assured / Self-reported / Unknown |
| Data Source Type | Company report / CDP / GRI / Other |
| Emissions Source URL | Direct link to source |
| Data Recency Flag | OK / Outdated — Flag for Review |
| Human Rights Policy | Yes / No / Not Found |
| Human Rights Source URL | Direct link to policy |
| Outreach Flag | Flag for Manual Outreach (where data is missing) |
| Notes | Agent notes and caveats |

## Notes

- Best results for large public companies with published ESG reports
- Smaller or private suppliers may return "Not Found" — these are flagged for manual outreach
- Data is sourced from Claude's knowledge of public ESG disclosures (CDP, GRI, company reports)
- Always verify source URLs before including data in your final report
- Run once per year when your procurement spend data is finalised
