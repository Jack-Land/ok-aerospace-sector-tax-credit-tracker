# Oklahoma Form 564 — Aerospace Tax Credit Tracker

A practical tracker for Oklahoma aerospace engineers to manage their **Credit for Employees in the Aerospace Sector** (Oklahoma Form 564). Built because the official form doesn't track the per-bucket expiration logic for you — and losing track of it means forfeiting money you've rightfully earned.

---

## What Is the Form 564 Credit?

The State of Oklahoma offers a **$5,000 annual income tax credit** to qualified engineers employed in Oklahoma's aerospace sector. The credit is governed by Oklahoma Statutes 68 OS §2357.301 and §2357.304.

**Key facts:**
- $5,000 per year, for up to **5 years** of qualifying employment
- Maximum lifetime credit: **$25,000**
- The credit is **nonrefundable** — it can reduce your Oklahoma tax liability to zero, but cannot generate a refund
- Any unused credit in a given year **carries forward for up to 5 years** from when it was originally established
- The program is currently authorized through **tax year 2032**

---

## Who Qualifies?

To claim the credit you must be:

- Employed in Oklahoma by (or contracting with) a **qualified aerospace employer** — one whose principal business activity is in the aerospace sector (manufacturing, maintenance, repair, R&D, parts supply, services, or education/training)
- The holder of an **undergraduate or graduate engineering degree** from an ABET-accredited program, OR a holder of an Oklahoma **Professional Engineer (PE) license**
- **Not** previously employed in the aerospace sector in Oklahoma immediately before your qualifying employment (with some exceptions — see Form 564 page 2 for the full definition)

As of January 1, 2024, the credit can also be claimed by engineers who **change qualified employers**, as long as they haven't already claimed the credit for the lifetime maximum of 5 years.

---

## Why Does This Tracker Exist?

Form 564 has a design flaw: **Line 2 collapses all carryover credit into a single dollar amount.** The form gives you no mechanism to track individual credit balances or their expiration dates.

In reality, each year's $5,000 credit is its own independent "bucket" with its own 5-year expiration clock. For example:

| Bucket | Established | Expires After |
|--------|-------------|---------------|
| 1      | 2021        | 2026          |
| 2      | 2022        | 2027          |
| 3      | 2023        | 2028          |

If your Oklahoma tax liability is low in any given year, you may not fully absorb a bucket before it expires — and the form won't warn you. **This tracker does.**

---

## What's in This Repo

```
form-564-tracker/
├── README.md
├── google-sheets/
│   └── Form564_Tracker_Setup.gs    ← Google Apps Script (recommended for Mac)
└── excel/
    └── OK_Form564_Tracker.xlsx     ← Excel workbook (recommended for Windows)
```

Each version contains four sections:
- **📖 Instructions** — A plain-English annual cheat sheet to re-read each tax season
- **Dashboard** — Auto-updating summary of your total credit established, used, remaining, and bucket statuses
- **Buckets** — One row per credit year; tracks each bucket's balance and expiration independently
- **Log** — One row per tax year filed; records what you claimed on Form 511-CR and which bucket you drew from

---

## Which Version Should I Use?

### I'm on a **Mac**  → Use the Google Sheets version

The `.xlsx` file uses cross-sheet formulas that trigger compatibility warnings when opened in Apple Numbers. The Google Sheets version is built natively for Google's formula engine and works perfectly in any browser on Mac — no software to install.

**Setup (~2 minutes):**
1. Go to [sheets.google.com](https://sheets.google.com) and create a new blank spreadsheet
2. Click **Extensions → Apps Script**
3. Delete the placeholder code in the editor
4. Copy the entire contents of `google-sheets/Form564_Tracker_Setup.gs` and paste it in
5. Click **Save**, then click **Run → buildTracker**
6. When prompted, click **Review Permissions → Advanced → Go to [project] (unsafe) → Allow**
   > The "unsafe" warning is standard for any personal script — it's just your own code running in your own spreadsheet
7. The tracker will build itself automatically. You'll see a confirmation popup when it's done.

---

### I'm on **Windows** with Excel  → Use the Excel version

Download `excel/OK_Form564_Tracker.xlsx` and open it directly in Excel. All formulas are pre-built and will work without any setup.

> **Note for Mac users who prefer Excel:** The `.xlsx` file requires Microsoft Excel. If you open it in Apple Numbers, you may see a warning that some formulas were replaced by their last calculated value. Use the Google Sheets version instead.

---

## How to Use the Tracker

### First time setup
1. Open the **Buckets** sheet
2. In column C (blue cells), enter each tax year you were a qualified employee — one year per row, starting with your earliest year
3. That's it. The rest of the Buckets sheet calculates automatically.

### Each tax season (takes ~5 minutes)
1. **Find** last year's Oklahoma return — look at Form 511-CR for the amount you claimed under "Credit for Employees in the Aerospace Sector"
2. **Open the Log sheet** and add a new row: enter the tax year, amount claimed, the bucket year you drew from, and your Oklahoma tax liability
3. **Check the Buckets sheet** — confirm balances updated and check the Status column for any buckets expiring soon
4. **Review the Dashboard** — confirm Total Remaining looks correct
5. **Decide what to claim** this year — always draw from your oldest active bucket first (FIFO), and never claim more than your Oklahoma tax liability
6. **Fill out Form 564** — Line 1 is $5,000 if still in your first 5 qualifying years; Line 2 is your total active carryover balance; Line 3 flows to Form 511-CR

---

## Common Mistakes to Avoid

**⛔ Don't claim from an expired bucket.** A bucket established in year Y expires after year Y+5. The state won't automatically catch this — you are responsible for tracking it. The Status column in the Buckets sheet will flag expired buckets for you.

**⛔ Don't claim more than your Oklahoma tax liability.** The credit is nonrefundable. Excess carries forward within the bucket's 5-year window — it doesn't become a refund.

**⛔ Don't skip years without updating the Log.** Losing track of which buckets are active is the most common way people forfeit credit they've rightfully earned.

**✅ Always use FIFO.** Draw from your oldest active bucket first — it expires soonest.

**✅ Attach a new Form 564 every year** you claim the credit, including carryover years. A separate form is required each year.

---

## Disclaimer

This tracker is provided for informational and organizational purposes only. It does not constitute legal or tax advice. Oklahoma tax law is subject to change. Consult a qualified tax professional for advice specific to your situation. Always verify credit amounts against your official filed returns.

---

## Contributing

If you spot a formula error, have a suggestion, or want to add a version for another platform, feel free to open an issue or submit a pull request.
